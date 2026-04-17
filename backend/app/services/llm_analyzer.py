"""
LLM Schema Analyzer — Parse-Time Only (Chunked)
=================================================
Uses an LLM (Google Gemini or OpenAI) at upload time to:
  1. Classify input fields as rating-inputs vs informational
  2. Trace formula dependency chains for premium calculation
  3. Suggest boundary conditions from actual lookup table data
  4. Assign semantic field groupings

Called ONCE per rater upload. Results are validated by guardrails
and merged into the RaterSchema. No LLM calls happen at runtime.

Chunking Strategy:
  - Large "fields" arrays are split into ≤50-field chunks
  - Each chunk includes the FULL formula_mappings and lookup_tables
  - Each chunk is sent as a separate LLM call
  - Results are merged deterministically via merge_llm_results()
  - Total token usage is kept under model limits per-call

Guardrails:
  - Only parsed schema data is sent (no raw Excel, no file paths)
  - LLM output is validated against actual field names & formula refs
  - Falls back to heuristics if LLM is unavailable or returns garbage
"""

from __future__ import annotations

import json
import logging
from collections import Counter
from typing import Any

from app.models.schemas import RaterSchema
from app.services.guardrails import InputGuardrail, OutputGuardrail

logger = logging.getLogger(__name__)

# ── GLOBAL LLM AVAILABILITY FLAG ────────────────────────────────────────
# Set to False on first quota/429/RESOURCE_EXHAUSTED error.
# Once False, ALL LLM calls across the entire application are skipped.
LLM_AVAILABLE: bool = True

# ── Hard limit per chunk (characters, not tokens) ────────────────────────
_CHUNK_CHAR_LIMIT = 25_000

# ── System prompt — strict deterministic classifier ──────────────────────

_SYSTEM_PROMPT = """\
You are a deterministic schema classifier.

You DO NOT analyze Excel files.
You DO NOT infer business logic.
You DO NOT reconstruct pricing models.

You ONLY perform:

1. Field classification (impacts_premium or not)
2. Dependency tracing using PROVIDED formula references
3. Lightweight grouping and validation suggestions

STRICT RULES:

* Use ONLY the provided JSON data
* Every claim must map to a formula or reference
* If not directly visible → set low confidence
* Do NOT invent fields or logic
* Do NOT expand scope

You are a STRUCTURE ORGANIZER, not a reasoning engine.

Return ONLY valid JSON."""

_USER_PROMPT_TEMPLATE = """\
Analyze this insurance rater workbook data and classify each input field.

WORKBOOK DATA:
{schema_json}

Return a JSON object with this exact structure:
{{
  "field_classifications": [
    {{
      "field_name": "<exact name from input data>",
      "impacts_premium": true/false,
      "confidence": 0.0-1.0,
      "reasoning": "<brief explanation referencing specific cells/formulas>",
      "suggested_group": "<UI group name>",
      "suggested_validation": {{
        "required": true/false,
        "min_value": <number or null>,
        "max_value": <number or null>
      }}
    }}
  ],
  "premium_logic_summary": {{
    "primary_outputs": ["<output field names that represent final premium>"],
    "key_drivers": ["<top input field names that most affect premium>"],
    "formula_chain_description": "<brief description of how inputs flow to premium>"
  }},
  "dependency_graph": {{
    "<output_field_name>": {{
      "direct_inputs": ["<field names>"],
      "lookup_tables_used": ["<table names>"]
    }}
  }}
}}

Classify ALL input fields listed in the data. Be precise with field_name
— use the exact "name" values from the fields array."""


# ── Quota / rate-limit error detection ──────────────────────────────────


def _is_quota_error(exc: Exception) -> bool:
    """Return True if the exception indicates a quota or rate-limit error
    that will NOT resolve with simple retries (quota = 0, hard limit, etc.).

    NOTE: Ollama never returns 429. Connection-refused errors (Ollama server
    not running) are NOT quota errors — they are transient.
    """
    msg = str(exc).lower()
    # Exclude Ollama-style connection errors from quota detection
    if any(kw in msg for kw in ("connectionrefused", "connection refused", "connection error")):
        return False
    indicators = (
        "429",
        "quota",
        "resource_exhausted",
        "rate limit",
        "rate_limit",
        "resourceexhausted",
        "tokens per minute",
        "requests per minute",
        "quota_exceeded",
    )
    return any(ind in msg for ind in indicators)


# ── Safe LLM invocation with fail-fast ──────────────────────────────────


def call_llm_with_retry(llm: Any, messages: list, *, max_retries: int = 2) -> Any | None:
    """Call LLM with retry logic.

    FAIL-FAST rules:
      - On quota/429/RESOURCE_EXHAUSTED → immediately return None,
        set LLM_AVAILABLE = False.  NO retries.
      - On transient errors (network, timeout) → retry up to max_retries.
      - On other errors → return None after first attempt.

    Returns the LLM response object, or None on failure.
    """
    global LLM_AVAILABLE

    if not LLM_AVAILABLE:
        logger.info("LLM call skipped — LLM globally disabled due to prior quota failure")
        return None

    last_error = None
    for attempt in range(1, max_retries + 1):
        try:
            response = llm.invoke(messages)
            return response
        except Exception as exc:
            last_error = exc

            # ── Quota / hard rate-limit: FAIL FAST, no retry ──────────
            if _is_quota_error(exc):
                LLM_AVAILABLE = False
                logger.error(
                    "LLM disabled due to quota exhaustion (attempt %d): %s",
                    attempt, exc,
                )
                return None

            # ── Transient error: retry ────────────────────────────────
            _transient_keywords = ("timeout", "connection", "temporary", "503", "502")
            is_transient = any(kw in str(exc).lower() for kw in _transient_keywords)

            if is_transient and attempt < max_retries:
                logger.warning(
                    "Transient LLM error (attempt %d/%d), retrying: %s",
                    attempt, max_retries, exc,
                )
                continue

            # ── Non-transient or final attempt: give up ───────────────
            logger.warning("LLM call failed (attempt %d/%d): %s", attempt, max_retries, exc)
            return None

    logger.warning("LLM call exhausted all %d retries: %s", max_retries, last_error)
    return None


# ── Chunking logic ──────────────────────────────────────────────────────


def chunk_prompt_data(data: dict, chunk_size: int = 50) -> list[dict]:
    """Split prompt data's "fields" into chunks, each getting the full
    formula_mappings and lookup_tables context.

    Each chunk is guaranteed to be under _CHUNK_CHAR_LIMIT characters
    when serialized.  If a chunk exceeds the limit, it is further split
    until all chunks are within bounds.

    Parameters
    ----------
    data : dict
        The full prompt data dict from InputGuardrail.build_prompt_data().
        Expected keys: "fields", "formula_mappings", "lookup_tables",
        and optionally "rater_name", "sheets".
    chunk_size : int
        Maximum number of fields per chunk (default 50).

    Returns
    -------
    list[dict]
        A list of chunk dicts, each with the same top-level structure
        as the input but with a subset of "fields".
    """
    fields = data.get("fields", [])

    # Shared context included in every chunk
    shared = {
        k: v for k, v in data.items() if k != "fields"
    }

    if not fields:
        return [data]

    # Split fields into initial batches of `chunk_size`
    batches: list[list[dict]] = []
    for i in range(0, len(fields), chunk_size):
        batches.append(fields[i : i + chunk_size])

    # Build chunks; further split any that exceed the char limit
    chunks: list[dict] = []
    for batch in batches:
        chunk = {**shared, "fields": batch}
        serialized = json.dumps(chunk, indent=2, default=str)

        if len(serialized) <= _CHUNK_CHAR_LIMIT:
            chunks.append(chunk)
        else:
            # Sub-split: halve until every piece fits
            sub_batches = [batch]
            while sub_batches:
                sb = sub_batches.pop(0)
                sub_chunk = {**shared, "fields": sb}
                sub_serialized = json.dumps(sub_chunk, indent=2, default=str)

                if len(sub_serialized) <= _CHUNK_CHAR_LIMIT or len(sb) <= 1:
                    chunks.append(sub_chunk)
                else:
                    mid = len(sb) // 2
                    sub_batches.append(sb[:mid])
                    sub_batches.append(sb[mid:])

    logger.info(
        "Chunked %d fields into %d chunks (chunk_size=%d, char_limit=%d)",
        len(fields), len(chunks), chunk_size, _CHUNK_CHAR_LIMIT,
    )
    for idx, c in enumerate(chunks):
        c_size = len(json.dumps(c, indent=2, default=str))
        logger.info(
            "  Chunk %d/%d: %d fields, %d chars",
            idx + 1, len(chunks), len(c.get("fields", [])), c_size,
        )

    return chunks


# ── Merge logic ─────────────────────────────────────────────────────────


def merge_llm_results(results: list[dict]) -> dict:
    """Deterministically merge multiple chunk-level LLM results into one.

    Merge rules:
    - field_classifications: merge by field_name; duplicates keep highest
      confidence entry.
    - dependency_graph: union all keys; if duplicate output name appears,
      merge direct_inputs and lookup_tables_used via set union.
    - premium_logic_summary:
        - primary_outputs → most frequent value across chunks
        - key_drivers → union (deduplicated, order preserved)
        - formula_chain_description → longest / most detailed

    Invalid or empty results are silently ignored.
    """
    if not results:
        return {}

    if len(results) == 1:
        return results[0]

    # ── field_classifications: merge by field_name, highest confidence wins
    field_map: dict[str, dict] = {}
    for result in results:
        for clf in result.get("field_classifications", []):
            fname = clf.get("field_name", "")
            if not fname:
                continue
            existing = field_map.get(fname)
            if existing is None or clf.get("confidence", 0.0) > existing.get("confidence", 0.0):
                field_map[fname] = clf

    merged_classifications = list(field_map.values())

    # ── dependency_graph: union all
    merged_dep_graph: dict[str, dict] = {}
    for result in results:
        for output_name, info in result.get("dependency_graph", {}).items():
            if output_name not in merged_dep_graph:
                merged_dep_graph[output_name] = {
                    "direct_inputs": [],
                    "lookup_tables_used": [],
                }
            existing = merged_dep_graph[output_name]
            # Union direct_inputs
            existing_inputs = set(existing["direct_inputs"])
            for inp in info.get("direct_inputs", []):
                if inp not in existing_inputs:
                    existing["direct_inputs"].append(inp)
                    existing_inputs.add(inp)
            # Union lookup_tables_used
            existing_tables = set(existing["lookup_tables_used"])
            for tbl in info.get("lookup_tables_used", []):
                if tbl not in existing_tables:
                    existing["lookup_tables_used"].append(tbl)
                    existing_tables.add(tbl)

    # ── premium_logic_summary: smart merge
    all_primary_outputs: list[str] = []
    all_key_drivers: list[str] = []
    all_chain_descs: list[str] = []

    for result in results:
        pls = result.get("premium_logic_summary", {})
        if not pls:
            continue
        # primary_outputs: collect for frequency vote
        for po in pls.get("primary_outputs", []):
            if po:
                all_primary_outputs.append(po)
        # key_drivers: collect all
        for kd in pls.get("key_drivers", []):
            if kd:
                all_key_drivers.append(kd)
        # formula_chain_description
        desc = pls.get("formula_chain_description", "")
        if desc:
            all_chain_descs.append(desc)

    # primary_outputs: most frequent
    if all_primary_outputs:
        counter = Counter(all_primary_outputs)
        # Deduplicate preserving frequency order
        primary_outputs = [item for item, _count in counter.most_common()]
    else:
        primary_outputs = []

    # key_drivers: deduplicated, preserving first-seen order
    seen_drivers: set[str] = set()
    key_drivers: list[str] = []
    for kd in all_key_drivers:
        if kd not in seen_drivers:
            key_drivers.append(kd)
            seen_drivers.add(kd)

    # formula_chain_description: longest/most detailed
    formula_chain_description = max(all_chain_descs, key=len) if all_chain_descs else ""

    merged_premium_logic = {}
    if primary_outputs or key_drivers or formula_chain_description:
        merged_premium_logic = {
            "primary_outputs": primary_outputs,
            "key_drivers": key_drivers,
            "formula_chain_description": formula_chain_description,
        }

    merged = {
        "field_classifications": merged_classifications,
        "dependency_graph": merged_dep_graph,
        "premium_logic_summary": merged_premium_logic,
    }

    logger.info(
        "Merged %d chunk results → %d classifications, %d dep entries, %d drivers",
        len(results),
        len(merged_classifications),
        len(merged_dep_graph),
        len(key_drivers),
    )

    return merged


# ── LLM initialization ──────────────────────────────────────────────────


def _get_llm():
    """
    Lazily construct the LLM instance based on config.
    Returns None if credentials are missing.
    """
    from app.config import (
        LLM_API_KEY, LLM_MODEL_GOOGLE, LLM_MODEL_OLLAMA, LLM_MODEL_OPENAI,
        LLM_PROVIDER, OLLAMA_BASE_URL,
    )

    # Ollama is local — no API key required
    if LLM_PROVIDER != "ollama" and not LLM_API_KEY:
        logger.warning("LLM_API_KEY not set — LLM analysis disabled")
        return None

    try:
        if LLM_PROVIDER == "google":
            from langchain_google_genai import ChatGoogleGenerativeAI
            return ChatGoogleGenerativeAI(
                model=LLM_MODEL_GOOGLE,
                google_api_key=LLM_API_KEY,
                temperature=0.1,  # low temp for structured analysis
            )
        elif LLM_PROVIDER == "openai":
            from langchain_openai import ChatOpenAI
            return ChatOpenAI(
                model=LLM_MODEL_OPENAI,
                api_key=LLM_API_KEY,
                temperature=0.1,
            )
        elif LLM_PROVIDER == "ollama":
            from langchain_ollama import ChatOllama
            return ChatOllama(
                model=LLM_MODEL_OLLAMA,
                base_url=OLLAMA_BASE_URL,
                temperature=0.1,
                format="json",  # enforce JSON output mode
            )
        else:
            logger.warning("Unknown LLM_PROVIDER '%s' — falling back", LLM_PROVIDER)
            return None
    except Exception as e:
        logger.warning("Failed to initialize LLM: %s", e)
        return None


# ── Main Analyzer Class ─────────────────────────────────────────────────


class LLMSchemaAnalyzer:
    """
    Chunked LLM analysis of a parsed RaterSchema.
    Called during upload; results cached in schema JSON.

    Flow:
      1. Build sanitised prompt data via InputGuardrail
      2. Split into chunks via chunk_prompt_data()
      3. Call LLM once per chunk (via call_llm_with_retry)
      4. Merge results via merge_llm_results()
      5. Validate merged result via OutputGuardrail
    """

    def __init__(self):
        self._input_guard = InputGuardrail()
        self._output_guard = OutputGuardrail()

    def analyze(self, schema: RaterSchema) -> dict[str, Any] | None:
        """
        Run chunked LLM analysis on the parsed schema.

        Returns validated analysis dict, or None if LLM is unavailable
        or analysis fails (caller should fall back to heuristics).
        """
        global LLM_AVAILABLE

        # ── Fast-exit: global LLM flag ───────────────────────────────
        if not LLM_AVAILABLE:
            logger.info("LLM analysis skipped — LLM globally disabled due to quota exhaustion")
            return None

        from app.config import LLM_ENABLED

        if not LLM_ENABLED:
            logger.info("LLM analysis disabled via config")
            return None

        llm = _get_llm()
        if llm is None:
            return None

        # ── Build sanitized prompt data ──────────────────────────────
        prompt_data = self._input_guard.build_prompt_data(schema)

        # Truncate lookup tables if overall data is excessively large
        full_json = json.dumps(prompt_data, indent=2, default=str)
        if len(full_json) > 100_000:
            logger.warning(
                "Schema data too large for LLM (%d chars) — truncating lookup tables",
                len(full_json),
            )
            for lt in prompt_data.get("lookup_tables", []):
                lt["sample_rows"] = lt["sample_rows"][:3]

        # ── Chunk the data ───────────────────────────────────────────
        chunks = chunk_prompt_data(prompt_data)

        logger.info(
            "LLM analysis: %d input fields, %d output fields → %d chunk(s)",
            len(schema.input_fields),
            len(schema.output_fields),
            len(chunks),
        )

        # ── Call LLM for each chunk ──────────────────────────────────
        from langchain_core.messages import HumanMessage, SystemMessage

        chunk_results: list[dict] = []
        for idx, chunk in enumerate(chunks):
            # ── Check global flag before each chunk (may have been disabled
            #    by a previous chunk's quota error) ───────────────────
            if not LLM_AVAILABLE:
                logger.warning(
                    "LLM disabled mid-analysis after chunk %d — stopping remaining chunks",
                    idx,
                )
                break

            chunk_json = json.dumps(chunk, indent=2, default=str)
            chunk_chars = len(chunk_json)

            logger.info(
                "Chunk %d/%d: %d fields, %d chars",
                idx + 1, len(chunks),
                len(chunk.get("fields", [])),
                chunk_chars,
            )

            # Safety check: enforce char limit (should already be enforced
            # by chunk_prompt_data, but double-check)
            if chunk_chars > _CHUNK_CHAR_LIMIT:
                logger.warning(
                    "Chunk %d exceeds char limit (%d > %d) — skipping",
                    idx + 1, chunk_chars, _CHUNK_CHAR_LIMIT,
                )
                continue

            user_prompt = _USER_PROMPT_TEMPLATE.format(schema_json=chunk_json)

            messages = [
                SystemMessage(content=_SYSTEM_PROMPT),
                HumanMessage(content=user_prompt),
            ]

            response = call_llm_with_retry(llm, messages)
            if response is None:
                logger.warning(
                    "Chunk %d/%d: LLM call returned None — skipping chunk",
                    idx + 1, len(chunks),
                )
                continue

            try:
                raw_text = response.content
                logger.info(
                    "Chunk %d/%d: LLM response received (%d chars)",
                    idx + 1, len(chunks), len(raw_text),
                )
                parsed = self._extract_json(raw_text)
                chunk_results.append(parsed)
            except (json.JSONDecodeError, ValueError) as e:
                logger.warning(
                    "Chunk %d/%d: failed to parse LLM JSON output: %s",
                    idx + 1, len(chunks), e,
                )

        if not chunk_results:
            logger.warning("All LLM chunks failed — falling back to heuristics")
            return None

        # ── Merge all chunk results ──────────────────────────────────
        merged = merge_llm_results(chunk_results)

        # ── Validate through output guardrails ───────────────────────
        validated = self._output_guard.validate(merged, schema)

        if not validated.get("field_classifications"):
            logger.warning("LLM returned no valid field classifications after merge")
            return None

        logger.info(
            "LLM analysis complete: %d valid classifications, key drivers: %s",
            len(validated["field_classifications"]),
            validated.get("premium_logic_summary", {}).get("key_drivers", []),
        )

        return validated

    @staticmethod
    def _extract_json(text: str) -> dict:
        """Extract JSON from LLM response, handling markdown code fences."""
        text = text.strip()

        # Strip markdown code fences if present
        if text.startswith("```"):
            # Remove first line (```json or ```)
            lines = text.split("\n")
            start = 1
            end = len(lines)
            for i in range(len(lines) - 1, 0, -1):
                if lines[i].strip().startswith("```"):
                    end = i
                    break
            text = "\n".join(lines[start:end])

        return json.loads(text)


# ── Module-level singleton ───────────────────────────────────────────────
llm_analyzer = LLMSchemaAnalyzer()
