import { useCallback, useEffect, useMemo, useRef, useState } from "react";
import type { CalculationResult, RaterField, RaterSchema } from "../types";
import { calculate, calculateDefaults } from "../api";
import FormField from "./FormField";
import PremiumResults from "./PremiumResults";

interface Props {
  raterId: string;
  schema: RaterSchema;
}

/**
 * Determine if a field should be shown as a rating input.
 * Uses the backend-provided `impacts_output` flag (preferred),
 * with a fallback heuristic for older schemas.
 */
function isRatingInput(field: RaterField): boolean {
  // Backend marks fields that truly affect premium calculation
  return field.impacts_output !== false;
}

export default function DynamicForm({ raterId, schema }: Props) {
  // ── State ──────────────────────────────────────────────────────────
  const [values, setValues] = useState<Record<string, unknown>>({});
  const [result, setResult] = useState<CalculationResult | null>(null);
  const [calculating, setCalculating] = useState(false);
  const [error, setError] = useState<string | null>(null);
  const debounceRef = useRef<ReturnType<typeof setTimeout> | null>(null);
  // Guard against stale responses: only the latest request ID wins
  const requestIdRef = useRef(0);

  // ── Split fields: rating inputs vs info-only ───────────────────────
  const { ratingFields, infoFields, grouped } = useMemo(() => {
    const rating: RaterField[] = [];
    const info: RaterField[] = [];
    for (const f of schema.input_fields) {
      if (isRatingInput(f)) rating.push(f);
      else info.push(f);
    }
    // Group rating fields
    const map = new Map<string, RaterField[]>();
    for (const f of rating) {
      const group = f.group || "Rating Inputs";
      if (!map.has(group)) map.set(group, []);
      map.get(group)!.push(f);
    }
    return {
      ratingFields: rating,
      infoFields: info,
      grouped: Array.from(map.entries()),
    };
  }, [schema]);

  // ── Initialise form values from defaults ───────────────────────────
  useEffect(() => {
    const defaults: Record<string, unknown> = {};
    for (const f of schema.input_fields) {
      defaults[f.name] = f.default_value ?? "";
    }
    setValues(defaults);
    setResult(null);

    // Calculate with defaults to show initial premium
    const myId = ++requestIdRef.current;
    setCalculating(true);
    calculateDefaults(raterId)
      .then((r) => {
        if (requestIdRef.current !== myId) return; // stale
        setResult(r);
        setError(null);
      })
      .catch((e) => {
        if (requestIdRef.current !== myId) return;
        setError(e.message);
      })
      .finally(() => {
        if (requestIdRef.current === myId) setCalculating(false);
      });
  }, [raterId, schema]);

  // ── Auto-recalculate on input change (debounced) ───────────────────
  const doCalculate = useCallback(
    (vals: Record<string, unknown>) => {
      const myId = ++requestIdRef.current;
      setCalculating(true);
      setError(null);
      calculate({ rater_id: raterId, inputs: vals })
        .then((r) => {
          if (requestIdRef.current !== myId) return; // stale
          setResult(r);
          setError(null);
        })
        .catch((e: unknown) => {
          if (requestIdRef.current !== myId) return;
          setError(e instanceof Error ? e.message : String(e));
        })
        .finally(() => {
          if (requestIdRef.current === myId) setCalculating(false);
        });
    },
    [raterId],
  );

  const handleChange = useCallback(
    (name: string, value: unknown) => {
      setValues((prev) => {
        const next = { ...prev, [name]: value };
        // Debounce recalculation
        if (debounceRef.current) clearTimeout(debounceRef.current);
        debounceRef.current = setTimeout(() => doCalculate(next), 600);
        return next;
      });
    },
    [doCalculate],
  );

  const handleCalculateNow = () => doCalculate(values);

  // ── Render ─────────────────────────────────────────────────────────
  return (
    <div className="space-y-4">
      {/* Header */}
      <div className="flex items-center justify-between">
        <div>
          <h2 className="text-xl font-bold text-gray-900">
            {schema.rater_name}
          </h2>
          <p className="text-sm text-gray-500">
            {ratingFields.length} rating inputs ·{" "}
            {schema.output_fields.length} outputs
            {infoFields.length > 0 &&
              ` · ${infoFields.length} info fields hidden`}
          </p>
        </div>
      </div>

      {/* Error banner */}
      {error && (
        <div className="bg-red-50 border border-red-200 text-red-700 rounded-lg p-3 text-sm">
          {error}
        </div>
      )}

      {/* === SPLIT LAYOUT: Inputs LEFT | Outputs RIGHT === */}
      <div className="grid grid-cols-1 lg:grid-cols-5 gap-6 items-start">
        {/* LEFT: Rating Inputs (3/5 width) */}
        <div className="lg:col-span-3 space-y-4">
          {grouped.map(([group, fields]) => (
            <fieldset
              key={group}
              className="bg-white border border-gray-200 rounded-lg p-4 shadow-sm"
            >
              <legend className="px-2 text-sm font-semibold text-gray-600 uppercase tracking-wide">
                {group}
              </legend>
              <div className="grid grid-cols-1 sm:grid-cols-2 gap-4 mt-2">
                {fields.map((f) => (
                  <FormField
                    key={f.name}
                    field={f}
                    value={values[f.name]}
                    onChange={handleChange}
                  />
                ))}
              </div>
            </fieldset>
          ))}

          {/* Calculate button */}
          <button
            className="w-full py-3 px-4 bg-blue-600 text-white font-semibold rounded-lg shadow hover:bg-blue-700 disabled:opacity-50 disabled:cursor-not-allowed transition-colors"
            onClick={handleCalculateNow}
            disabled={calculating}
          >
            {calculating ? "Calculating…" : "Recalculate Premium"}
          </button>

          {/* Collapsed info fields section */}
          {infoFields.length > 0 && (
            <details className="bg-gray-50 border border-gray-200 rounded-lg p-3">
              <summary className="text-sm text-gray-500 cursor-pointer hover:text-gray-700 font-medium">
                {infoFields.length} informational fields (do not affect premium)
              </summary>
              <div className="grid grid-cols-1 sm:grid-cols-2 gap-3 mt-3 pt-3 border-t border-gray-200">
                {infoFields.map((f) => (
                  <FormField
                    key={f.name}
                    field={f}
                    value={values[f.name]}
                    onChange={handleChange}
                  />
                ))}
              </div>
            </details>
          )}
        </div>

        {/* RIGHT: Premium Output Panel (2/5 width, sticky) */}
        <div className="lg:col-span-2 lg:sticky lg:top-6">
          <div className="bg-gray-50 border border-gray-200 rounded-lg p-4 shadow-sm">
            <h3 className="text-sm font-semibold text-gray-700 uppercase tracking-wide mb-3">
              Calculated Premium
            </h3>

            {result ? (
              <PremiumResults
                outputs={result.outputs}
                warnings={result.warnings}
                refer={result.refer}
                calculating={calculating}
              />
            ) : (
              <div className="text-center py-8 text-gray-400 text-sm">
                {calculating
                  ? "Computing initial premium…"
                  : "Adjust inputs to calculate premium"}
              </div>
            )}
          </div>
        </div>
      </div>
    </div>
  );
}
