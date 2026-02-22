"""
Application configuration.
All paths/settings in one place for easy reference across sessions.
"""

import os
from pathlib import Path

# ── Load .env file if present ────────────────────────────────────────────
_env_file = Path(__file__).resolve().parent.parent / ".env"
if _env_file.exists():
    for line in _env_file.read_text(encoding="utf-8").splitlines():
        line = line.strip()
        if line and not line.startswith("#") and "=" in line:
            key, _, value = line.partition("=")
            os.environ.setdefault(key.strip(), value.strip())

# ── Project root (two levels up from this file) ──────────────────────────
PROJECT_ROOT = Path(__file__).resolve().parent.parent.parent  # …/Cogitate-project-v2

# ── Data storage ─────────────────────────────────────────────────────────
DATA_DIR = PROJECT_ROOT / "backend" / "data" / "raters"

# ── Upload limits ────────────────────────────────────────────────────────
UPLOAD_MAX_SIZE = 50 * 1024 * 1024  # 50 MB
ALLOWED_EXTENSIONS = {".xlsx", ".xls"}

# ── Calculation ──────────────────────────────────────────────────────────
CALCULATION_TIMEOUT = 30  # seconds

# ── LLM (parse-time analysis) ────────────────────────────────────────────
# Supported providers: "google" (Gemini, free tier) or "openai"
LLM_PROVIDER: str = os.environ.get("LLM_PROVIDER", "google")
LLM_API_KEY: str = os.environ.get("LLM_API_KEY", "")
# Model names — sensible free-tier defaults
LLM_MODEL_GOOGLE: str = os.environ.get("LLM_MODEL_GOOGLE", "gemini-2.0-flash")
LLM_MODEL_OPENAI: str = os.environ.get("LLM_MODEL_OPENAI", "gpt-4o-mini")
# Set to False to skip LLM analysis entirely (pure heuristic fallback)
LLM_ENABLED: bool = os.environ.get("LLM_ENABLED", "true").lower() in ("1", "true", "yes")

# ── CORS ─────────────────────────────────────────────────────────────────
CORS_ORIGINS = [
    "http://localhost:5173",   # Vite dev server
    "http://localhost:3000",   # CRA fallback
    "http://127.0.0.1:5173",
]
