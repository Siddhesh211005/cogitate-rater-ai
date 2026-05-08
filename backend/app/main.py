"""
FastAPI application entry point.
Run with:  uvicorn app.main:app --reload
(from the backend/ directory)
"""

from __future__ import annotations

import logging
import os
import sys

# Force UTF-8 on Windows to avoid charmap codec errors with international chars
os.environ.setdefault("PYTHONUTF8", "1")
if sys.stdout and hasattr(sys.stdout, "reconfigure"):
    try:
        sys.stdout.reconfigure(encoding="utf-8", errors="replace")
        sys.stderr.reconfigure(encoding="utf-8", errors="replace")
    except Exception:
        pass

from fastapi import FastAPI
from fastapi.middleware.cors import CORSMiddleware

from app.config import CORS_ORIGINS

logging.basicConfig(
    level=logging.INFO,
    format="%(levelname)s  %(name)s  %(message)s",
    handlers=[
        logging.StreamHandler(stream=open(os.devnull, "w") if False else sys.stderr),
    ],
)

app = FastAPI(
    title="Cogitate Rater Engine",
    description="Dynamic insurance rater UI — upload any Excel rater, get a web form, calculate premiums.",
    version="0.1.0",
)

# ── CORS ──────────────────────────────────────────────────────────────────
app.add_middleware(
    CORSMiddleware,
    allow_origins=CORS_ORIGINS,
    allow_credentials=True,
    allow_methods=["*"],
    allow_headers=["*"],
)

# ── Routers ───────────────────────────────────────────────────────────────
from app.routers import upload, schema, calculate, validate  # noqa: E402

app.include_router(upload.router, prefix="/api")
app.include_router(schema.router, prefix="/api")
app.include_router(calculate.router, prefix="/api")
app.include_router(validate.router, prefix="/api")


@app.get("/health")
def health_check():
    return {"status": "ok"}
