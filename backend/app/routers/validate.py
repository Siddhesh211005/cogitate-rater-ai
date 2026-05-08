from __future__ import annotations

import logging
from fastapi import APIRouter, HTTPException

from app.models.schemas import CalculationRequest
from app.services.newvalidator import enterprise_validate
from app.services.rater_store import RaterStore

logger = logging.getLogger(__name__)
router = APIRouter(tags=["validate"])
store = RaterStore()

@router.post("/validate")
def validate(req: CalculationRequest):
    try:
        schema = store.load_schema(req.rater_id)
    except FileNotFoundError:
        raise HTTPException(404, f"Rater {req.rater_id} not found")

    try:
        wb_path = store.get_workbook_path(req.rater_id)
    except FileNotFoundError:
        raise HTTPException(404, f"Workbook not found for rater {req.rater_id}")

    try:
        with open(wb_path, "rb") as f:
            file_bytes = f.read()
        validation_report = enterprise_validate(req.inputs, file_bytes, schema)
        return {"validation": validation_report}
    except Exception as e:
        logger.exception("Validation failed for rater %s", req.rater_id)
        raise HTTPException(500, f"Validation error: {e}") from e
