
from __future__ import annotations

import logging
from fastapi import APIRouter, HTTPException

from app.models.schemas import CalculationRequest
from app.services.calculation_engine import engine
from app.services.rater_store import RaterStore
from app.services.newvalidator import enterprise_validate

logger = logging.getLogger(__name__)

router = APIRouter(tags=["calculate"])
store = RaterStore()


@router.post("/calculate")
def calculate(req: CalculationRequest):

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

    except Exception as e:
        logger.warning("Validator failed: %s", e)
        validation_report = {"validator_error": str(e)}

    try:
        result = engine.calculate(
            rater_id=req.rater_id,
            schema=schema,
            user_inputs=req.inputs,
            workbook_path=wb_path,
        )
    except Exception as e:
        logger.exception("Calculation failed for rater %s", req.rater_id)
        raise HTTPException(500, f"Calculation error: {e}") from e

    # Dynamic input analysis
    try:
        default_result = engine.calculate(
            rater_id=req.rater_id,
            schema=schema,
            user_inputs={},
            workbook_path=wb_path,
        )

        default_premium = default_result.outputs.get("Premium_Total")
        dynamic_premium = result.outputs.get("Premium_Total")

        if default_premium == dynamic_premium:
            validation_report["dynamic_input_analysis"] = {
                "status": "NOT_DYNAMIC",
                "message": "Premium is calculated using default Excel inputs only."
            }
        else:
            validation_report["dynamic_input_analysis"] = {
                "status": "DYNAMIC",
                "message": "Premium recalculates when user inputs change."
            }

    except Exception as e:
        validation_report["dynamic_input_analysis"] = {
            "status": "UNKNOWN",
            "message": str(e)
        }

    result_dict = result.model_dump()
    result_dict["validation"] = validation_report

    return result_dict


@router.post("/calculate/defaults")
def calculate_defaults(req: CalculationRequest):
    req.inputs = {}
    return calculate(req)
