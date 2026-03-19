import json
from pathlib import Path

CACHE_DIR = Path("cache")


def generate_validation_rules(schema, rater_id: str):

    CACHE_DIR.mkdir(exist_ok=True)

    rater_dir = CACHE_DIR / rater_id
    rater_dir.mkdir(exist_ok=True)

    rules_file = rater_dir / "validation_rules.json"

    rules = {"fields": []}

    for field in schema.input_fields:

        rule = {
            "name": field.name,
            "type": field.field_type.value
            if hasattr(field.field_type, "value")
            else str(field.field_type),
        }

        if field.validation:
            if field.validation.min_value is not None:
                rule["min"] = field.validation.min_value

            if field.validation.max_value is not None:
                rule["max"] = field.validation.max_value

        if field.options:
            rule["options"] = [opt.value for opt in field.options]

        rules["fields"].append(rule)

    with open(rules_file, "w") as f:
        json.dump(rules, f, indent=2)

    print("Validation rules saved to:", rules_file)

    return rules