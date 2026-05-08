
import { useCallback, useEffect, useMemo, useRef, useState } from "react";
import type { CalculationResult, RaterField, RaterSchema } from "../types";
import { calculate, calculateDefaults, validateInputs } from "../api";
import FormField from "./FormField";
import PremiumResults from "./PremiumResults";

interface Props {
  raterId: string;
  schema: RaterSchema;
}

function isRatingInput(field: RaterField): boolean {
  return field.impacts_output !== false;
}

export default function DynamicForm({ raterId, schema }: Props) {

  const [values, setValues] = useState<Record<string, unknown>>({});
  const [result, setResult] = useState<CalculationResult | null>(null);
  const [calculating, setCalculating] = useState(false);
  const [error, setError] = useState<string | null>(null);
  const [validationErrors, setValidationErrors] = useState<Record<string, string>>({});

  const debounceRef = useRef<ReturnType<typeof setTimeout> | null>(null);
  const abortRef = useRef<AbortController | null>(null);

  const ratingFields = useMemo(() => {
    return schema.input_fields.filter(isRatingInput);
  }, [schema]);

  const grouped = useMemo(() => {
    const map = new Map<string, RaterField[]>();
    ratingFields.forEach((f) => {
      const group = f.group || "Rating Inputs";
      if (!map.has(group)) map.set(group, []);
      map.get(group)!.push(f);
    });
    return Array.from(map.entries());
  }, [ratingFields]);

  // Client-side validation function
  const validateField = useCallback((field: RaterField, value: unknown): string | null => {
    if (field.validation?.required && (value === "" || value === null || value === undefined)) {
      return `${field.label} is required`;
    }

    if (value !== "" && value !== null && value !== undefined) {
      if (field.field_type === "number") {
        const num = Number(value);
        if (isNaN(num)) return `${field.label} must be a valid number`;

        if (field.validation?.min_value !== null && field.validation?.min_value !== undefined && num < field.validation.min_value) {
          return `${field.label} must be at least ${field.validation.min_value}`;
        }
        if (field.validation?.max_value !== null && field.validation?.max_value !== undefined && num > field.validation.max_value) {
          return `${field.label} must be at most ${field.validation.max_value}`;
        }
      }

      if (field.field_type === "select" && field.options.length > 0) {
        const validValues = field.options.map(opt => String(opt.value));
        if (!validValues.includes(String(value))) {
          return `${field.label} must be one of the available options`;
        }
      }

      if (field.validation?.pattern && typeof value === "string") {
        const regex = new RegExp(field.validation.pattern);
        if (!regex.test(value)) {
          return `${field.label} format is invalid`;
        }
      }
    }

    return null;
  }, []);

  const doCalculate = useCallback(
    (vals: Record<string, unknown>) => {

      abortRef.current?.abort();
      const controller = new AbortController();
      abortRef.current = controller;

      setCalculating(true);

      Promise.all([
        calculate({ rater_id: raterId, inputs: vals }, controller.signal),
        validateInputs({ rater_id: raterId, inputs: vals }, controller.signal),
      ])
        .then(([calcResult, validateResult]) => {
          if (!controller.signal.aborted) {
            calcResult.validation = {
              ...calcResult.validation,
              ...validateResult.validation,
            };
            setResult(calcResult);
            setError(null);
          }
        })
        .catch((e) => {
          if (!controller.signal.aborted) {
            setError(e.message);
          }
        })
        .finally(() => {
          if (!controller.signal.aborted) setCalculating(false);
        });

    },
    [raterId]
  );

  const handleFieldChange = useCallback((name: string, value: unknown) => {
    setValues(prev => {
      const next = { ...prev, [name]: value };

      // Validate single field
      const field = ratingFields.find(f => f.name === name);
      if (field) {
        const error = validateField(field, value);
        setValidationErrors(prevErrors => ({
          ...prevErrors,
          [name]: error || ""
        }));
      }

      // Debounce calculation
      if (debounceRef.current) clearTimeout(debounceRef.current);
      debounceRef.current = setTimeout(() => {
        doCalculate(next);
      }, 500);

      return next;
    });
  }, [ratingFields, validateField, doCalculate]);

  useEffect(() => {
    const defaults: Record<string, unknown> = {};
    schema.input_fields.forEach((f) => {
      defaults[f.name] = f.default_value ?? "";
    });

    setValues(defaults);

    abortRef.current?.abort();
    const controller = new AbortController();
    abortRef.current = controller;

    setCalculating(true);

    calculateDefaults(raterId, controller.signal)
      .then((r) => {
        if (!controller.signal.aborted) {
          setResult(r);
          setError(null);
        }
      })
      .catch((e) => {
        if (!controller.signal.aborted) {
          setError(e.message);
        }
      })
      .finally(() => {
        if (!controller.signal.aborted) setCalculating(false);
      });

  }, [raterId, schema]);

  const handleCalculateNow = () => doCalculate(values);

  return (
    <div className="grid grid-cols-1 lg:grid-cols-5 gap-6">

      <div className="lg:col-span-3 space-y-4">

        {grouped.map(([group, fields]) => (
          <fieldset key={group} className="bg-white border rounded-lg p-4 shadow-sm">

            <legend className="text-sm font-semibold text-gray-600 uppercase">
              {group}
            </legend>

            <div className="grid grid-cols-1 sm:grid-cols-2 gap-4 mt-3">
              {fields.map((f) => (
                <FormField
                  key={f.name}
                  field={f}
                  value={values[f.name]}
                  onChange={handleFieldChange}
                  error={validationErrors[f.name]}
                />
              ))}
            </div>

          </fieldset>
        ))}

        <button
          className="w-full py-3 bg-blue-600 text-white rounded-lg font-semibold"
          onClick={handleCalculateNow}
          disabled={calculating}
        >
          {calculating ? "Calculating..." : "Recalculate Premium"}
        </button>

        {error && (
          <div className="text-red-500 text-sm">
            {error}
          </div>
        )}

      </div>

      <div className="lg:col-span-2 lg:sticky lg:top-6">

        <div className="bg-gray-50 border rounded-lg p-4 shadow-sm">

          <h3 className="text-sm font-semibold text-gray-700 uppercase mb-3">
            Calculated Premium
          </h3>

          <PremiumResults result={result} />

        </div>

      </div>

    </div>
  );
}
