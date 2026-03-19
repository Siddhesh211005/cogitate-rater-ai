
import { useCallback, useEffect, useMemo, useRef, useState } from "react";
import type { CalculationResult, RaterField, RaterSchema } from "../types";
import { calculate, calculateDefaults } from "../api";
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

  const doCalculate = useCallback(
    (vals: Record<string, unknown>) => {

      abortRef.current?.abort();
      const controller = new AbortController();
      abortRef.current = controller;

      setCalculating(true);

      calculate({ rater_id: raterId, inputs: vals }, controller.signal)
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

    },
    [raterId]
  );

  const handleChange = useCallback(
    (name: string, value: unknown) => {
      setValues((prev) => {
        const next = { ...prev, [name]: value };

        if (debounceRef.current) clearTimeout(debounceRef.current);

        debounceRef.current = setTimeout(() => {
          doCalculate(next);
        }, 500);

        return next;
      });
    },
    [doCalculate]
  );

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
                  onChange={handleChange}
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
