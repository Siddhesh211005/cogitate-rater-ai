interface Props {
  outputs: Record<string, unknown>;
  warnings: string[];
  refer: boolean;
  calculating?: boolean;
}

// ── Helpers ──────────────────────────────────────────────────────────────

/** Keywords that identify a "final premium" row (highlighted at top). */
const FINAL_KEYWORDS = [
  "final_premium",
  "final_premium_prior",
  "total_premium",
  "premium_total",
  "total_adjusted_premium",
  "net_premium",
];

/**
 * Keywords that identify a "significant" output row — premiums, fees,
 * taxes, and totals that the user actually cares about.
 */
const SIGNIFICANT_KEYWORDS = [
  "premium",
  "total",
  "tax",
  "fee",
  "empa",
  "surcharge",
  "commission",
  "net_",
  "gross_",
  "final",
];

/** Values that represent formula evaluation errors. */
function isErrorValue(val: unknown): boolean {
  if (typeof val !== "string") return false;
  return /^#(NAME\?|REF!|VALUE!|N\/A|DIV\/0!|NULL!)$/i.test(val);
}

/** True if the value looks like an unresolved formula / cell reference string. */
function isFormulaString(val: unknown): boolean {
  if (typeof val !== "string") return false;
  const s = val.trim();
  // Excel function calls: VLOOKUP(...), IF(...), SUM(...), etc.
  if (/\b(VLOOKUP|HLOOKUP|INDEX|MATCH|IF|SUM|SUMIF|COUNTIF|AVERAGE|MIN|MAX|LEFT|RIGHT|MID|ROUND|IFERROR|AND|OR|NOT|TRIM|CONCATENATE|CHOOSE|OFFSET|INDIRECT|LOOKUP|TEXT|VALUE)\s*\(/i.test(s))
    return true;
  // Cell reference arithmetic: C36*B33*C23, B38*B13
  if (/^[A-Z]{1,3}\d{1,6}\s*[\*\+\-\/\^]\s*[A-Z]{1,3}\d{1,6}/i.test(s))
    return true;
  // Sheet!Cell references: Rater!B1, 'Pick List'!A44
  if (/[A-Za-z0-9_ ]+![A-Z]{1,3}\d{1,6}/i.test(s) && s.length < 80)
    return true;
  return false;
}

/** Values that are not useful for display. */
function isSkippableValue(val: unknown): boolean {
  if (val === null || val === undefined) return true;
  if (isFormulaString(val)) return true;
  if (typeof val === "string") {
    const s = val.trim();
    if (s === "" || s === "N/A") return true;
    if (/^v\d/i.test(s)) return true;
  }
  return false;
}

/** True when the key looks like a final-premium line. */
function isFinalPremium(key: string): boolean {
  const lower = key.toLowerCase();
  if (lower === "premium" || lower === "final" || lower === "total") return true;
  return FINAL_KEYWORDS.some((kw) => lower.includes(kw));
}

/** True when the key matches a "significant" output (premium, fee, tax, total). */
function isSignificantOutput(key: string): boolean {
  if (isFinalPremium(key)) return true;
  const lower = key.toLowerCase();
  return SIGNIFICANT_KEYWORDS.some((kw) => lower.includes(kw));
}

function formatLabel(key: string): string {
  return key
    .replace(/^\d+_/, "")
    .replace(/_/g, " ")
    .replace(/\b\w/g, (c) => c.toUpperCase())
    .replace(/\bMm\b/g, "MM")
    .replace(/\bIdl\b/g, "IDL")
    .replace(/\bDic\b/g, "DIC")
    .replace(/\bSec\b/g, "SEC")
    .replace(/\bErp\b/g, "ERP")
    .replace(/\bAop\b/g, "AOP")
    .replace(/\bD O\b/g, "D&O")
    .replace(/\bM A\b/g, "M&A");
}

function formatValue(val: unknown): string {
  if (isErrorValue(val)) return String(val);
  if (typeof val === "number") {
    if (Math.abs(val) < 10 && val !== Math.floor(val)) {
      return val.toLocaleString("en-US", {
        minimumFractionDigits: 2,
        maximumFractionDigits: 4,
      });
    }
    return val.toLocaleString("en-US", {
      style: "currency",
      currency: "USD",
      minimumFractionDigits: 0,
      maximumFractionDigits: 0,
    });
  }
  return String(val ?? "—");
}

// ── Component ────────────────────────────────────────────────────────────

export default function PremiumResults({
  outputs,
  warnings,
  refer,
  calculating,
}: Props) {
  const entries = Object.entries(outputs).filter(
    ([, v]) => !isSkippableValue(v),
  );

  // Classify into: finals (highlighted), significant (shown), details (collapsed)
  const finals: [string, unknown][] = [];
  const significant: [string, unknown][] = [];
  const details: [string, unknown][] = [];

  for (const [k, v] of entries) {
    if (isFinalPremium(k)) finals.push([k, v]);
    else if (isSignificantOutput(k)) significant.push([k, v]);
    else details.push([k, v]);
  }

  const hasErrors = entries.some(([, v]) => isErrorValue(v));

  if (entries.length === 0 && !calculating) {
    return (
      <p className="text-center py-6 text-gray-400 text-sm">
        No outputs available.
      </p>
    );
  }

  return (
    <div className="space-y-4">
      {calculating && (
        <div className="text-center py-3 text-blue-600 text-sm animate-pulse font-medium">
          Recalculating…
        </div>
      )}

      {/* ── Key Outputs Table ───────────────────────────────────────── */}
      <div className="overflow-hidden rounded-lg border border-gray-200 shadow-sm">
        <table className="w-full text-sm">
          <thead>
            <tr className="bg-gray-50 border-b border-gray-200">
              <th className="text-left px-4 py-2.5 font-semibold text-gray-600">
                Output
              </th>
              <th className="text-right px-4 py-2.5 font-semibold text-gray-600">
                Value
              </th>
            </tr>
          </thead>
          <tbody className="divide-y divide-gray-100">
            {/* Significant rows (premiums, fees, taxes) */}
            {significant.map(([key, val]) => {
              const err = isErrorValue(val);
              return (
                <tr key={key} className={err ? "bg-red-50/40" : "bg-white"}>
                  <td className="px-4 py-2.5 text-gray-700">
                    {formatLabel(key)}
                  </td>
                  <td
                    className={`px-4 py-2.5 text-right tabular-nums font-medium ${
                      err ? "text-red-400 italic" : "text-gray-900"
                    }`}
                  >
                    {formatValue(val)}
                  </td>
                </tr>
              );
            })}

            {/* Final premium / total rows — highlighted */}
            {finals.map(([key, val]) => {
              const err = isErrorValue(val);
              return (
                <tr
                  key={key}
                  className="bg-blue-600 text-white font-semibold"
                >
                  <td className="px-4 py-3">{formatLabel(key)}</td>
                  <td
                    className={`px-4 py-3 text-right tabular-nums text-lg ${
                      err ? "text-red-200 italic font-normal" : ""
                    }`}
                  >
                    {formatValue(val)}
                  </td>
                </tr>
              );
            })}
          </tbody>
        </table>
      </div>

      {/* ── Collapsible detail rows ─────────────────────────────────── */}
      {details.length > 0 && (
        <details className="text-sm">
          <summary className="cursor-pointer text-gray-400 hover:text-gray-600 font-medium text-xs">
            {details.length} additional output detail{details.length > 1 ? "s" : ""}
          </summary>
          <div className="mt-2 overflow-hidden rounded-lg border border-gray-200 shadow-sm">
            <table className="w-full text-sm">
              <tbody className="divide-y divide-gray-100">
                {details.map(([key, val]) => {
                  const err = isErrorValue(val);
                  return (
                    <tr key={key} className={err ? "bg-red-50/40" : "bg-white"}>
                      <td className="px-4 py-2 text-gray-500">
                        {formatLabel(key)}
                      </td>
                      <td
                        className={`px-4 py-2 text-right tabular-nums ${
                          err ? "text-red-400 italic" : "text-gray-600"
                        }`}
                      >
                        {formatValue(val)}
                      </td>
                    </tr>
                  );
                })}
              </tbody>
            </table>
          </div>
        </details>
      )}

      {hasErrors && (
        <div className="bg-amber-50 border border-amber-200 rounded-lg p-3 text-amber-800 text-xs">
          Some outputs show formula errors (e.g.&nbsp;<code>#NAME?</code>).
          This means the workbook uses Excel functions not supported by the
          calculation engine. These values are correct in the original
          spreadsheet.
        </div>
      )}

      {refer && (
        <div className="bg-amber-50 border border-amber-200 rounded-lg p-3 text-amber-800 text-sm font-medium">
          ⚠ This risk requires manual referral.
        </div>
      )}

      {warnings.length > 0 && (
        <details className="text-xs">
          <summary className="text-gray-400 cursor-pointer hover:text-gray-600">
            {warnings.length} calculation note{warnings.length > 1 ? "s" : ""}
          </summary>
          <div className="mt-1 space-y-0.5 pl-3">
            {warnings.map((w, i) => (
              <p key={i} className="text-amber-500">
                {w}
              </p>
            ))}
          </div>
        </details>
      )}
    </div>
  );
}
