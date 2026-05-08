import React from "react";
import type { CalculationResult } from "../types";

interface Props {
  result: CalculationResult | null;
}

export default function PremiumResults({ result }: Props) {
  if (!result) return null;

  const v: any = result.validation || {};

  const premium =
    result.outputs?.["Premium_Total"] ??
    result.outputs?.["Premium_Adjusted"] ??
    Object.values(result.outputs || {})[0];

  return (
    <div style={{ marginTop: 20 }}>

      <h2>Calculated Premium</h2>

      <div style={{ fontSize: 32, fontWeight: "bold", color: "#2563eb" }}>
        {premium ? `$${premium}` : "No premium calculated"}
      </div>

      <div style={{
        marginTop: 20,
        padding: 16,
        border: "1px solid #ddd",
        borderRadius: 8,
        background: "#fafafa"
      }}>

        <h3>Validator Analysis</h3>

        {/* Workbook Analysis */}
        {v.workbook_analysis && (
          <>
            <h4>Workbook Analysis</h4>
            <p>Worksheets: {v.workbook_analysis.worksheets}</p>
            <p>Total Cells Scanned: {v.workbook_analysis.total_cells_scanned}</p>
            <p>Formula Cells: {v.workbook_analysis.formula_cells}</p>
          </>
        )}

        {/* Formula Extraction */}
        {v.formula_extraction && (
          <>
            <h4>Formula Extraction</h4>
            <p>Detected: {v.formula_extraction.detected}</p>
            <p>Parsed: {v.formula_extraction.parsed}</p>
            <p>Unsupported: {v.formula_extraction.unsupported}</p>
          </>
        )}

        {/* Premium Driver Analysis */}
        {v.premium_driver_analysis && (
          <>
            <h4>Premium Driver Analysis</h4>
            <p>
              Inputs affecting premium:{" "}
              {v.premium_driver_analysis.inputs_affecting_premium}
            </p>
            <p>Unused inputs: {v.premium_driver_analysis.unused_inputs}</p>
          </>
        )}

        {/* Dynamic Input Behaviour */}
        {v.dynamic_input_analysis && (
          <>
            <h4>Dynamic Input Behaviour</h4>
            <p>{v.dynamic_input_analysis.message}</p>
          </>
        )}

        {/* Unsupported Functions */}
        {v.unsupported_functions && (
          <>
            <h4>Unsupported Excel Functions</h4>
            {Object.entries(v.unsupported_functions).map(([k, val]) => (
              <p key={k}>
                {k} ({val as number})
              </p>
            ))}
          </>
        )}

        {/* Quality Score */}
        {v.rater_quality_score && (
          <>
            <h4>Rater Quality Score</h4>
            <p>Overall Score: {v.rater_quality_score.overall_score}</p>
          </>
        )}

        {/* RISK SCORE */}
        {v.risk_score && (
          <div style={{ marginTop: 16 }}>
            <h4>RISK SCORE</h4>
            <div
              style={{
                display: "inline-block",
                padding: "8px 12px",
                borderRadius: 999,
                color: "white",
                background:
                  v.risk_score?.risk_score >= 80
                    ? "#16a34a"
                    : v.risk_score?.risk_score >= 50
                    ? "#eab308"
                    : "#dc2626",
              }}
            >
              {v.risk_score?.risk_score ?? "N/A"}
            </div>
          </div>
        )}

        {/* SEVERITY */}
        {v.severity && (
          <div style={{ marginTop: 16 }}>
            <h4>SEVERITY</h4>
            <div style={{ display: "flex", gap: 12, flexWrap: "wrap" }}>
              <div
                style={{
                  flex: 1,
                  minWidth: 120,
                  padding: 12,
                  borderRadius: 8,
                  background: "#f87171",
                  color: "white",
                }}
              >
                <strong>Critical</strong>
                <div style={{ marginTop: 8, fontSize: 20 }}>
                  {v.severity?.critical?.length ?? 0}
                </div>
              </div>
              <div
                style={{
                  flex: 1,
                  minWidth: 120,
                  padding: 12,
                  borderRadius: 8,
                  background: "#facc15",
                  color: "#1f2937",
                }}
              >
                <strong>Warning</strong>
                <div style={{ marginTop: 8, fontSize: 20 }}>
                  {v.severity?.warning?.length ?? 0}
                </div>
              </div>
              <div
                style={{
                  flex: 1,
                  minWidth: 120,
                  padding: 12,
                  borderRadius: 8,
                  background: "#60a5fa",
                  color: "white",
                }}
              >
                <strong>Info</strong>
                <div style={{ marginTop: 8, fontSize: 20 }}>
                  {v.severity?.info?.length ?? 0}
                </div>
              </div>
            </div>
          </div>
        )}

        {/* INPUT VALIDATION */}
        {v.input_validation && (
          <div style={{ marginTop: 16 }}>
            <h4>INPUT VALIDATION</h4>
            {v.input_validation?.valid ? (
              <p style={{ color: "#16a34a" }}>All inputs valid</p>
            ) : (
              <div>
                {v.input_validation?.errors?.length ? (
                  <ul style={{ margin: 0, paddingLeft: 18, color: "#dc2626" }}>
                    {v.input_validation.errors.map((error: string, idx: number) => (
                      <li key={idx}>{error}</li>
                    ))}
                  </ul>
                ) : (
                  <p style={{ color: "#dc2626" }}>Validation failed</p>
                )}
              </div>
            )}
          </div>
        )}

        {/* CROSS FIELD VALIDATION */}
        {v.cross_field_validation && (
          <div style={{ marginTop: 16 }}>
            <h4>CROSS FIELD VALIDATION</h4>
            {v.cross_field_validation?.issues?.length ? (
              <ul style={{ margin: 0, paddingLeft: 18, color: "#92400e" }}>
                {v.cross_field_validation.issues.map((issue: string, idx: number) => (
                  <li key={idx}>{issue}</li>
                ))}
              </ul>
            ) : (
              <p style={{ color: "#16a34a" }}>No issues</p>
            )}
          </div>
        )}

        {/* BUSINESS RULES */}
        {v.business_rules && (
          <div style={{ marginTop: 16 }}>
            <h4>BUSINESS RULES</h4>
            {v.business_rules?.rules_triggered?.length ? (
              <ul style={{ margin: 0, paddingLeft: 18 }}>
                {v.business_rules.rules_triggered.map((rule: string, idx: number) => (
                  <li key={idx}>{rule}</li>
                ))}
              </ul>
            ) : (
              <p>No rules triggered</p>
            )}
          </div>
        )}

        {/* COMPLIANCE */}
        {v.compliance && (
          <div style={{ marginTop: 16 }}>
            <h4>COMPLIANCE</h4>
            {v.compliance?.compliance_issues?.length ? (
              <ul style={{ margin: 0, paddingLeft: 18, color: "#dc2626" }}>
                {v.compliance.compliance_issues.map((issue: string, idx: number) => (
                  <li key={idx}>{issue}</li>
                ))}
              </ul>
            ) : (
              <p style={{ color: "#16a34a" }}>Compliant</p>
            )}
          </div>
        )}

        {/* EXPLAINABILITY */}
        {v.explainability && (
          <div style={{ marginTop: 16 }}>
            <h4>EXPLAINABILITY</h4>
            {v.explainability?.explanations?.length ? (
              <ul style={{ margin: 0, paddingLeft: 18 }}>
                {v.explainability.explanations.map((item: string, idx: number) => (
                  <li key={idx}>{item}</li>
                ))}
              </ul>
            ) : (
              <p>No explanations available</p>
            )}
          </div>
        )}

        {/* DATA PROFILING */}
        {v.data_profiling && (
          <div style={{ marginTop: 16 }}>
            <h4>DATA PROFILING</h4>
            <p>Null count: {v.data_profiling?.null_count ?? 0}</p>
            {v.data_profiling?.outliers?.length ? (
              <ul style={{ margin: 0, paddingLeft: 18 }}>
                {v.data_profiling.outliers.map((outlier: string, idx: number) => (
                  <li key={idx}>{outlier}</li>
                ))}
              </ul>
            ) : (
              <p>No outliers detected</p>
            )}
          </div>
        )}

        {/* SCHEMA DRIFT */}
        {v.schema_drift && (
          <div style={{ marginTop: 16, marginBottom: 4 }}>
            <h4>SCHEMA DRIFT</h4>
            {(!v.schema_drift?.added?.length && !v.schema_drift?.removed?.length) ? (
              <p style={{ color: "#16a34a" }}>No drift</p>
            ) : (
              <>
                {v.schema_drift?.added?.length ? (
                  <div style={{ marginBottom: 8, color: "#0ea5e9" }}>
                    <strong>Added fields:</strong>
                    <ul style={{ margin: 4, paddingLeft: 18 }}>
                      {v.schema_drift.added.map((field: string, idx: number) => (
                        <li key={idx}>{field}</li>
                      ))}
                    </ul>
                  </div>
                ) : null}
                {v.schema_drift?.removed?.length ? (
                  <div style={{ color: "#dc2626" }}>
                    <strong>Removed fields:</strong>
                    <ul style={{ margin: 4, paddingLeft: 18 }}>
                      {v.schema_drift.removed.map((field: string, idx: number) => (
                        <li key={idx}>{field}</li>
                      ))}
                    </ul>
                  </div>
                ) : null}
              </>
            )}
          </div>
        )}
      </div>
    </div>
  );
}