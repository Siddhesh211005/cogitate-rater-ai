import React from "react";
import type { CalculationResult } from "../types";

interface Props {
  result: CalculationResult | null;
}

export default function PremiumResults({ result }: Props) {
  if (!result) return null;

  const v: any = result.validation || {};

  // 🔥 NEW SAFE LOGIC (does NOT break homeowners)
  const premiumEntry = Object.entries(result.outputs || {}).find(
    ([key, value]) =>
      key.toLowerCase().includes("premium") &&
      typeof value === "number"
  );

  const premium =
    result.outputs?.["Premium_Total"] ??
    result.outputs?.["Premium_Adjusted"] ??
    premiumEntry?.[1] ??
    Object.values(result.outputs || {}).find((v) => typeof v === "number");

  return (
    <div style={{ marginTop: 20 }}>

      <h2>Calculated Premium</h2>

      <div style={{ fontSize: 32, fontWeight: "bold", color: "#2563eb" }}>
        {typeof premium === "number" ? `$${premium}` : "No premium calculated"}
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
      </div>
    </div>
  );
}


// import React from "react";
// import type { CalculationResult } from "../types";

// interface Props {
//   result: CalculationResult | null;
// }

// export default function PremiumResults({ result }: Props) {
//   if (!result) return null;

//   const v: any = result.validation || {};

//   const premium =
//     result.outputs?.["Premium_Total"] ??
//     result.outputs?.["Premium_Adjusted"] ??
//     Object.values(result.outputs || {})[0];

//   return (
//     <div style={{ marginTop: 20 }}>

//       <h2>Calculated Premium</h2>

//       <div style={{ fontSize: 32, fontWeight: "bold", color: "#2563eb" }}>
//         {premium ? `$${premium}` : "No premium calculated"}
//       </div>

//       <div style={{
//         marginTop: 20,
//         padding: 16,
//         border: "1px solid #ddd",
//         borderRadius: 8,
//         background: "#fafafa"
//       }}>

//         <h3>Validator Analysis</h3>

//         {/* Workbook Analysis */}
//         {v.workbook_analysis && (
//           <>
//             <h4>Workbook Analysis</h4>
//             <p>Worksheets: {v.workbook_analysis.worksheets}</p>
//             <p>Total Cells Scanned: {v.workbook_analysis.total_cells_scanned}</p>
//             <p>Formula Cells: {v.workbook_analysis.formula_cells}</p>
//           </>
//         )}

//         {/* Formula Extraction */}
//         {v.formula_extraction && (
//           <>
//             <h4>Formula Extraction</h4>
//             <p>Detected: {v.formula_extraction.detected}</p>
//             <p>Parsed: {v.formula_extraction.parsed}</p>
//             <p>Unsupported: {v.formula_extraction.unsupported}</p>
//           </>
//         )}

//         {/* Premium Driver Analysis */}
//         {v.premium_driver_analysis && (
//           <>
//             <h4>Premium Driver Analysis</h4>
//             <p>
//               Inputs affecting premium:{" "}
//               {v.premium_driver_analysis.inputs_affecting_premium}
//             </p>
//             <p>Unused inputs: {v.premium_driver_analysis.unused_inputs}</p>
//           </>
//         )}

//         {/* Dynamic Input Behaviour */}
//         {v.dynamic_input_analysis && (
//           <>
//             <h4>Dynamic Input Behaviour</h4>
//             <p>{v.dynamic_input_analysis.message}</p>
//           </>
//         )}

//         {/* Unsupported Functions */}
//         {v.unsupported_functions && (
//           <>
//             <h4>Unsupported Excel Functions</h4>
//             {Object.entries(v.unsupported_functions).map(([k, val]) => (
//               <p key={k}>
//                 {k} ({val as number})
//               </p>
//             ))}
//           </>
//         )}

//         {/* Quality Score */}
//         {v.rater_quality_score && (
//           <>
//             <h4>Rater Quality Score</h4>
//             <p>Overall Score: {v.rater_quality_score.overall_score}</p>
//           </>
//         )}
//       </div>
//     </div>
//   );
// }