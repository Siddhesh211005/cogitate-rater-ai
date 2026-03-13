import { useCallback, useState } from "react";
import type { RaterSchema } from "./types";
import { fetchSchema } from "./api";
import FileUpload from "./components/FileUpload";
import RaterWorkspace from "./components/RaterWorkspace";

// ── Types ────────────────────────────────────────────────────────────────────

interface LoadedRater {
  raterId: string;
  raterName: string;
  schema: RaterSchema;
}

// ── App ──────────────────────────────────────────────────────────────────────

function App() {
  // Array of all currently open rater tabs (insertion order = tab order)
  const [loadedRaters, setLoadedRaters] = useState<LoadedRater[]>([]);
  // "home" = Dashboard tab; any other string = raterId of the active rater tab
  const [activeTab, setActiveTab] = useState<"home" | string>("home");
  // Loading/error state is for the upload→schema fetch only
  const [loading, setLoading] = useState(false);
  const [error, setError] = useState<string | null>(null);

  // Called by FileUpload after a successful upload
  const handleUploaded = useCallback(
    async (id: string) => {
      // If this rater is already open, just switch to its tab
      if (loadedRaters.find((r) => r.raterId === id)) {
        setActiveTab(id);
        return;
      }

      setLoading(true);
      setError(null);
      try {
        const schema = await fetchSchema(id);
        const entry: LoadedRater = {
          raterId: id,
          raterName: schema.rater_name,
          schema,
        };
        setLoadedRaters((prev) => {
          // Guard against duplicate if two uploads finish simultaneously
          if (prev.find((r) => r.raterId === id)) return prev;
          return [...prev, entry];
        });
        setActiveTab(id);
      } catch (e: unknown) {
        setError(e instanceof Error ? e.message : String(e));
      } finally {
        setLoading(false);
      }
    },
    [loadedRaters],
  );

  // Close a rater tab; fall back to the nearest sibling tab or Dashboard
  const closeTab = useCallback(
    (raterId: string) => {
      setLoadedRaters((prev) => {
        const idx = prev.findIndex((r) => r.raterId === raterId);
        const next = prev.filter((r) => r.raterId !== raterId);

        if (activeTab === raterId) {
          if (next.length === 0) {
            setActiveTab("home");
          } else {
            // Prefer the tab to the left; fall back to first remaining tab
            setActiveTab(next[Math.max(0, idx - 1)]?.raterId ?? "home");
          }
        }

        return next;
      });
    },
    [activeTab],
  );

  // ── Render ──────────────────────────────────────────────────────────────────

  return (
    <div className="min-h-screen bg-gray-50">
      {/* ── Header with inline tab strip ── */}
      <header className="bg-white border-b border-gray-200 shadow-sm">
        <div className="max-w-7xl mx-auto px-4 py-3 flex items-center gap-4">
          {/* Brand */}
          <div className="flex items-center gap-3 flex-shrink-0">
            <div className="bg-blue-600 text-white font-bold rounded-lg px-3 py-1.5 text-sm">
              CR
            </div>
            <div>
              <h1 className="text-lg font-bold text-gray-900">
                Cogitate Rater Engine
              </h1>
              <p className="text-xs text-gray-500">
                Dynamic insurance rating platform
              </p>
            </div>
          </div>

          {/* Tab strip */}
          <nav className="flex items-end gap-1 overflow-x-auto flex-1 pl-4 border-l border-gray-200 min-w-0">
            {/* Dashboard tab — always visible */}
            <button
              onClick={() => setActiveTab("home")}
              className={`flex-shrink-0 px-4 py-2 text-sm font-medium rounded-t-lg border border-b-0 transition-colors ${
                activeTab === "home"
                  ? "bg-white border-gray-300 text-blue-600 shadow-sm"
                  : "bg-gray-100 border-transparent text-gray-500 hover:text-gray-700 hover:bg-gray-200"
              }`}
            >
              Dashboard
            </button>

            {/* One tab per loaded rater */}
            {loadedRaters.map((r) => (
              <div
                key={r.raterId}
                className={`flex-shrink-0 flex items-center gap-1 rounded-t-lg border border-b-0 transition-colors ${
                  activeTab === r.raterId
                    ? "bg-white border-gray-300 shadow-sm"
                    : "bg-gray-100 border-transparent hover:bg-gray-200"
                }`}
              >
                <button
                  onClick={() => setActiveTab(r.raterId)}
                  className={`px-3 py-2 text-sm font-medium max-w-[150px] truncate ${
                    activeTab === r.raterId
                      ? "text-blue-600"
                      : "text-gray-500 hover:text-gray-700"
                  }`}
                  title={r.raterName}
                >
                  {r.raterName}
                </button>
                <button
                  onClick={(e) => {
                    e.stopPropagation();
                    closeTab(r.raterId);
                  }}
                  className="pr-2 py-2 text-gray-400 hover:text-red-500 transition-colors text-base leading-none flex-shrink-0"
                  title="Close tab"
                  aria-label={`Close ${r.raterName}`}
                >
                  ×
                </button>
              </div>
            ))}
          </nav>
        </div>
      </header>

      {/* ── Main content ── */}
      <main className="max-w-7xl mx-auto px-4 py-8">
        {/* Loading spinner (only during upload→schema fetch) */}
        {loading && (
          <div className="text-center py-12 text-gray-500 animate-pulse">
            Loading rater…
          </div>
        )}

        {/* Error banner */}
        {error && (
          <div className="bg-red-50 border border-red-200 text-red-700 rounded-lg p-4 mb-6">
            {error}
          </div>
        )}

        {/* ── Dashboard tab ── */}
        {activeTab === "home" && !loading && (
          <div className="space-y-8">
            {/* Upload widget */}
            <div className="space-y-4">
              <div>
                <h2 className="text-xl font-bold text-gray-900 mb-1">
                  Upload a Rater
                </h2>
                <p className="text-sm text-gray-500">
                  Upload any Excel-based insurance rater (.xlsx). The engine
                  will parse its structure, detect inputs/outputs, and generate
                  a dynamic form for premium calculation.
                </p>
              </div>
              <FileUpload onUploaded={handleUploaded} />
            </div>

            {/* Quick-links to open rater tabs */}
            {loadedRaters.length > 0 && (
              <div>
                <h3 className="text-sm font-semibold text-gray-600 uppercase tracking-wide mb-3">
                  Open Raters
                </h3>
                <div className="grid grid-cols-1 sm:grid-cols-2 lg:grid-cols-3 gap-3">
                  {loadedRaters.map((r) => (
                    <button
                      key={r.raterId}
                      onClick={() => setActiveTab(r.raterId)}
                      className="flex items-center justify-between bg-white border border-gray-200 rounded-lg px-4 py-3 hover:border-blue-400 hover:shadow-sm transition-all text-left"
                    >
                      <div className="flex items-center gap-3 min-w-0">
                        <div className="w-2 h-2 rounded-full bg-green-400 flex-shrink-0" />
                        <span className="text-sm font-medium text-gray-800 truncate">
                          {r.raterName}
                        </span>
                      </div>
                      <span className="text-blue-500 text-xs font-medium flex-shrink-0 ml-2">
                        Open →
                      </span>
                    </button>
                  ))}
                </div>
              </div>
            )}
          </div>
        )}

        {/* ── Per-rater DynamicForm instances ──
            ALL instances are mounted simultaneously so React state (values,
            results, drag-drop layout, debounce timers, AbortController) is
            preserved across tab switches. Only the active tab is visible. */}
        {loadedRaters.map((r) => (
          <div
            key={r.raterId}
            style={{ display: activeTab === r.raterId ? "block" : "none" }}
          >
            <RaterWorkspace raterId={r.raterId} schema={r.schema} />
          </div>
        ))}
      </main>

      {/* ── Footer ── */}
      <footer className="border-t border-gray-200 mt-12">
        <div className="max-w-7xl mx-auto px-4 py-4 text-center text-xs text-gray-400">
          Cogitate Rater Engine v0.1 &middot; Dynamic Excel-to-UI premium
          calculation
        </div>
      </footer>
    </div>
  );
}

export default App;
