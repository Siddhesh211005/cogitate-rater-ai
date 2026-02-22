import { useCallback, useState } from "react";
import type { RaterSchema } from "./types";
import { fetchSchema } from "./api";
import FileUpload from "./components/FileUpload";
import DynamicForm from "./components/DynamicForm";

function App() {
  const [raterId, setRaterId] = useState<string | null>(null);
  const [schema, setSchema] = useState<RaterSchema | null>(null);
  const [loading, setLoading] = useState(false);
  const [error, setError] = useState<string | null>(null);

  const loadRater = useCallback(async (id: string) => {
    setLoading(true);
    setError(null);
    try {
      const s = await fetchSchema(id);
      setRaterId(id);
      setSchema(s);
    } catch (e: unknown) {
      setError(e instanceof Error ? e.message : String(e));
    } finally {
      setLoading(false);
    }
  }, []);

  const handleUploaded = useCallback(
    (id: string) => {
      loadRater(id);
    },
    [loadRater],
  );

  const handleBack = () => {
    setRaterId(null);
    setSchema(null);
    setError(null);
  };

  return (
    <div className="min-h-screen bg-gray-50">
      {/* Header */}
      <header className="bg-white border-b border-gray-200 shadow-sm">
        <div className="max-w-7xl mx-auto px-4 py-4 flex items-center justify-between">
          <div className="flex items-center gap-3">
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
          {schema && (
            <button
              className="text-sm text-blue-600 hover:text-blue-800 font-medium"
              onClick={handleBack}
            >
              &larr; Back to upload
            </button>
          )}
        </div>
      </header>

      {/* Main content */}
      <main className="max-w-7xl mx-auto px-4 py-8">
        {loading && (
          <div className="text-center py-12 text-gray-500 animate-pulse">
            Loading rater…
          </div>
        )}

        {error && (
          <div className="bg-red-50 border border-red-200 text-red-700 rounded-lg p-4 mb-6">
            {error}
          </div>
        )}

        {!schema && !loading && (
          <div className="space-y-6">
            <div>
              <h2 className="text-xl font-bold text-gray-900 mb-1">
                Upload a Rater
              </h2>
              <p className="text-sm text-gray-500">
                Upload any Excel-based insurance rater (.xlsx). The engine will
                parse its structure, detect inputs/outputs, and generate a
                dynamic form for premium calculation.
              </p>
            </div>

            <FileUpload onUploaded={handleUploaded} />
          </div>
        )}

        {schema && raterId && (
          <DynamicForm raterId={raterId} schema={schema} />
        )}
      </main>

      {/* Footer */}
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
