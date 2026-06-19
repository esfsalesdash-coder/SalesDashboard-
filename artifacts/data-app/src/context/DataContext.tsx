import { createContext, useContext, useState, useEffect, useCallback, ReactNode } from "react";
import { parseExcelFile, ParsedData } from "@/utils/parseExcel";

const STORAGE_KEY = "sales_dashboard_data_v2";

interface DataContextValue {
  data:       ParsedData | null;
  fileName:   string | null;
  loading:    boolean;
  error:      string | null;
  loadFile:   (file: File) => Promise<void>;
  clearFile:  () => void;
  clearError: () => void;
}

const DataContext = createContext<DataContextValue | null>(null);

export function DataProvider({ children }: { children: ReactNode }) {
  const [data,     setData]     = useState<ParsedData | null>(null);
  const [fileName, setFileName] = useState<string | null>(null);
  const [loading,  setLoading]  = useState(false);
  const [error,    setError]    = useState<string | null>(null);

  // On mount: restore the last successfully uploaded file (if any)
  useEffect(() => {
    try {
      const raw = localStorage.getItem(STORAGE_KEY);
      if (raw) {
        const saved = JSON.parse(raw) as { data: ParsedData; fileName: string };
        if (saved?.data && saved?.fileName) {
          setData(saved.data);
          setFileName(saved.fileName);
        }
      }
    } catch {
      // ignore corrupt storage
    }
  }, []);

  const loadFile = useCallback(async (file: File) => {
    // ── STEP 1: immediately wipe everything ──────────────────────────────────
    setLoading(true);
    setError(null);
    setData(null);
    setFileName(null);
    localStorage.removeItem(STORAGE_KEY);

    // ── STEP 2: parse ─────────────────────────────────────────────────────────
    try {
      const parsed = await parseExcelFile(file);
      setData(parsed);
      setFileName(file.name);
      localStorage.setItem(STORAGE_KEY, JSON.stringify({ data: parsed, fileName: file.name }));
    } catch (e) {
      setError(e instanceof Error ? e.message : String(e));
    } finally {
      setLoading(false);
    }
  }, []);

  const clearFile = useCallback(() => {
    localStorage.removeItem(STORAGE_KEY);
    setData(null);
    setFileName(null);
    setError(null);
  }, []);

  const clearError = useCallback(() => setError(null), []);

  return (
    <DataContext.Provider value={{ data, fileName, loading, error, loadFile, clearFile, clearError }}>
      {children}
    </DataContext.Provider>
  );
}

export function useData(): DataContextValue {
  const ctx = useContext(DataContext);
  if (!ctx) throw new Error("useData must be used within DataProvider");
  return ctx;
}
