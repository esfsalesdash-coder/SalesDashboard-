import { createContext, useContext, useState, useEffect, useCallback, ReactNode } from "react";
import { parseExcelFile, ParsedData } from "@/utils/parseExcel";
import * as staticData from "@/data/salesData";

const STORAGE_KEY = "sales_dashboard_data";

function buildStaticData(): ParsedData {
  return {
    reportDate: staticData.reportDate,
    timeGonePct: staticData.timeGonePct,
    daysGone: staticData.daysGone,
    daysTotal: staticData.daysTotal,
    overallKPIs: staticData.overallKPIs,
    supervisorData: staticData.supervisorData,
    supervisorBrandSplit: staticData.supervisorBrandSplit,
    keyAccountsData: staticData.keyAccountsData,
    brandData: staticData.brandData,
    salesExecData: staticData.salesExecData,
  };
}

interface DataContextValue {
  data: ParsedData;
  fileName: string | null;
  loading: boolean;
  error: string | null;
  loadFile: (file: File) => Promise<void>;
  clearFile: () => void;
}

const DataContext = createContext<DataContextValue | null>(null);

export function DataProvider({ children }: { children: ReactNode }) {
  const [data, setData] = useState<ParsedData>(buildStaticData);
  const [fileName, setFileName] = useState<string | null>(null);
  const [loading, setLoading] = useState(false);
  const [error, setError] = useState<string | null>(null);

  // On mount, restore from localStorage
  useEffect(() => {
    try {
      const raw = localStorage.getItem(STORAGE_KEY);
      if (raw) {
        const parsed = JSON.parse(raw) as { data: ParsedData; fileName: string };
        setData(parsed.data);
        setFileName(parsed.fileName);
      }
    } catch {
      // ignore corrupt storage
    }
  }, []);

  const loadFile = useCallback(async (file: File) => {
    setLoading(true);
    setError(null);
    try {
      const parsed = await parseExcelFile(file);
      // If supervisor data came back empty, fall back to static
      if (parsed.supervisorData.length === 0) {
        parsed.supervisorData = staticData.supervisorData;
      }
      if (parsed.keyAccountsData.length === 0) {
        parsed.keyAccountsData = staticData.keyAccountsData;
      }
      if (parsed.supervisorBrandSplit.length === 0) {
        parsed.supervisorBrandSplit = staticData.supervisorBrandSplit;
      }
      if (parsed.overallKPIs.totalTarget === 0) {
        parsed.overallKPIs = staticData.overallKPIs;
      }
      setData(parsed);
      setFileName(file.name);
      localStorage.setItem(STORAGE_KEY, JSON.stringify({ data: parsed, fileName: file.name }));
    } catch (e) {
      setError(`Failed to parse file: ${e instanceof Error ? e.message : String(e)}`);
    } finally {
      setLoading(false);
    }
  }, []);

  const clearFile = useCallback(() => {
    localStorage.removeItem(STORAGE_KEY);
    setData(buildStaticData());
    setFileName(null);
    setError(null);
  }, []);

  return (
    <DataContext.Provider value={{ data, fileName, loading, error, loadFile, clearFile }}>
      {children}
    </DataContext.Provider>
  );
}

export function useData(): DataContextValue {
  const ctx = useContext(DataContext);
  if (!ctx) throw new Error("useData must be used within DataProvider");
  return ctx;
}
