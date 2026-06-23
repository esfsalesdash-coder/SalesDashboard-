import { useState, useCallback } from "react";
import type { SalesData } from "./useSalesData";
import type { WorkerResponse } from "../workers/excelParser.worker";
import ExcelWorker from "../workers/excelParser.worker?worker";

// ─── PERSISTENCE ──────────────────────────────────────────────────────────────

const STORAGE_DATA_KEY = "svt_dashboard_data";
const STORAGE_NAME_KEY = "svt_dashboard_filename";

function loadFromStorage(): { data: SalesData | null; fileName: string | null } {
  try {
    const raw  = localStorage.getItem(STORAGE_DATA_KEY);
    const name = localStorage.getItem(STORAGE_NAME_KEY);
    if (!raw) return { data: null, fileName: null };
    const data = JSON.parse(raw) as SalesData;
    return { data, fileName: name };
  } catch {
    return { data: null, fileName: null };
  }
}

function saveToStorage(data: SalesData, fileName: string) {
  try {
    localStorage.setItem(STORAGE_DATA_KEY, JSON.stringify(data));
    localStorage.setItem(STORAGE_NAME_KEY, fileName);
  } catch { /* quota exceeded — unlikely for summary-only data */ }
}

// ─── HOOK ─────────────────────────────────────────────────────────────────────

function parseDataDate(reportDate: string, summaryTab: string): Date | null {
  const direct = new Date(reportDate);
  if (!isNaN(direct.getTime())) return direct;
  const MONTHS: Record<string, number> = {
    jan:0, feb:1, mar:2, apr:3, may:4, jun:5,
    jul:6, aug:7, sep:8, oct:9, nov:10, dec:11,
  };
  const m = summaryTab.trim().match(/^([a-z]{3})[a-z]*\s+(\d{4})/i);
  if (!m) return null;
  const monthIdx = MONTHS[m[1]!.toLowerCase()];
  const year     = parseInt(m[2]!, 10);
  if (monthIdx === undefined || isNaN(year)) return null;
  return new Date(year, monthIdx, 1);
}

export interface UseExcelDataResult {
  data: SalesData | null;
  loading: boolean;
  error: string | null;
  fileName: string | null;
  loadFile: (file: File) => Promise<void>;
}

export function useExcelData(): UseExcelDataResult {
  const [data,     setData]     = useState<SalesData | null>(() => loadFromStorage().data);
  const [loading,  setLoading]  = useState(false);
  const [error,    setError]    = useState<string | null>(null);
  const [fileName, setFileName] = useState<string | null>(() => loadFromStorage().fileName);

  const loadFile = useCallback(async (file: File) => {
    setLoading(true);
    setError(null);
    setFileName(file.name);

    try {
      const buffer = await file.arrayBuffer();

      const result = await new Promise<WorkerResponse>((resolve, reject) => {
        const worker = new ExcelWorker();
        worker.onmessage = (e: MessageEvent<WorkerResponse>) => {
          worker.terminate();
          resolve(e.data);
        };
        worker.onerror = (e: ErrorEvent) => {
          worker.terminate();
          reject(new Error(e.message));
        };
        worker.postMessage({ buffer }, [buffer]);
      });

      if (!result.ok) {
        setError(result.error);
        setData(null);
      } else {
        setData(result.data);
        setError(null);
        saveToStorage(result.data, file.name);
      }
    } catch {
      setError("Dashboard cannot read this file — expected a Sales vs. Target data file.");
      setData(null);
    } finally {
      setLoading(false);
    }
  }, []);

  return { data, loading, error, fileName, loadFile };
}

// Exported helper — derive the report Date from a loaded SalesData.
export function getDataDate(data: SalesData, summaryTabHint?: string): Date | null {
  return parseDataDate(data.reportDate, summaryTabHint ?? data.reportDate);
}
