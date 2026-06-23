import { useState, useCallback } from "react";
import type { SalesData } from "./useSalesData";
import type { WorkerResponse } from "../workers/excelParser.worker";
import ExcelWorker from "../workers/excelParser.worker?worker";

// ─── PERSISTENCE ──────────────────────────────────────────────────────────────
//
// dumpData holds ~75k raw transaction rows (~5–10 MB serialised) which blows the
// ~5 MB localStorage quota.  The file itself is 21 MB — base64 would be 28 MB,
// also impossible to store.
//
// Strategy: before saving, pre-aggregate dumpData into one synthetic DumpRow per
// (AE × customer) pair (summing salesValue + qty).  The real file has ~3,600 such
// pairs ≈ 0.33 MB serialised — well within quota.  AE-level totals stay exact.

const STORAGE_DATA_KEY = "svt_dashboard_data";
const STORAGE_NAME_KEY = "svt_dashboard_filename";
const STORAGE_DUMP_KEY = "svt_dashboard_dump_agg";

interface DumpAgg { n: string; s: string; z: string; c: string; g: string; v: number; q: number }

function loadFromStorage(): { data: SalesData | null; fileName: string | null } {
  try {
    const raw  = localStorage.getItem(STORAGE_DATA_KEY);
    const name = localStorage.getItem(STORAGE_NAME_KEY);
    const agg  = localStorage.getItem(STORAGE_DUMP_KEY);
    if (!raw) return { data: null, fileName: null };
    const data = JSON.parse(raw) as SalesData;
    if (agg) {
      const entries = JSON.parse(agg) as DumpAgg[];
      data.dumpData = entries.map(e => ({
        date: "", supervisor: e.s ?? "", aeName: e.n ?? "", zone: e.z ?? "",
        customerName: e.c ?? "", customerGroup: e.g ?? "", supplier: "", brand: "",
        qty: e.q ?? 0, salesValue: e.v ?? 0,
      }));
    } else {
      data.dumpData = [];
    }
    return { data, fileName: name };
  } catch {
    return { data: null, fileName: null };
  }
}

function saveToStorage(data: SalesData, fileName: string) {
  try {
    const { dumpData: _omit, ...rest } = data;
    localStorage.setItem(STORAGE_DATA_KEY, JSON.stringify(rest));
    localStorage.setItem(STORAGE_NAME_KEY, fileName);
  } catch { /* quota exceeded for non-dump data — unlikely */ }

  try {
    const aggMap = new Map<string, DumpAgg>();
    for (const row of data.dumpData ?? []) {
      const key      = `${row.aeName.toLowerCase()}||${row.customerName.toLowerCase()}`;
      const existing = aggMap.get(key);
      if (existing) {
        existing.v += row.salesValue;
        existing.q += row.qty;
        if (!existing.s && row.supervisor)    existing.s = row.supervisor;
        if (!existing.z && row.zone)          existing.z = row.zone;
        if (!existing.g && row.customerGroup) existing.g = row.customerGroup;
      } else {
        aggMap.set(key, {
          n: row.aeName, s: row.supervisor, z: row.zone,
          c: row.customerName, g: row.customerGroup,
          v: row.salesValue, q: row.qty,
        });
      }
    }
    localStorage.setItem(STORAGE_DUMP_KEY, JSON.stringify([...aggMap.values()]));
  } catch { /* quota exceeded */ }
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
      // Read the file as an ArrayBuffer in the main thread (fast I/O).
      const buffer = await file.arrayBuffer();

      // Offload all XLSX parsing to a Web Worker so the main thread (and the
      // loading spinner) stays responsive during the heavy parse.
      // The buffer is *transferred* (zero-copy) to the worker.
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
