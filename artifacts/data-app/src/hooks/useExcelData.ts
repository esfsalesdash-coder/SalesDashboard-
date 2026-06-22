import { useState, useCallback } from "react";
import * as XLSX from "xlsx";
import type { SalesData } from "./useSalesData";

// ─── HELPERS (mirrors server-side parser) ─────────────────────────────────────

function num(v: string | number | undefined | null): number {
  if (v === undefined || v === null) return 0;
  const s = String(v).trim().replace(/,/g, "").replace(/\s/g, "");
  if (s === "" || s === "-") return 0;
  const neg = s.startsWith("(") && s.endsWith(")");
  const clean = neg ? s.slice(1, -1) : s;
  const n = parseFloat(clean);
  return isNaN(n) ? 0 : neg ? -n : n;
}

function pct(mtd: number, target: number): number {
  if (target <= 0) return 0;
  return +((mtd / target) * 100).toFixed(1);
}

type SheetRow = (string | number | null | undefined)[];

function sheetToRows(ws: XLSX.WorkSheet): SheetRow[] {
  const raw = XLSX.utils.sheet_to_json<(string | number | null)[]>(ws, {
    header: 1,
    defval: "",
    raw: false,
  });
  return raw as SheetRow[];
}

function str(v: string | number | null | undefined): string {
  return v == null ? "" : String(v).trim();
}

// ─── VALIDATION ───────────────────────────────────────────────────────────────

function findSummaryTab(names: string[]): string | null {
  const monthPattern = /^(jan|feb|mar|apr|may|jun|jul|aug|sep|oct|nov|dec)[a-z]*\s+\d{4}\s+summary$/i;
  return names.find(n => monthPattern.test(n.trim())) ?? null;
}

function validateWorkbook(wb: XLSX.WorkBook): { valid: boolean; summaryTab: string; error?: string } {
  const names = wb.SheetNames;
  const summaryTab = findSummaryTab(names);

  if (!summaryTab) {
    return { valid: false, summaryTab: "", error: "Dashboard cannot read this file — expected a Sales vs. Target data file (missing monthly summary sheet like 'JUNE 2026 Summary')." };
  }

  const hasSupervisor = names.some(n => /supervisor\s+summary/i.test(n));
  const hasBrand = names.some(n => /brandwise\s+perf/i.test(n));

  if (!hasSupervisor || !hasBrand) {
    return { valid: false, summaryTab: "", error: "Dashboard cannot read this file — expected a Sales vs. Target data file (missing 'Supervisor Summary' or 'Brandwise Performance' sheet)." };
  }

  const ws = wb.Sheets[summaryTab]!;
  const rows = sheetToRows(ws);
  const headerCell = str(rows[0]?.[0]);
  if (!headerCell.toUpperCase().includes("ACHIEVEMENT VS. TARGET")) {
    return { valid: false, summaryTab: "", error: "Dashboard cannot read this file — expected a Sales vs. Target data file (header row not recognised)." };
  }

  return { valid: true, summaryTab };
}

// ─── PARSER ───────────────────────────────────────────────────────────────────

function parseWorkbook(wb: XLSX.WorkBook, summaryTab: string): SalesData {
  const svSummaryName = wb.SheetNames.find(n => /supervisor\s+summary/i.test(n))!;
  const brandwiseName = wb.SheetNames.find(n => /brandwise\s+perf/i.test(n))!;

  const juneSummaryRows = sheetToRows(wb.Sheets[summaryTab]!);
  const supervisorSummaryRows = sheetToRows(wb.Sheets[svSummaryName]!);
  const brandwiseRows = sheetToRows(wb.Sheets[brandwiseName]!);

  // ── Header: report date + time gone ─────────────────────────────────────────
  const headerRow = juneSummaryRows[0] ?? [];
  const headerStr = str(headerRow[0]);
  const reportDateMatch = headerStr.match(/ACHIEVEMENT VS\.\s*TARGET\s*[-–]\s*(.+)/i);
  const reportDate = reportDateMatch ? reportDateMatch[1].trim() : summaryTab;
  const timeGonePctRaw = str(headerRow[6]).replace("%", "").trim();
  const timeGonePct = parseFloat(timeGonePctRaw) || 0;
  const daysTotal = 30;
  const daysGone = Math.round((timeGonePct / 100) * daysTotal);

  // ── Sales exec / supervisor / manager parsing ────────────────────────────────
  const SECTION_LABELS = new Set([
    "PRESELL & VANSALES SUPERVISORS", "PRESELL TEAM", "WHOLESALES",
    "OUT OF HOME", "VANSALES REPRESENTATIVES", "PRESELL & VANSALES",
  ]);
  const KNOWN_MANAGERS = ["RICHARD", "JIHAD", "DARIO", "SARAH M.", "SARA MOEEL"];

  function isManagerTotalRow(row: SheetRow) {
    const a = str(row[0]).toUpperCase();
    return KNOWN_MANAGERS.some(m => a === `${m} TOTAL`);
  }
  function isTotalRow(row: SheetRow) { return str(row[0]).toUpperCase().endsWith(" TOTAL"); }
  function isSupervisorSelfRow(row: SheetRow) {
    const a = str(row[0]).toUpperCase();
    const b = str(row[1]).toUpperCase();
    return a !== "" && b !== "" && a === b;
  }
  function isSectionLabel(row: SheetRow) {
    return SECTION_LABELS.has(str(row[0]).toUpperCase().replace(/\s+/g, " "));
  }

  const supervisorMap = new Map<string, { target: number; mtd: number; daily: number }>();
  const salesExecData: SalesData["salesExecData"] = [];

  for (let i = 2; i < juneSummaryRows.length; i++) {
    const row = juneSummaryRows[i]!;
    if (row.every(c => !str(c))) continue;

    const colA = str(row[0]);
    const colB = str(row[1]);
    const colC = str(row[2]);
    const target = num(row[3]);
    const mtd = num(row[5]);
    const dailyVal = num(row[4]);

    if (colA.toUpperCase().startsWith("ESF RETAIL")) break;
    if (isManagerTotalRow(row)) continue;

    if (isSupervisorSelfRow(row)) {
      const svName = colA.charAt(0).toUpperCase() + colA.slice(1).toLowerCase();
      if (!supervisorMap.has(svName)) supervisorMap.set(svName, { target, mtd, daily: dailyVal });
      continue;
    }
    if (isSectionLabel(row)) continue;

    if (isTotalRow(row) && !colB) {
      const nameRaw = colA.replace(/ TOTAL$/i, "").trim();
      if (nameRaw && !KNOWN_MANAGERS.includes(nameRaw.toUpperCase())) {
        const svName = nameRaw.charAt(0).toUpperCase() + nameRaw.slice(1).toLowerCase();
        supervisorMap.set(svName, { target, mtd, daily: dailyVal });
      }
      continue;
    }

    if (colA && colB) {
      const nameClean = colB.replace(/^\d+\s+/, "").trim();
      const svName = colA.charAt(0).toUpperCase() + colA.slice(1).toLowerCase();
      salesExecData.push({ supervisor: svName, name: nameClean, zone: colC, target, mtd, pct: pct(mtd, target), dailyAvg: dailyVal });
    }
  }

  // ── Supervisor Summary ───────────────────────────────────────────────────────
  const supervisorBrandTargetSplit: SalesData["supervisorBrandTargetSplit"] = [];
  const supervisorBrandSplit: SalesData["supervisorBrandSplit"] = [];
  let currentManager = "";

  for (let i = 2; i < supervisorSummaryRows.length; i++) {
    const row = supervisorSummaryRows[i]!;
    if (row.every(c => !str(c))) continue;

    const mgr = str(row[0]);
    const sv = str(row[1]);
    if (sv.toLowerCase() === "total") break;
    if (mgr) currentManager = mgr;
    if (!sv || !currentManager) continue;

    const indomieTarget = num(row[6]);
    const otherTarget = num(row[7]);
    const total = num(row[8]) || (indomieTarget + otherTarget);
    const indomie_mtd = num(row[9]);
    const other_mtd = num(row[10]);
    const mtdTotal = num(row[11]) || (indomie_mtd + other_mtd);
    const svTarget = num(row[4]) || total;

    const svNorm = sv === "E-COMMERCE" ? "E-Com" :
      sv === "Pharma / Out of Home" ? "OOH/Dario" :
      sv.charAt(0).toUpperCase() + sv.slice(1).toLowerCase();
    const mgrNorm = currentManager === "Sarah M." ? "Sarah M." : currentManager;

    supervisorBrandTargetSplit.push({ name: svNorm, manager: mgrNorm, indomie: indomieTarget, other: otherTarget, total });
    supervisorBrandSplit.push({ name: svNorm, indomie: indomie_mtd, other: other_mtd, total: mtdTotal, target: svTarget, pct: pct(mtdTotal, svTarget) });
  }

  // De-duplicate (last occurrence wins)
  const btsMap = new Map<string, (typeof supervisorBrandTargetSplit)[0]>();
  for (const e of supervisorBrandTargetSplit) btsMap.set(e.name, e);
  const btsDeduped = [...btsMap.values()];

  const bsMap = new Map<string, (typeof supervisorBrandSplit)[0]>();
  for (const e of supervisorBrandSplit) bsMap.set(e.name, e);
  const bsDeduped = [...bsMap.values()];

  // ── KAM parsing ─────────────────────────────────────────────────────────────
  const keyAccountsData: SalesData["keyAccountsData"] = [];
  let inKamSection = false;
  let currentKam = "";

  for (let i = 0; i < supervisorSummaryRows.length; i++) {
    const row = supervisorSummaryRows[i]!;
    if (row.every(c => !str(c))) continue;

    const colA = str(row[0]);
    const colB = str(row[1]);

    if (colA === "KEY ACCOUNTS" && colB === "CUSTOMER GROUPS") { inKamSection = true; continue; }
    if (!inKamSection) continue;
    if (!colA && !colB) continue;
    if (colB.toUpperCase() === "TOTAL" || colA.toUpperCase().includes("TOTAL")) continue;

    const colD = str(row[3]).toUpperCase();
    const colG = str(row[6]).toUpperCase();
    if (colD === "CHANNEL" || colG === "ZONE MANAGER") continue;
    if (["VANS", "PRESELL", "B-CLASS AIN"].includes(colA.toUpperCase())) continue;

    const indomie_target = num(row[6]);
    const other_target = num(row[7]);
    const target = num(row[8]) || (indomie_target + other_target);
    const indomie_mtd = num(row[9]);
    const other_mtd = num(row[10]);
    const mtd = num(row[11]) || (indomie_mtd + other_mtd);

    if (target === 0 && mtd === 0 && !colB) continue;

    const DEEPSHIKA_KAES = ["RACHA /ZIDAN", "RACHA/ZIDAN", "MANJU", "AFROZE"];
    const RINU_KAES = ["RINU", "RANI"];
    const kaeUpper = colA.toUpperCase();
    if (DEEPSHIKA_KAES.some(k => kaeUpper.includes(k.split("/")[0]!))) currentKam = "Deepshikha";
    else if (RINU_KAES.some(k => kaeUpper === k)) currentKam = "Rinu";
    else if (/^sara[h]?\s+(m\.|moeel)$/i.test(colA)) continue;

    if (!currentKam || !colA) continue;
    if (target === 0 && mtd === 0) continue;

    keyAccountsData.push({
      kam: currentKam, manager: colA, group: colB,
      target, mtd, pct: pct(mtd, target),
      indomie_target, other_target, indomie_mtd, other_mtd,
    });
  }

  // KAM summaries
  const kamMap = new Map<string, { target: number; mtd: number; indomie_target: number; other_target: number; indomie_mtd: number; other_mtd: number }>();
  for (const ka of keyAccountsData) {
    const cur = kamMap.get(ka.kam) ?? { target: 0, mtd: 0, indomie_target: 0, other_target: 0, indomie_mtd: 0, other_mtd: 0 };
    kamMap.set(ka.kam, { target: cur.target + ka.target, mtd: cur.mtd + ka.mtd, indomie_target: cur.indomie_target + ka.indomie_target, other_target: cur.other_target + ka.other_target, indomie_mtd: cur.indomie_mtd + ka.indomie_mtd, other_mtd: cur.other_mtd + ka.other_mtd });
  }
  const kamData = [...kamMap.entries()].map(([name, v]) => ({ name, ...v, pct: pct(v.mtd, v.target) }));

  // ── Supervisor & manager arrays ──────────────────────────────────────────────
  const PSEUDO_SUPERVISORS = new Set(["OOH/Dario"]);
  const supervisorData: SalesData["supervisorData"] = bsDeduped
    .filter(sv => !PSEUDO_SUPERVISORS.has(sv.name))
    .map(sv => ({ name: sv.name, target: sv.target, mtd: sv.total, pct: sv.pct, daily: 0 }));

  const derivedManagerMap = new Map<string, { target: number; mtd: number }>();
  for (const bs of btsDeduped) {
    if (!bs.manager) continue;
    const cur = derivedManagerMap.get(bs.manager) ?? { target: 0, mtd: 0 };
    const bsMtd = bsDeduped.find(s => s.name === bs.name);
    derivedManagerMap.set(bs.manager, { target: cur.target + bs.total, mtd: cur.mtd + (bsMtd?.total ?? 0) });
  }
  const managerData: SalesData["managerData"] = [...derivedManagerMap.entries()].map(([name, v]) => ({ name, target: v.target, mtd: v.mtd, pct: pct(v.mtd, v.target) }));

  // ── Overall KPIs ─────────────────────────────────────────────────────────────
  const grandRow = juneSummaryRows.find(r => str(r[0]).toUpperCase().startsWith("ESF RETAIL"));
  const totalTarget = grandRow ? num(grandRow[3]) : managerData.reduce((s, d) => s + d.target, 0);
  const totalMTD = grandRow ? num(grandRow[5]) : managerData.reduce((s, d) => s + d.mtd, 0);
  const overallKPIs = { totalTarget, totalMTD, achievementPct: +pct(totalMTD, totalTarget).toFixed(2) };

  // ── Sales Data Dump (raw transaction rows, header-driven) ────────────────────
  const dumpData: SalesData["dumpData"] = [];
  const dumpSheetName = wb.SheetNames.find(n => /sales.*data.*dump/i.test(n));

  if (dumpSheetName) {
    const dumpRows = sheetToRows(wb.Sheets[dumpSheetName]!);

    // ── Detect header row by looking for "Sales Person" among the first 10 rows
    let headerIdx = -1;
    let colDate = 0, colSupervisor = 2, colAe = 3, colSupplier = 4, colBrand = 5;
    let colZone = 6, colCustName = 8, colCustGroup = 9, colQty = 11, colSalesValue = 12;

    for (let i = 0; i < Math.min(10, dumpRows.length); i++) {
      const row = dumpRows[i]!;
      if (row.some(c => /^sales\s*person$/i.test(str(c)))) {
        headerIdx = i;
        row.forEach((cell, idx) => {
          const h = str(cell).toLowerCase().trim().replace(/\s+/g, " ");
          if (h === "daily")                 colDate = idx;
          else if (h === "supervisor")        colSupervisor = idx;
          else if (h === "sales person")      colAe = idx;
          else if (h === "supplier")          colSupplier = idx;
          else if (/^brand/.test(h) && idx < 8) colBrand = idx;
          else if (h === "customer zone")     colZone = idx;
          else if (h === "customer name")     colCustName = idx;
          else if (h === "customer group")    colCustGroup = idx;
          else if (h === "net sales quantity") colQty = idx;
          else if (h === "sales value")       colSalesValue = idx;
        });
        break;
      }
    }

    if (headerIdx !== -1) {
      let consecutiveEmpty = 0;
      for (let i = headerIdx + 1; i < dumpRows.length; i++) {
        const row = dumpRows[i]!;
        const dateVal = str(row[colDate]);
        const aeFull  = str(row[colAe]);

        // Early exit: 30 consecutive rows without date+AE means data has ended
        if (!dateVal && !aeFull) {
          consecutiveEmpty++;
          if (consecutiveEmpty >= 30) break;
          continue;
        }
        consecutiveEmpty = 0;
        if (!aeFull) continue;

        const aeClean = aeFull.replace(/^\d+\s+/, "").trim();
        if (!aeClean) continue;

        dumpData.push({
          date:          dateVal,
          supervisor:    str(row[colSupervisor]),
          aeName:        aeClean,
          zone:          str(row[colZone]),
          customerName:  str(row[colCustName]),
          customerGroup: str(row[colCustGroup]),
          supplier:      str(row[colSupplier]),
          brand:         str(row[colBrand]),
          qty:           num(row[colQty]),
          salesValue:    num(row[colSalesValue]),
        });
      }
    }
  }

  // ── Brand data ───────────────────────────────────────────────────────────────
  const brandData: SalesData["brandData"] = [];
  for (let i = 5; i < brandwiseRows.length; i++) {
    const row = brandwiseRows[i]!;
    if (row.every(c => !str(c))) continue;
    const supplier = str(row[0]);
    const brand = str(row[1]);
    if (!supplier || !brand || supplier.toUpperCase() === "MISSING BRAND") continue;
    const target = num(row[2]);
    const mtd = num(row[5]);
    brandData.push({ supplier, brand, target, mtd, pct: target > 0 ? pct(mtd, target) : null });
  }

  return {
    reportDate,
    timeGonePct,
    daysGone,
    daysTotal,
    overallKPIs,
    supervisorData,
    salesExecData,
    managerData,
    supervisorBrandTargetSplit: btsDeduped,
    supervisorBrandSplit: bsDeduped,
    keyAccountsData,
    kamData,
    brandData,
    dumpData,
  };
}

// ─── PERSISTENCE ──────────────────────────────────────────────────────────────
//
// Strategy: dumpData (raw transactions) can be 5–10 MB serialised, which blows
// the ~5 MB localStorage quota.  We therefore:
//   • Save SalesData WITHOUT dumpData to STORAGE_DATA_KEY  (small, always fits)
//   • Save the raw Excel file bytes as base64 to STORAGE_FILE_KEY
// On load we read the stripped SalesData, then re-parse just the dump sheet from
// the stored bytes and merge dumpData back in.

const STORAGE_DATA_KEY = "svt_dashboard_data";
const STORAGE_NAME_KEY = "svt_dashboard_filename";
const STORAGE_FILE_KEY = "svt_dashboard_filebytes";

function parseDumpSheet(wb: XLSX.WorkBook): SalesData["dumpData"] {
  const dumpData: SalesData["dumpData"] = [];
  const dumpSheetName = wb.SheetNames.find(n => /sales.*data.*dump/i.test(n));
  if (!dumpSheetName) return dumpData;

  const dumpRows = sheetToRows(wb.Sheets[dumpSheetName]!);

  let headerIdx = -1;
  let colDate = 0, colSupervisor = 2, colAe = 3, colSupplier = 4, colBrand = 5;
  let colZone = 6, colCustName = 8, colCustGroup = 9, colQty = 11, colSalesValue = 12;

  for (let i = 0; i < Math.min(10, dumpRows.length); i++) {
    const row = dumpRows[i]!;
    if (row.some(c => /^sales\s*person$/i.test(str(c)))) {
      headerIdx = i;
      row.forEach((cell, idx) => {
        const h = str(cell).toLowerCase().trim().replace(/\s+/g, " ");
        if (h === "daily")                  colDate = idx;
        else if (h === "supervisor")         colSupervisor = idx;
        else if (h === "sales person")       colAe = idx;
        else if (h === "supplier")           colSupplier = idx;
        else if (/^brand/.test(h) && idx < 8) colBrand = idx;
        else if (h === "customer zone")      colZone = idx;
        else if (h === "customer name")      colCustName = idx;
        else if (h === "customer group")     colCustGroup = idx;
        else if (h === "net sales quantity") colQty = idx;
        else if (h === "sales value")        colSalesValue = idx;
      });
      break;
    }
  }

  if (headerIdx === -1) return dumpData;

  let consecutiveEmpty = 0;
  for (let i = headerIdx + 1; i < dumpRows.length; i++) {
    const row = dumpRows[i]!;
    const dateVal = str(row[colDate]);
    const aeFull  = str(row[colAe]);
    if (!dateVal && !aeFull) {
      consecutiveEmpty++;
      if (consecutiveEmpty >= 30) break;
      continue;
    }
    consecutiveEmpty = 0;
    if (!aeFull) continue;
    const aeClean = aeFull.replace(/^\d+\s+/, "").trim();
    if (!aeClean) continue;
    dumpData.push({
      date:          dateVal,
      supervisor:    str(row[colSupervisor]),
      aeName:        aeClean,
      zone:          str(row[colZone]),
      customerName:  str(row[colCustName]),
      customerGroup: str(row[colCustGroup]),
      supplier:      str(row[colSupplier]),
      brand:         str(row[colBrand]),
      qty:           num(row[colQty]),
      salesValue:    num(row[colSalesValue]),
    });
  }
  return dumpData;
}

function loadFromStorage(): { data: SalesData | null; fileName: string | null; fileBytes: Uint8Array | null } {
  try {
    const raw   = localStorage.getItem(STORAGE_DATA_KEY);
    const name  = localStorage.getItem(STORAGE_NAME_KEY);
    const b64   = localStorage.getItem(STORAGE_FILE_KEY);
    let fileBytes: Uint8Array | null = null;
    if (b64) {
      const binary = atob(b64);
      fileBytes = new Uint8Array(binary.length);
      for (let i = 0; i < binary.length; i++) fileBytes[i] = binary.charCodeAt(i);
    }
    return { data: raw ? (JSON.parse(raw) as SalesData) : null, fileName: name, fileBytes };
  } catch {
    return { data: null, fileName: null, fileBytes: null };
  }
}

function saveToStorage(data: SalesData, fileName: string, rawBytes: ArrayBuffer) {
  try {
    // Strip dumpData before serialising — it's too large for localStorage quota.
    const { dumpData: _omit, ...rest } = data;
    localStorage.setItem(STORAGE_DATA_KEY, JSON.stringify(rest));
    localStorage.setItem(STORAGE_NAME_KEY, fileName);
  } catch {
    // Non-dump data too large (unlikely) — skip gracefully
  }
  try {
    // Store raw file bytes as base64 so we can re-parse the dump on load.
    const bytes = new Uint8Array(rawBytes);
    let binary = "";
    for (let i = 0; i < bytes.length; i++) binary += String.fromCharCode(bytes[i]!);
    localStorage.setItem(STORAGE_FILE_KEY, btoa(binary));
  } catch {
    // File too large for quota — dump sheet won't survive a hard refresh,
    // but the rest of the dashboard will still work.
    localStorage.removeItem(STORAGE_FILE_KEY);
  }
}

// ─── HOOK ─────────────────────────────────────────────────────────────────────

// Parse the report date string (e.g. "June 18, 2026") into a Date.
// Falls back to the 1st of the month from the tab name if parsing fails.
function parseDataDate(reportDate: string, summaryTab: string): Date | null {
  // Try direct parse first ("June 18, 2026", "18 June 2026", etc.)
  const direct = new Date(reportDate);
  if (!isNaN(direct.getTime())) return direct;

  // Fallback: parse month+year from tab name like "JUNE 2026 Summary"
  const MONTHS: Record<string, number> = {
    jan:0, feb:1, mar:2, apr:3, may:4, jun:5,
    jul:6, aug:7, sep:8, oct:9, nov:10, dec:11,
  };
  const m = summaryTab.trim().match(/^([a-z]{3})[a-z]*\s+(\d{4})/i);
  if (!m) return null;
  const monthIdx = MONTHS[m[1]!.toLowerCase()];
  const year = parseInt(m[2]!, 10);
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
  const [data, setData] = useState<SalesData | null>(() => {
    const { data: stored, fileBytes } = loadFromStorage();
    if (!stored) return null;
    if (fileBytes) {
      try {
        const wb = XLSX.read(fileBytes, { type: "array", cellDates: false, raw: false });
        stored.dumpData = parseDumpSheet(wb);
      } catch {
        stored.dumpData = [];
      }
    }
    return stored;
  });
  const [loading, setLoading] = useState(false);
  const [error, setError] = useState<string | null>(null);
  const [fileName, setFileName] = useState<string | null>(() => loadFromStorage().fileName);

  const loadFile = useCallback(async (file: File) => {
    setLoading(true);
    setError(null);
    setFileName(file.name);

    try {
      const buffer = await file.arrayBuffer();
      const wb = XLSX.read(buffer, { type: "array", cellDates: false, raw: false });

      const validation = validateWorkbook(wb);
      if (!validation.valid) {
        setError(validation.error ?? "Invalid file.");
        setData(null);
        setLoading(false);
        return;
      }

      const parsed = parseWorkbook(wb, validation.summaryTab);
      setData(parsed);
      setError(null);
      saveToStorage(parsed, file.name, buffer);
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
// Dashboard uses this on every render so stale-data check works on refresh.
export function getDataDate(data: SalesData, summaryTabHint?: string): Date | null {
  return parseDataDate(data.reportDate, summaryTabHint ?? data.reportDate);
}
