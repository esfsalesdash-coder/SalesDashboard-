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
    // The dump sheet's range can be the full Excel grid (A1:AD1048576) with ~75k
    // populated rows.  Materialising it via sheet_to_json would build a 1M-row
    // array (~30s + huge memory → browser freeze).  Instead we read populated
    // cells directly through the worksheet object, which only holds real cells.
    const ws = wb.Sheets[dumpSheetName]!;
    const ref = ws["!ref"];
    if (ref) {
      const range = XLSX.utils.decode_range(ref);
      const cell = (r: number, c: number): string => {
        const cellObj = ws[XLSX.utils.encode_cell({ r, c })] as XLSX.CellObject | undefined;
        return cellObj == null || cellObj.v == null ? "" : String(cellObj.v).trim();
      };

      // ── Detect header row by looking for "Sales Person" in the first 10 rows
      // The dump has an embedded summary table to the right (~col 15+) that
      // repeats some headers (e.g. a second "SUPERVISOR" at col 19). We use
      // FIRST-match-wins so the main transaction columns (leftmost) take
      // priority over the summary section's duplicate headers.
      let headerIdx = -1;
      const found: Record<string, number> = {};
      const assign = (key: string, c: number) => { if (found[key] === undefined) found[key] = c; };

      const headerScanLast = Math.min(10, range.e.r);
      for (let i = range.s.r; i <= headerScanLast; i++) {
        let isHeader = false;
        for (let c = range.s.c; c <= range.e.c; c++) {
          if (/^sales\s*person$/i.test(cell(i, c))) { isHeader = true; break; }
        }
        if (!isHeader) continue;
        headerIdx = i;
        for (let c = range.s.c; c <= range.e.c; c++) {
          const h = cell(i, c).toLowerCase().replace(/\s+/g, " ");
          if (h === "daily")                  assign("date", c);
          else if (h === "supervisor")         assign("sv", c);
          else if (h === "sales person")       assign("ae", c);
          else if (h === "supplier")           assign("supplier", c);
          else if (/^brand/.test(h) && c < 8)  assign("brand", c);
          else if (h === "customer zone")      assign("zone", c);
          else if (h === "customer name")      assign("custName", c);
          else if (h === "customer group")     assign("custGroup", c);
          else if (h === "net sales quantity") assign("qty", c);
          else if (h === "sales value")        assign("salesValue", c);
        }
        break;
      }

      const colDate = found.date ?? 0, colSupervisor = found.sv ?? 2, colAe = found.ae ?? 3;
      const colSupplier = found.supplier ?? 4, colBrand = found.brand ?? 5, colZone = found.zone ?? 6;
      const colCustName = found.custName ?? 8, colCustGroup = found.custGroup ?? 9;
      const colQty = found.qty ?? 11, colSalesValue = found.salesValue ?? 12;

      if (headerIdx !== -1) {
        let consecutiveEmpty = 0;
        for (let r = headerIdx + 1; r <= range.e.r; r++) {
          const dateVal = cell(r, colDate);
          const aeFull  = cell(r, colAe);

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
            supervisor:    cell(r, colSupervisor),
            aeName:        aeClean,
            zone:          cell(r, colZone),
            customerName:  cell(r, colCustName),
            customerGroup: cell(r, colCustGroup),
            supplier:      cell(r, colSupplier),
            brand:         cell(r, colBrand),
            qty:           num(cell(r, colQty)),
            salesValue:    num(cell(r, colSalesValue)),
          });
        }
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
// dumpData holds ~75k raw transaction rows (~5–10 MB serialised) which blows the
// ~5 MB localStorage quota.  The file itself is 21 MB — base64 would be 28 MB,
// also impossible to store.
//
// Strategy: before saving, pre-aggregate dumpData into one synthetic DumpRow per
// (AE × customer) pair (summing salesValue + qty).  The real file has ~3,600 such
// pairs ≈ 0.33 MB serialised — well within quota.  This preserves the per-customer
// breakdown needed by the AEs Performance tab while keeping AE-level totals exact.
// Dashboard.tsx aggregates dumpData the same way regardless of whether it holds
// the raw transaction rows or these pre-summed pairs, so the tab works correctly
// on both fresh uploads and hard refreshes.

const STORAGE_DATA_KEY = "svt_dashboard_data";
const STORAGE_NAME_KEY = "svt_dashboard_filename";
const STORAGE_DUMP_KEY = "svt_dashboard_dump_agg";

/** Compact shape stored in localStorage for the dump (one entry per AE×customer). */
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
      // Reconstruct dumpData as one synthetic row per AE×customer (pre-summed).
      // Default the customer fields so stale entries from the older per-AE storage
      // format (no c/g/q) don't produce undefined values that break consumers.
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
    // Aggregate dumpData into one entry per (AE × customer) before storing.
    const aggMap = new Map<string, DumpAgg>();
    for (const row of data.dumpData ?? []) {
      const key = `${row.aeName.toLowerCase()}||${row.customerName.toLowerCase()}`;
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
  const [data, setData] = useState<SalesData | null>(() => loadFromStorage().data);
  const [loading, setLoading] = useState(false);
  const [error, setError] = useState<string | null>(null);
  const [fileName, setFileName] = useState<string | null>(() => loadFromStorage().fileName);

  const loadFile = useCallback(async (file: File) => {
    setLoading(true);
    setError(null);
    setFileName(file.name);

    try {
      const buffer = await file.arrayBuffer();
      // sheetRows caps how many rows XLSX materialises per sheet. The dump sheet's
      // range spans the full Excel grid (~1M rows) but only ~75k are populated;
      // capping at 200k skips ~848k empty/formatted rows (read ~22s → ~15s) while
      // leaving generous headroom above current data. Summary sheets are tiny.
      const wb = XLSX.read(buffer, { type: "array", cellDates: false, raw: false, sheetRows: 200000 });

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
      saveToStorage(parsed, file.name);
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
