import * as XLSX from "xlsx";
import type { SalesData } from "../hooks/useSalesData";

// ─── HELPERS ─────────────────────────────────────────────────────────────────

function num(v: string | number | undefined | null): number {
  if (v === undefined || v === null) return 0;
  if (typeof v === "number") return isNaN(v) ? 0 : v;
  const s = v.trim().replace(/,/g, "").replace(/\s/g, "");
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
  return XLSX.utils.sheet_to_json<(string | number | null)[]>(ws, {
    header: 1,
    defval: "",
    raw: true,
  }) as SheetRow[];
}

function str(v: string | number | null | undefined): string {
  return v == null ? "" : String(v).trim();
}

// Dense worksheet type — with dense:true XLSX stores cells in ws['!data']
// as a 2-D array instead of a keyed hash, eliminating encode_cell overhead.
type DenseWS = XLSX.WorkSheet & { "!data"?: (XLSX.CellObject | undefined)[][] };

/** Read a cell value from a dense worksheet without encode_cell(). */
function dcell(ws: DenseWS, r: number, c: number): string {
  const obj = ws["!data"]?.[r]?.[c];
  return obj == null || obj.v == null ? "" : String(obj.v).trim();
}

// ─── VALIDATION ───────────────────────────────────────────────────────────────

function findSummaryTab(names: string[]): string | null {
  const pat = /^(jan|feb|mar|apr|may|jun|jul|aug|sep|oct|nov|dec)[a-z]*\s+\d{4}\s+summary$/i;
  return names.find(n => pat.test(n.trim())) ?? null;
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

  const juneSummaryRows      = sheetToRows(wb.Sheets[summaryTab]!);
  const supervisorSummaryRows = sheetToRows(wb.Sheets[svSummaryName]!);
  const brandwiseRows         = sheetToRows(wb.Sheets[brandwiseName]!);

  // ── Header ───────────────────────────────────────────────────────────────────
  const headerRow = juneSummaryRows[0] ?? [];
  const headerStr = str(headerRow[0]);
  const reportDateMatch = headerStr.match(/ACHIEVEMENT VS\.\s*TARGET\s*[-–]\s*(.+)/i);
  const reportDate = reportDateMatch ? reportDateMatch[1].trim() : summaryTab;
  const timeGonePctRaw = str(headerRow[6]).replace("%", "").trim();
  const timeGonePct = parseFloat(timeGonePctRaw) || 0;
  const daysTotal = 30;
  const daysGone  = Math.round((timeGonePct / 100) * daysTotal);

  // ── Sales exec / supervisor parsing ──────────────────────────────────────────
  const SECTION_LABELS = new Set([
    "PRESELL & VANSALES SUPERVISORS", "PRESELL TEAM", "WHOLESALES",
    "OUT OF HOME", "VANSALES REPRESENTATIVES", "PRESELL & VANSALES",
  ]);
  const KNOWN_MANAGERS = ["RICHARD", "JIHAD", "DARIO", "SARAH M.", "SARA MOEEL"];

  function isManagerTotalRow(row: SheetRow) {
    const a = str(row[0]).toUpperCase();
    return KNOWN_MANAGERS.some(m => a === `${m} TOTAL`);
  }
  function isTotalRow(row: SheetRow)          { return str(row[0]).toUpperCase().endsWith(" TOTAL"); }
  function isSupervisorSelfRow(row: SheetRow) {
    const a = str(row[0]).toUpperCase(), b = str(row[1]).toUpperCase();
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
    const colA = str(row[0]), colB = str(row[1]), colC = str(row[2]);
    const target = num(row[3]), mtd = num(row[5]), dailyVal = num(row[4]);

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
      const svName    = colA.charAt(0).toUpperCase() + colA.slice(1).toLowerCase();
      salesExecData.push({ supervisor: svName, name: nameClean, zone: colC, target, mtd, pct: pct(mtd, target), dailyAvg: dailyVal });
    }
  }

  // ── Supervisor Summary ────────────────────────────────────────────────────────
  const supervisorBrandTargetSplit: SalesData["supervisorBrandTargetSplit"] = [];
  const supervisorBrandSplit: SalesData["supervisorBrandSplit"]             = [];
  let currentManager = "";

  for (let i = 2; i < supervisorSummaryRows.length; i++) {
    const row = supervisorSummaryRows[i]!;
    if (row.every(c => !str(c))) continue;
    const mgr = str(row[0]), sv = str(row[1]);
    if (sv.toLowerCase() === "total") break;
    if (mgr) currentManager = mgr;
    if (!sv || !currentManager) continue;

    const indomieTarget = num(row[6]), otherTarget = num(row[7]);
    const total         = num(row[8]) || (indomieTarget + otherTarget);
    const indomie_mtd   = num(row[9]), other_mtd   = num(row[10]);
    const mtdTotal      = num(row[11]) || (indomie_mtd + other_mtd);
    const svTarget      = num(row[4]) || total;

    const svNorm  = sv === "E-COMMERCE" ? "E-Com"
      : sv === "Pharma / Out of Home" ? "OOH/Dario"
      : sv.charAt(0).toUpperCase() + sv.slice(1).toLowerCase();
    const mgrNorm = currentManager === "Sarah M." ? "Sarah M." : currentManager;

    supervisorBrandTargetSplit.push({ name: svNorm, manager: mgrNorm, indomie: indomieTarget, other: otherTarget, total });
    supervisorBrandSplit.push({ name: svNorm, indomie: indomie_mtd, other: other_mtd, total: mtdTotal, target: svTarget, pct: pct(mtdTotal, svTarget) });
  }

  const btsMap = new Map<string, (typeof supervisorBrandTargetSplit)[0]>();
  for (const e of supervisorBrandTargetSplit) btsMap.set(e.name, e);
  const btsDeduped = [...btsMap.values()];

  const bsMap = new Map<string, (typeof supervisorBrandSplit)[0]>();
  for (const e of supervisorBrandSplit) bsMap.set(e.name, e);
  const bsDeduped = [...bsMap.values()];

  // ── KAM parsing ──────────────────────────────────────────────────────────────
  const keyAccountsData: SalesData["keyAccountsData"] = [];
  let inKamSection = false, currentKam = "";

  for (let i = 0; i < supervisorSummaryRows.length; i++) {
    const row  = supervisorSummaryRows[i]!;
    if (row.every(c => !str(c))) continue;
    const colA = str(row[0]), colB = str(row[1]);

    if (colA === "KEY ACCOUNTS" && colB === "CUSTOMER GROUPS") { inKamSection = true; continue; }
    if (!inKamSection) continue;
    if (!colA && !colB) continue;
    if (colB.toUpperCase() === "TOTAL" || colA.toUpperCase().includes("TOTAL")) continue;

    const colD = str(row[3]).toUpperCase(), colG = str(row[6]).toUpperCase();
    if (colD === "CHANNEL" || colG === "ZONE MANAGER") continue;
    if (["VANS", "PRESELL", "B-CLASS AIN"].includes(colA.toUpperCase())) continue;

    const indomie_target = num(row[6]), other_target  = num(row[7]);
    const target         = num(row[8]) || (indomie_target + other_target);
    const indomie_mtd    = num(row[9]), other_mtd     = num(row[10]);
    const mtd            = num(row[11]) || (indomie_mtd + other_mtd);

    if (target === 0 && mtd === 0 && !colB) continue;

    const DEEPSHIKA_KAES = ["RACHA /ZIDAN", "RACHA/ZIDAN", "MANJU", "AFROZE"];
    const RINU_KAES      = ["RINU", "RANI"];
    const kaeUpper       = colA.toUpperCase();
    if (DEEPSHIKA_KAES.some(k => kaeUpper.includes(k.split("/")[0]!))) currentKam = "Deepshikha";
    else if (RINU_KAES.some(k => kaeUpper === k)) currentKam = "Rinu";
    else if (/^sara[h]?\s+(m\.|moeel)$/i.test(colA)) continue;

    if (!currentKam || !colA) continue;
    if (target === 0 && mtd === 0) continue;

    keyAccountsData.push({ kam: currentKam, manager: colA, group: colB, target, mtd, pct: pct(mtd, target), indomie_target, other_target, indomie_mtd, other_mtd });
  }

  const kamMap = new Map<string, { target: number; mtd: number; indomie_target: number; other_target: number; indomie_mtd: number; other_mtd: number }>();
  for (const ka of keyAccountsData) {
    const cur = kamMap.get(ka.kam) ?? { target: 0, mtd: 0, indomie_target: 0, other_target: 0, indomie_mtd: 0, other_mtd: 0 };
    kamMap.set(ka.kam, { target: cur.target + ka.target, mtd: cur.mtd + ka.mtd, indomie_target: cur.indomie_target + ka.indomie_target, other_target: cur.other_target + ka.other_target, indomie_mtd: cur.indomie_mtd + ka.indomie_mtd, other_mtd: cur.other_mtd + ka.other_mtd });
  }
  const kamData = [...kamMap.entries()].map(([name, v]) => ({ name, ...v, pct: pct(v.mtd, v.target) }));

  // ── Supervisor & manager arrays ───────────────────────────────────────────────
  const PSEUDO_SUPERVISORS = new Set(["OOH/Dario"]);
  const supervisorData: SalesData["supervisorData"] = bsDeduped
    .filter(sv => !PSEUDO_SUPERVISORS.has(sv.name))
    .map(sv => ({ name: sv.name, target: sv.target, mtd: sv.total, pct: sv.pct, daily: 0 }));

  const derivedManagerMap = new Map<string, { target: number; mtd: number }>();
  for (const bs of btsDeduped) {
    if (!bs.manager) continue;
    const cur   = derivedManagerMap.get(bs.manager) ?? { target: 0, mtd: 0 };
    const bsMtd = bsDeduped.find(s => s.name === bs.name);
    derivedManagerMap.set(bs.manager, { target: cur.target + bs.total, mtd: cur.mtd + (bsMtd?.total ?? 0) });
  }
  const managerData: SalesData["managerData"] = [...derivedManagerMap.entries()].map(([name, v]) => ({ name, target: v.target, mtd: v.mtd, pct: pct(v.mtd, v.target) }));

  // ── Overall KPIs ──────────────────────────────────────────────────────────────
  const grandRow   = juneSummaryRows.find(r => str(r[0]).toUpperCase().startsWith("ESF RETAIL"));
  const totalTarget = grandRow ? num(grandRow[3]) : managerData.reduce((s, d) => s + d.target, 0);
  const totalMTD    = grandRow ? num(grandRow[5]) : managerData.reduce((s, d) => s + d.mtd, 0);
  const overallKPIs = { totalTarget, totalMTD, achievementPct: +pct(totalMTD, totalTarget).toFixed(2) };

  // ── Sales Data Dump — use dense array access (no encode_cell) ─────────────────
  const dumpData: SalesData["dumpData"] = [];
  const dumpSheetName = wb.SheetNames.find(n => /sales.*data.*dump/i.test(n));

  if (dumpSheetName) {
    const ws = wb.Sheets[dumpSheetName] as DenseWS;
    const ref = ws["!ref"];
    if (ref) {
      const range = XLSX.utils.decode_range(ref);

      // Header detection — first-match-wins so leftmost columns win over
      // the embedded summary table to the right (~col 15+) that repeats headers.
      let headerIdx = -1;
      const found: Record<string, number> = {};
      const assign = (key: string, c: number) => { if (found[key] === undefined) found[key] = c; };

      for (let i = range.s.r; i <= Math.min(10, range.e.r); i++) {
        let isHeader = false;
        for (let c = range.s.c; c <= range.e.c; c++) {
          if (/^sales\s*person$/i.test(dcell(ws, i, c))) { isHeader = true; break; }
        }
        if (!isHeader) continue;
        headerIdx = i;
        for (let c = range.s.c; c <= range.e.c; c++) {
          const h = dcell(ws, i, c).toLowerCase().replace(/\s+/g, " ");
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
          const dateVal = dcell(ws, r, colDate);
          const aeFull  = dcell(ws, r, colAe);

          if (!dateVal && !aeFull) {
            if (++consecutiveEmpty >= 30) break;
            continue;
          }
          consecutiveEmpty = 0;
          if (!aeFull) continue;
          const aeClean = aeFull.replace(/^\d+\s+/, "").trim();
          if (!aeClean) continue;

          dumpData.push({
            date:          dateVal,
            supervisor:    dcell(ws, r, colSupervisor),
            aeName:        aeClean,
            zone:          dcell(ws, r, colZone),
            customerName:  dcell(ws, r, colCustName),
            customerGroup: dcell(ws, r, colCustGroup),
            supplier:      dcell(ws, r, colSupplier),
            brand:         dcell(ws, r, colBrand),
            qty:           num(dcell(ws, r, colQty)),
            salesValue:    num(dcell(ws, r, colSalesValue)),
          });
        }
      }
    }
  }

  // ── Brand data ────────────────────────────────────────────────────────────────
  const brandData: SalesData["brandData"] = [];
  for (let i = 5; i < brandwiseRows.length; i++) {
    const row      = brandwiseRows[i]!;
    if (row.every(c => !str(c))) continue;
    const supplier = str(row[0]), brand = str(row[1]);
    if (!supplier || !brand || supplier.toUpperCase() === "MISSING BRAND") continue;
    const target = num(row[2]), mtd = num(row[5]);
    brandData.push({ supplier, brand, target, mtd, pct: target > 0 ? pct(mtd, target) : null });
  }

  return {
    reportDate, timeGonePct, daysGone, daysTotal, overallKPIs,
    supervisorData, salesExecData, managerData,
    supervisorBrandTargetSplit: btsDeduped, supervisorBrandSplit: bsDeduped,
    keyAccountsData, kamData, brandData, dumpData,
  };
}

// ─── WORKER ENTRY POINT ───────────────────────────────────────────────────────

export type WorkerRequest  = { buffer: ArrayBuffer };
export type WorkerResponse = { ok: true; data: SalesData } | { ok: false; error: string };

self.onmessage = (e: MessageEvent<WorkerRequest>) => {
  try {
    const wb = XLSX.read(new Uint8Array(e.data.buffer), {
      type:        "array",
      cellDates:   false,
      raw:         true,   // skip per-cell formatting → much faster
      dense:       true,   // store cells as 2-D array → no encode_cell overhead
      cellFormula: false,  // skip formula parsing
      sheetRows:   200000, // cap rows to skip ~848k empty rows in dump sheet
    });

    const validation = validateWorkbook(wb);
    if (!validation.valid) {
      (self as unknown as Worker).postMessage({ ok: false, error: validation.error ?? "Invalid file." } satisfies WorkerResponse);
      return;
    }

    const data = parseWorkbook(wb, validation.summaryTab);
    (self as unknown as Worker).postMessage({ ok: true, data } satisfies WorkerResponse);
  } catch (err) {
    (self as unknown as Worker).postMessage({
      ok: false,
      error: "Dashboard cannot read this file — expected a Sales vs. Target data file.",
    } satisfies WorkerResponse);
  }
};
