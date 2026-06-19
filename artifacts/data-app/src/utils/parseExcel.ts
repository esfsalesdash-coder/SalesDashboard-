import * as XLSX from "xlsx";

export interface ParsedData {
  reportDate: string;
  timeGonePct: number;
  daysGone: number;
  daysTotal: number;
  overallKPIs: { totalTarget: number; totalMTD: number; achievementPct: number };
  supervisorData: SupervisorRow[];
  supervisorBrandSplit: BrandSplitRow[];
  keyAccountsData: KeyAccountRow[];
  brandData: BrandRow[];
  salesExecData: SalesExecRow[];
}

export interface SupervisorRow  { name: string; target: number; mtd: number; pct: number }
export interface BrandSplitRow  { name: string; indomie: number; other: number; total: number; target: number; pct: number }
export interface KeyAccountRow  { manager: string; group: string; target: number; mtd: number; pct: number }
export interface BrandRow       { supplier: string; brand: string; target: number; mtd: number; pct: number | null }
export interface SalesExecRow   { supervisor: string; name: string; target: number; mtd: number; pct: number }

// ── helpers ──────────────────────────────────────────────────────────────────
function num(v: unknown): number {
  if (v === null || v === undefined || v === "" || v instanceof Date) return 0;
  const n = parseFloat(String(v).replace(/,/g, ""));
  return isNaN(n) ? 0 : n;
}
function str(v: unknown): string {
  if (v === null || v === undefined) return "";
  return String(v).trim();
}
function up(v: unknown): string { return str(v).toUpperCase(); }
function has(v: unknown, sub: string): boolean { return up(v).includes(sub.toUpperCase()); }

function toRows(sheet: XLSX.WorkSheet): unknown[][] {
  return XLSX.utils.sheet_to_json<unknown[]>(sheet, { header: 1, defval: null });
}

/** Find the first sheet whose name contains any of the given patterns (case-insensitive). */
function findSheet(wb: XLSX.WorkBook, ...patterns: string[]): XLSX.WorkSheet | null {
  for (const pat of patterns) {
    const name = wb.SheetNames.find(n => up(n).includes(pat.toUpperCase()));
    if (name) return wb.Sheets[name];
  }
  return null;
}

/** Find the first row index (within first 40 rows) containing ALL keywords. */
function findHeaderRow(rows: unknown[][], ...keywords: string[]): number {
  for (let r = 0; r < Math.min(rows.length, 40); r++) {
    const text = (rows[r] as unknown[] || []).map(c => up(c)).join("  ");
    if (keywords.every(k => text.includes(k.toUpperCase()))) return r;
  }
  return -1;
}

/**
 * Smart column picker for MTD / TARGET columns.
 *
 * Rules (in order):
 *  1. Exact match (trimmed, case-insensitive) against the preferred list.
 *  2. Collect ALL columns whose header *contains* the fallbackKeyword.
 *     - If exactly one  → use it.
 *     - If more than one → use the LAST one (totals are always rightmost in this format).
 *  3. If nothing found, return the hardcoded default.
 */
function pickCol(
  hdr: unknown[],
  exactNames: string[],   // e.g. ["TOTAL MTD", "SV MTD", "TOT MTD"]
  fallbackKeyword: string, // e.g. "MTD"
  hardDefault: number
): number {
  // Pass 1: exact match
  for (const name of exactNames) {
    const idx = hdr.findIndex(c => typeof c === "string" && c.trim().toUpperCase() === name.toUpperCase());
    if (idx >= 0) return idx;
  }
  // Pass 2: collect all columns that contain fallbackKeyword, take the last
  const matches: number[] = [];
  hdr.forEach((c, i) => { if (has(c, fallbackKeyword)) matches.push(i); });
  if (matches.length > 0) return matches[matches.length - 1];
  return hardDefault;
}

/** Pick the name/label column (first exact match wins). */
function pickNameCol(hdr: unknown[], ...candidates: string[]): number {
  for (const name of candidates) {
    const idx = hdr.findIndex(c => typeof c === "string" && c.trim().toUpperCase() === name.toUpperCase());
    if (idx >= 0) return idx;
  }
  // substring fallback
  for (const name of candidates) {
    const idx = hdr.findIndex(c => has(c, name));
    if (idx >= 0) return idx;
  }
  return 0;
}

// ── Sheet validation ──────────────────────────────────────────────────────────
const REQUIRED_SHEETS = [
  { label: "Supervisor Summary",    patterns: ["SUPERVISOR"] },
  { label: "Brandwise Performance", patterns: ["BRANDWISE", "BRAND"] },
];

export function validateWorkbook(wb: XLSX.WorkBook): void {
  const missing: string[] = [];
  for (const req of REQUIRED_SHEETS) {
    const found = req.patterns.some(p => wb.SheetNames.some(n => up(n).includes(p)));
    if (!found) missing.push(req.label);
  }
  if (missing.length > 0) {
    throw new Error(
      `This file is not supported.\n` +
      `Missing required sheet(s): ${missing.join(", ")}.\n` +
      `Sheets found in this file: ${wb.SheetNames.join(", ") || "(none)"}.\n` +
      `Please upload a Sales vs. Target report with "Supervisor Summary" and "Brandwise Performance" sheets.`
    );
  }
}

// ══════════════════════════════════════════════════════════════════════════════
export async function parseExcelFile(file: File): Promise<ParsedData> {
  const ab = await file.arrayBuffer();
  const wb = XLSX.read(ab, { type: "array", cellDates: true });

  validateWorkbook(wb);

  let reportDate  = new Date().toLocaleDateString("en-US", { month: "long", day: "numeric", year: "numeric" });
  let timeGonePct = 56.7;
  let daysGone    = 17;
  const daysTotal = 30;

  // ── 1. Report date (first Date cell in first 6 rows of any sheet) ─────────
  outer1:
  for (const sname of wb.SheetNames) {
    const rows = toRows(wb.Sheets[sname]);
    for (let r = 0; r < Math.min(rows.length, 6); r++) {
      for (const cell of (rows[r] as unknown[])) {
        if (cell instanceof Date && !isNaN(cell.getTime())) {
          reportDate = cell.toLocaleDateString("en-US", { month: "long", day: "numeric", year: "numeric" });
          break outer1;
        }
      }
    }
  }

  // ── 2. Time-gone % (look for "TIME GONE" label, read next numeric cell) ───
  outerTG:
  for (const sname of wb.SheetNames) {
    const rows = toRows(wb.Sheets[sname]);
    for (const rawRow of rows as unknown[][]) {
      if (!rawRow) continue;
      for (let c = 0; c < rawRow.length; c++) {
        if (has(rawRow[c], "TIME GONE") || has(rawRow[c], "DAYS GONE")) {
          for (let k = c + 1; k < Math.min(rawRow.length, c + 8); k++) {
            const v = rawRow[k];
            if (typeof v === "number" && v > 0) {
              const pct = v <= 1 ? Math.round(v * 1000) / 10 : Math.round(v * 10) / 10;
              if (pct > 0 && pct <= 100) {
                timeGonePct = pct;
                daysGone    = Math.round((pct / 100) * daysTotal);
                break outerTG;
              }
            }
          }
        }
      }
    }
  }

  // ── 3. Supervisor sheet ───────────────────────────────────────────────────
  const supervisorData: SupervisorRow[] = [];
  const salesExecData:  SalesExecRow[]  = [];
  let overallTarget = 0;
  let overallMTD    = 0;

  const supSheet = findSheet(wb, "SUPERVISOR SUMMARY", "SUPERVISOR");
  if (supSheet) {
    const rows = toRows(supSheet);

    let hdrIdx = findHeaderRow(rows, "SUPERVISOR", "TARGET");
    if (hdrIdx < 0) hdrIdx = findHeaderRow(rows, "SUPERVISOR", "MTD");
    if (hdrIdx < 0) hdrIdx = findHeaderRow(rows, "NAME", "TARGET");

    const hdr     = hdrIdx >= 0 ? (rows[hdrIdx] as unknown[]) : null;
    const colName   = hdr ? pickNameCol(hdr, "SUPERVISOR", "NAME")                               : 0;
    const colTarget = hdr ? pickCol(hdr, ["MONTH TARGET", "TARGET"], "TARGET", 1)                 : 1;
    // MTD: prefer exact "TOTAL MTD" / "SV MTD", else last column containing "MTD"
    const colMTD    = hdr ? pickCol(hdr, ["TOTAL MTD", "TOT MTD", "SV MTD"], "MTD", 2)            : 2;
    // Indomie / Other split columns (may not exist)
    const colIndomie = hdr ? hdr.findIndex(c => has(c, "INDOMIE"))  : -1;
    const colOther   = hdr ? hdr.findIndex(c => has(c, "OTHER") && !has(c, "TOTAL")) : -1;

    const start = hdrIdx >= 0 ? hdrIdx + 1 : 0;

    for (let r = start; r < rows.length; r++) {
      const row = rows[r] as unknown[];
      if (!row || !row[colName]) continue;
      const name = str(row[colName]);
      if (!name || name.length < 2) continue;

      const nl = name.toLowerCase();
      if (nl.includes("total") || nl.includes("grand") || nl === "supervisor" || nl === "name") continue;
      if (nl.includes("month") || nl.includes("target") || nl.includes("mtd")) continue;

      const target  = num(row[colTarget]);
      const mtd     = num(row[colMTD]);
      if (target === 0 && mtd === 0) continue;

      const pct = target > 0 ? Math.round((mtd / target) * 1000) / 10 : 0;
      const sv: SupervisorRow & { _indomie?: number; _other?: number } = {
        name, target: Math.round(target), mtd: Math.round(mtd), pct,
      };
      if (colIndomie >= 0) sv._indomie = Math.round(num(row[colIndomie]));
      if (colOther   >= 0) sv._other   = Math.round(num(row[colOther]));

      supervisorData.push(sv);
      overallTarget += target;
      overallMTD    += mtd;
    }
  }

  // ── 4. Brandwise sheet ────────────────────────────────────────────────────
  const brandData: BrandRow[] = [];
  const brandSheet = findSheet(wb, "BRANDWISE", "BRAND");

  if (brandSheet) {
    const rows = toRows(brandSheet);

    // Override time-gone from this sheet if present (usually most accurate)
    for (let r = 0; r < Math.min(rows.length, 8); r++) {
      const row = rows[r] as unknown[];
      if (!row) continue;
      for (let c = 0; c < row.length; c++) {
        if (has(row[c], "TIME GONE") || has(row[c], "TIME ELAPSED")) {
          for (let k = c + 1; k < Math.min(row.length, c + 8); k++) {
            const v = row[k];
            if (typeof v === "number" && v > 0) {
              const pct = v <= 1 ? Math.round(v * 1000) / 10 : Math.round(v * 10) / 10;
              if (pct > 0 && pct <= 100) { timeGonePct = pct; daysGone = Math.round((pct / 100) * daysTotal); }
            }
          }
        }
      }
    }

    let hdrIdx = findHeaderRow(rows, "SUPPLIER", "BRAND");
    if (hdrIdx < 0) hdrIdx = findHeaderRow(rows, "BRAND", "TARGET");

    const hdr = hdrIdx >= 0 ? (rows[hdrIdx] as unknown[]) : null;

    const colSupplier = hdr ? pickNameCol(hdr, "SUPPLIER")                                   : 0;
    const colBrand    = hdr ? pickNameCol(hdr, "BRAND")                                      : 1;
    // Target: prefer "SV TARGET" / "ESF TARGET", else last column containing "TARGET"
    const colTarget   = hdr ? pickCol(hdr, ["SV TARGET", "ESF TARGET", "TARGET"], "TARGET", 2) : 2;
    // MTD: prefer "SV MTD" / "TOTAL MTD", else last column containing "MTD"
    const colMTD      = hdr ? pickCol(hdr, ["SV MTD", "TOTAL MTD", "TOT MTD"],    "MTD",    5) : 5;

    // Try to grab overall KPIs from any "achievement" / "grand total" row before the data header
    const upperBound = hdrIdx >= 0 ? hdrIdx : Math.min(rows.length, 10);
    for (let r = 0; r < upperBound; r++) {
      const row = rows[r] as unknown[];
      if (!row) continue;
      const txt = (row as unknown[]).map(c => up(c)).join(" ");
      if (txt.includes("ACHIEVEMENT VS") || txt.includes("GRAND TOTAL") || txt.includes("OVERALL")) {
        const tgt = num(row[colTarget]);
        const mtd = num(row[colMTD]);
        if (tgt > 0 && mtd > 0 && overallTarget === 0) { overallTarget = tgt; overallMTD = mtd; }
      }
    }

    const start = hdrIdx >= 0 ? hdrIdx + 1 : 5;
    for (let r = start; r < rows.length; r++) {
      const row      = rows[r] as unknown[];
      if (!row) continue;
      const supplier = str(row[colSupplier]);
      const brand    = str(row[colBrand]);
      if (!supplier || !brand) continue;
      if (up(brand) === "BRAND" || up(supplier) === "SUPPLIER") continue;
      if (up(brand).includes("TOTAL") || up(supplier).includes("TOTAL")) continue;

      const target = Math.max(0, Math.round(num(row[colTarget])));
      const mtd    = Math.round(num(row[colMTD]) * 100) / 100;
      if (target === 0 && mtd === 0) continue;

      const pct = target > 0 ? Math.round((mtd / target) * 1000) / 10 : null;
      brandData.push({ supplier, brand, target, mtd, pct });
    }
  }

  // ── 5. Key accounts ───────────────────────────────────────────────────────
  const keyAccountsData = extractKeyAccounts(wb);

  // ── 6. Supervisor brand split ─────────────────────────────────────────────
  const supervisorBrandSplit = buildBrandSplit(supervisorData, brandData);

  // ── 7. Overall KPIs (fallback: sum from supervisor rows) ──────────────────
  if ((overallTarget === 0 || overallMTD === 0) && supervisorData.length > 0) {
    overallTarget = supervisorData.reduce((s, d) => s + d.target, 0);
    overallMTD    = supervisorData.reduce((s, d) => s + d.mtd,    0);
  }
  const achievementPct = overallTarget > 0 ? Math.round((overallMTD / overallTarget) * 1000) / 10 : 0;

  return {
    reportDate, timeGonePct, daysGone, daysTotal,
    overallKPIs: { totalTarget: Math.round(overallTarget), totalMTD: Math.round(overallMTD), achievementPct },
    supervisorData,
    supervisorBrandSplit,
    keyAccountsData,
    brandData,
    salesExecData,
  };
}

// ── Key account extraction ────────────────────────────────────────────────────
function extractKeyAccounts(wb: XLSX.WorkBook): KeyAccountRow[] {
  const results: KeyAccountRow[] = [];
  const seen = new Set<string>();

  const kaSheet = findSheet(wb, "KEY ACCOUNT", "KA SUMMARY", "KEY ACC");
  if (kaSheet) {
    const rows  = toRows(kaSheet);
    let hdrIdx  = findHeaderRow(rows, "MANAGER", "TARGET");
    if (hdrIdx < 0) hdrIdx = findHeaderRow(rows, "NAME", "TARGET");
    const hdr   = hdrIdx >= 0 ? (rows[hdrIdx] as unknown[]) : null;
    const cName = hdr ? pickNameCol(hdr, "MANAGER", "NAME")                               : 0;
    const cGrp  = hdr ? hdr.findIndex(c => has(c, "GROUP") || has(c, "CUSTOMER"))          : -1;
    const cTgt  = hdr ? pickCol(hdr, ["MONTH TARGET", "TARGET"], "TARGET", 1)              : 1;
    const cMTD  = hdr ? pickCol(hdr, ["TOTAL MTD", "SV MTD"],    "MTD",    2)              : 2;
    const start = hdrIdx >= 0 ? hdrIdx + 1 : 0;
    for (let r = start; r < rows.length; r++) {
      const row  = rows[r] as unknown[];
      const name = str(row?.[cName]);
      if (!name || name.toLowerCase().includes("total")) continue;
      const tgt = num(row[cTgt]);
      const mtd = num(row[cMTD]);
      if (tgt === 0 && mtd === 0) continue;
      const grp = cGrp >= 0 ? str(row[cGrp]) || name : name;
      if (!seen.has(name)) {
        seen.add(name);
        results.push({ manager: name, group: grp, target: Math.round(tgt), mtd: Math.round(mtd),
          pct: tgt > 0 ? Math.round((mtd / tgt) * 1000) / 10 : 0 });
      }
    }
  }

  // Fallback: scan supervisor sheet for known KA manager names
  if (results.length === 0) {
    const KA = ["RACHA", "MANJU", "AFROZE", "RINU", "RANI"];
    const supSheet = findSheet(wb, "SUPERVISOR SUMMARY", "SUPERVISOR");
    if (supSheet) {
      const rows = toRows(supSheet);
      for (const rawRow of rows as unknown[][]) {
        const name = str(rawRow?.[0]);
        if (!name) continue;
        if (KA.some(k => name.toUpperCase().includes(k))) {
          const tgt = num(rawRow[1]);
          const mtd = num(rawRow[2]);
          if ((tgt > 0 || mtd > 0) && !seen.has(name)) {
            seen.add(name);
            results.push({ manager: name, group: str(rawRow[3]) || name,
              target: Math.round(tgt), mtd: Math.round(mtd),
              pct: tgt > 0 ? Math.round((mtd / tgt) * 1000) / 10 : 0 });
          }
        }
      }
    }
  }

  return results;
}

// ── Supervisor brand split ────────────────────────────────────────────────────
function buildBrandSplit(
  supervisors: Array<SupervisorRow & { _indomie?: number; _other?: number }>,
  brandData: BrandRow[]
): BrandSplitRow[] {
  // Prefer per-supervisor Indomie values read directly from the sheet
  if (supervisors.some(sv => sv._indomie !== undefined)) {
    return supervisors.map(sv => ({
      name:    sv.name,
      indomie: sv._indomie ?? 0,
      other:   sv._other   ?? Math.max(0, sv.mtd - (sv._indomie ?? 0)),
      total:   sv.mtd,
      target:  sv.target,
      pct:     sv.pct,
    }));
  }

  // Fallback: derive Indomie share from Indofood brand rows
  const indofoodMTD = brandData
    .filter(b => up(b.supplier).includes("INDOFOOD") || up(b.brand).includes("INDOMIE"))
    .reduce((s, b) => s + b.mtd, 0);
  const totalMTD = brandData.reduce((s, b) => s + b.mtd, 0);
  const share = totalMTD > 0 ? indofoodMTD / totalMTD : 0.35;

  return supervisors.map(sv => ({
    name:    sv.name,
    indomie: Math.round(sv.mtd * share),
    other:   Math.round(sv.mtd * (1 - share)),
    total:   sv.mtd,
    target:  sv.target,
    pct:     sv.pct,
  }));
}
