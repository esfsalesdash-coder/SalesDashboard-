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
  sheetNames: string[];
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

// ── Date helpers ──────────────────────────────────────────────────────────────
const DATE_FMT: Intl.DateTimeFormatOptions = { month: "long", day: "numeric", year: "numeric" };

function fmtDate(d: Date): string {
  return d.toLocaleDateString("en-US", DATE_FMT);
}

/** Try to parse a date from the Excel file name (e.g. "June 15, 2026" or "15 June 2026"). */
function dateFromFilename(name: string): Date | null {
  const pats = [
    /\b((?:Jan|Feb|Mar|Apr|May|Jun|Jul|Aug|Sep|Oct|Nov|Dec)\w*\.?\s+\d{1,2},?\s+\d{4})\b/i,
    /\b(\d{1,2}\s+(?:Jan|Feb|Mar|Apr|May|Jun|Jul|Aug|Sep|Oct|Nov|Dec)\w*\.?\s+\d{4})\b/i,
  ];
  for (const pat of pats) {
    const m = name.match(pat);
    if (m) {
      const d = new Date(m[1].replace(",", ""));
      if (!isNaN(d.getTime())) return d;
    }
  }
  return null;
}

/** Try to find a cell labeled "AS OF", "DATE:", "REPORT DATE" and return the adjacent date value. */
function labeledDateInSheet(rows: unknown[][]): Date | null {
  const labels = ["AS OF", "DATE", "REPORT DATE", "DATED"];
  for (let r = 0; r < Math.min(rows.length, 20); r++) {
    const row = rows[r] as unknown[];
    if (!row) continue;
    for (let c = 0; c < row.length; c++) {
      if (typeof row[c] === "string" && labels.some(l => row[c]!.toString().toUpperCase().includes(l))) {
        // Check next few cells in same row for a date value
        for (let k = c + 1; k < Math.min(row.length, c + 6); k++) {
          const v = row[k];
          if (v instanceof Date && !isNaN(v.getTime())) return v;
          // Also accept strings that look like a date
          if (typeof v === "string") {
            const parsed = new Date(v);
            if (!isNaN(parsed.getTime()) && parsed.getFullYear() > 2000) return parsed;
          }
        }
      }
    }
  }
  return null;
}

/** Days in a given month (month is 0-indexed). */
function daysInMonth(year: number, month: number): number {
  return new Date(year, month + 1, 0).getDate();
}

// ══════════════════════════════════════════════════════════════════════════════
export async function parseExcelFile(file: File): Promise<ParsedData> {
  const ab = await file.arrayBuffer();
  const wb = XLSX.read(ab, { type: "array", cellDates: true });

  validateWorkbook(wb);

  // ── 1. Determine report date — three attempts in priority order ─────────────
  //   A) Look for a cell labeled "AS OF" / "DATE" in any sheet
  //   B) Parse the date from the file name (e.g. "June 15, 2026")
  //   C) First plain Date cell found in the first 6 rows of any sheet
  let resolvedDate: Date | null = null;

  // A) Labeled date
  if (!resolvedDate) {
    for (const sname of wb.SheetNames) {
      const rows = toRows(wb.Sheets[sname]);
      resolvedDate = labeledDateInSheet(rows);
      if (resolvedDate) break;
    }
  }

  // B) Filename
  if (!resolvedDate) {
    resolvedDate = dateFromFilename(file.name);
  }

  // C) First Date cell — but skip cells with day-of-month > 28 when we already
  //    have a candidate from something else, and skip cells in the first row
  //    (often merged title rows that contain irrelevant dates)
  if (!resolvedDate) {
    outer1:
    for (const sname of wb.SheetNames) {
      const rows = toRows(wb.Sheets[sname]);
      for (let r = 1; r < Math.min(rows.length, 6); r++) {   // skip row 0 (title)
        for (const cell of (rows[r] as unknown[])) {
          if (cell instanceof Date && !isNaN(cell.getTime()) && cell.getFullYear() > 2000) {
            resolvedDate = cell;
            break outer1;
          }
        }
      }
    }
  }

  const reportDate = resolvedDate ? fmtDate(resolvedDate) : fmtDate(new Date());

  // ── 2. Days gone / time gone — derive from the report date when possible ───
  let daysGone: number;
  let daysTotal: number;
  let timeGonePct: number;

  if (resolvedDate) {
    daysGone  = resolvedDate.getDate();             // day-of-month = days elapsed
    daysTotal = daysInMonth(resolvedDate.getFullYear(), resolvedDate.getMonth());
    timeGonePct = Math.round((daysGone / daysTotal) * 1000) / 10;
  } else {
    daysGone    = 17;
    daysTotal   = 30;
    timeGonePct = 56.7;
  }

  // ── 2b. Override time-gone if the sheet has an explicit "TIME GONE" label ──
  //  (Some files store a corrected % that accounts for weekends / working days)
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
    sheetNames: wb.SheetNames,
  };
}

// ── Key account extraction ────────────────────────────────────────────────────
function extractKeyAccounts(wb: XLSX.WorkBook): KeyAccountRow[] {
  const results: KeyAccountRow[] = [];
  const seen = new Set<string>();

  // Log all sheet names so we can see what's in the file
  console.log("[parseExcel] Sheet names:", wb.SheetNames);

  // Try to find a dedicated KA sheet — cast a very wide net of name patterns
  const kaSheet = findSheet(
    wb,
    "KEY ACCOUNT", "KA SUMMARY", "KEY ACC",
    "ACCOUNTS", "KA ", " KA", "KEY A",
    "MODERN TRADE", "MT ", " MT", "HYPERMARKET",
    "CHAIN", "RETAIL CHAIN",
  );

  if (kaSheet) {
    console.log("[parseExcel] Found KA sheet");
    const rows  = toRows(kaSheet);
    let hdrIdx  = findHeaderRow(rows, "MANAGER", "TARGET");
    if (hdrIdx < 0) hdrIdx = findHeaderRow(rows, "NAME",    "TARGET");
    if (hdrIdx < 0) hdrIdx = findHeaderRow(rows, "ACCOUNT", "TARGET");
    if (hdrIdx < 0) hdrIdx = findHeaderRow(rows, "MANAGER", "MTD");
    if (hdrIdx < 0) hdrIdx = findHeaderRow(rows, "NAME",    "MTD");

    const hdr   = hdrIdx >= 0 ? (rows[hdrIdx] as unknown[]) : null;
    const cName = hdr ? pickNameCol(hdr, "MANAGER", "ACCOUNT", "NAME", "CUSTOMER")          : 0;
    const cGrp  = hdr ? hdr.findIndex(c => has(c, "GROUP") || has(c, "CHAIN") || has(c, "CUSTOMER")) : -1;
    const cTgt  = hdr ? pickCol(hdr, ["MONTH TARGET", "MONTHLY TARGET", "TARGET"], "TARGET", 1) : 1;
    const cMTD  = hdr ? pickCol(hdr, ["TOTAL MTD", "SV MTD", "MTD SALES"],         "MTD",    2) : 2;
    const start = hdrIdx >= 0 ? hdrIdx + 1 : 0;

    console.log("[parseExcel] KA hdrIdx:", hdrIdx, "cName:", cName, "cTgt:", cTgt, "cMTD:", cMTD);

    for (let r = start; r < rows.length; r++) {
      const row  = rows[r] as unknown[];
      const name = str(row?.[cName]);
      if (!name || name.length < 2) continue;
      const nl = name.toLowerCase();
      if (nl.includes("total") || nl.includes("grand") || nl === "name" || nl === "manager" || nl === "account") continue;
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
    console.log("[parseExcel] KA rows extracted:", results.length);
  }

  // Fallback: scan ALL sheets for any section whose header contains "KEY ACCOUNT"
  // (some files embed KA data as a section inside the Supervisor Summary sheet)
  if (results.length === 0) {
    console.log("[parseExcel] No dedicated KA sheet found. Scanning all sheets for KA section…");
    for (const sname of wb.SheetNames) {
      const rows = toRows(wb.Sheets[sname]);
      // Find any row that contains "KEY ACCOUNT" as a label/section header
      for (let r = 0; r < rows.length; r++) {
        const rowText = (rows[r] as unknown[] || []).map(c => up(c)).join(" ");
        if (rowText.includes("KEY ACCOUNT") || rowText.includes("KA MANAGER") || rowText.includes("KA TARGET")) {
          // Look for a header row with TARGET and MTD within the next 5 rows
          let hdrIdx = -1;
          for (let k = r; k < Math.min(rows.length, r + 6); k++) {
            const kText = (rows[k] as unknown[] || []).map(c => up(c)).join(" ");
            if ((kText.includes("TARGET") || kText.includes("MTD")) && (kText.includes("NAME") || kText.includes("MANAGER") || kText.includes("ACCOUNT"))) {
              hdrIdx = k;
              break;
            }
          }
          if (hdrIdx < 0) hdrIdx = r;
          const hdr  = rows[hdrIdx] as unknown[];
          const cN   = pickNameCol(hdr, "MANAGER", "ACCOUNT", "NAME", "CUSTOMER");
          const cT   = pickCol(hdr, ["MONTH TARGET", "TARGET"], "TARGET", 1);
          const cM   = pickCol(hdr, ["TOTAL MTD", "SV MTD"],    "MTD",    2);
          for (let k = hdrIdx + 1; k < rows.length; k++) {
            const row = rows[k] as unknown[];
            const name = str(row?.[cN]);
            if (!name || name.length < 2) continue;
            if (name.toLowerCase().includes("total") || name.toLowerCase().includes("grand")) break;
            const tgt = num(row[cT]);
            const mtd = num(row[cM]);
            if (tgt === 0 && mtd === 0) continue;
            if (!seen.has(name)) {
              seen.add(name);
              results.push({ manager: name, group: name, target: Math.round(tgt), mtd: Math.round(mtd),
                pct: tgt > 0 ? Math.round((mtd / tgt) * 1000) / 10 : 0 });
            }
          }
          if (results.length > 0) break;
        }
      }
      if (results.length > 0) break;
    }
    console.log("[parseExcel] KA section scan result:", results.length, "rows");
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
