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

// Required sheet patterns for this dashboard — must match at least one in each group
const REQUIRED_SHEETS: { label: string; patterns: string[] }[] = [
  { label: "Supervisor Summary",     patterns: ["SUPERVISOR"] },
  { label: "Brandwise Performance",  patterns: ["BRANDWISE", "BRAND"] },
];

// ── tiny helpers ─────────────────────────────────────────────────────────────
function num(v: unknown): number {
  if (v === null || v === undefined || v === "") return 0;
  if (v instanceof Date) return 0;
  const n = parseFloat(String(v).replace(/,/g, ""));
  return isNaN(n) ? 0 : n;
}
function str(v: unknown): string {
  if (v === null || v === undefined) return "";
  return String(v).trim();
}
function cellContains(cell: unknown, sub: string): boolean {
  return typeof cell === "string" && cell.toUpperCase().includes(sub.toUpperCase());
}

// Find a sheet whose name contains any of the given patterns (case-insensitive)
function findSheet(wb: XLSX.WorkBook, ...patterns: string[]): XLSX.WorkSheet | null {
  for (const pat of patterns) {
    const found = wb.SheetNames.find(n => n.toUpperCase().includes(pat.toUpperCase()));
    if (found) return wb.Sheets[found];
  }
  return null;
}

// Find the sheet name whose name contains any of the given patterns
function findSheetName(wb: XLSX.WorkBook, ...patterns: string[]): string | null {
  for (const pat of patterns) {
    const found = wb.SheetNames.find(n => n.toUpperCase().includes(pat.toUpperCase()));
    if (found) return found;
  }
  return null;
}

// Convert sheet → 2-D array
function toRows(sheet: XLSX.WorkSheet): unknown[][] {
  return XLSX.utils.sheet_to_json<unknown[]>(sheet, { header: 1, defval: null });
}

// Find the first row (index) whose joined text contains ALL keywords
function findHeaderRow(rows: unknown[][], ...keywords: string[]): number {
  for (let r = 0; r < Math.min(rows.length, 40); r++) {
    const row = rows[r] as unknown[];
    if (!row) continue;
    const text = row.map(c => str(c).toUpperCase()).join("  ");
    if (keywords.every(k => text.includes(k.toUpperCase()))) return r;
  }
  return -1;
}

/**
 * Priority-based column finder — tries each keyword in order and returns the
 * index of the FIRST column header that matches. Unlike Math.max(findCol, findCol),
 * this never accidentally returns a wrong column when one keyword isn't found.
 */
function findColPriority(headerRow: unknown[], ...keywords: string[]): number {
  for (const kw of keywords) {
    const idx = (headerRow as unknown[]).findIndex(c =>
      typeof c === "string" && c.toUpperCase().includes(kw.toUpperCase())
    );
    if (idx >= 0) return idx;
  }
  return -1;
}

/**
 * Find the column index whose header text EXACTLY equals (case-insensitive)
 * one of the given keywords, before falling back to substring match.
 */
function findColExact(headerRow: unknown[], ...keywords: string[]): number {
  // First pass: exact match
  for (const kw of keywords) {
    const idx = (headerRow as unknown[]).findIndex(c =>
      typeof c === "string" && c.trim().toUpperCase() === kw.toUpperCase()
    );
    if (idx >= 0) return idx;
  }
  // Second pass: substring match in priority order
  return findColPriority(headerRow, ...keywords);
}

// ── Sheet validation ──────────────────────────────────────────────────────────
export function validateWorkbook(wb: XLSX.WorkBook): void {
  const missing: string[] = [];
  for (const req of REQUIRED_SHEETS) {
    const found = req.patterns.some(pat =>
      wb.SheetNames.some(n => n.toUpperCase().includes(pat.toUpperCase()))
    );
    if (!found) missing.push(req.label);
  }
  if (missing.length > 0) {
    const found = wb.SheetNames.join(", ") || "(none)";
    throw new Error(
      `This file is not supported. Missing required sheet(s): ${missing.join(", ")}.\n` +
      `Sheets found: ${found}.\n` +
      `Please upload a Sales vs. Target report file with "Supervisor Summary" and "Brandwise Performance" sheets.`
    );
  }
}

// ══════════════════════════════════════════════════════════════════════════════
export async function parseExcelFile(file: File): Promise<ParsedData> {
  const ab = await file.arrayBuffer();
  const wb = XLSX.read(ab, { type: "array", cellDates: true });

  // ── Validate required sheets first ─────────────────────────────────────────
  validateWorkbook(wb);

  // ── Defaults ──────────────────────────────────────────────────────────────
  let reportDate  = new Date().toLocaleDateString("en-US", { month: "long", day: "numeric", year: "numeric" });
  let timeGonePct = 56.7;
  let daysGone    = 17;
  const daysTotal = 30;

  // ── 1. Extract report date from any sheet's top rows ─────────────────────
  for (const sname of wb.SheetNames) {
    const rows = toRows(wb.Sheets[sname]);
    let found = false;
    for (let r = 0; r < Math.min(rows.length, 6) && !found; r++) {
      for (const cell of (rows[r] as unknown[])) {
        if (cell instanceof Date && !isNaN(cell.getTime())) {
          reportDate = cell.toLocaleDateString("en-US", { month: "long", day: "numeric", year: "numeric" });
          found = true;
          break;
        }
      }
    }
    if (found) break;
  }

  // ── 2. Extract time-gone from any sheet ───────────────────────────────────
  outerTG:
  for (const sname of wb.SheetNames) {
    const rows = toRows(wb.Sheets[sname]);
    for (const rawRow of rows as unknown[][]) {
      if (!rawRow) continue;
      for (let c = 0; c < rawRow.length; c++) {
        if (cellContains(rawRow[c], "TIME GONE") || cellContains(rawRow[c], "DAYS GONE")) {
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
  const supSheet = findSheet(wb, "SUPERVISOR SUMMARY", "SUPERVISOR");
  const supervisorData: SupervisorRow[] = [];
  const salesExecData:  SalesExecRow[]  = [];
  let overallTarget = 0;
  let overallMTD    = 0;

  if (supSheet) {
    const rows = toRows(supSheet);

    // Find the header row — look for a row with "SUPERVISOR" and some numeric column name
    let hdrIdx = findHeaderRow(rows, "SUPERVISOR", "TARGET");
    if (hdrIdx < 0) hdrIdx = findHeaderRow(rows, "SUPERVISOR", "MTD");
    if (hdrIdx < 0) hdrIdx = findHeaderRow(rows, "NAME", "TARGET", "MTD");

    let colName   = 0;  // default: supervisor name in col 0
    let colTarget = 1;  // default: month target in col 1
    let colMTD    = -1; // will be resolved below

    if (hdrIdx >= 0) {
      const hdr = rows[hdrIdx] as unknown[];

      // Name column
      const nameCol = findColExact(hdr, "SUPERVISOR", "NAME");
      if (nameCol >= 0) colName = nameCol;

      // Target column — "MONTH TARGET" is more specific than "TARGET", try it first
      const tgtCol = findColExact(hdr, "MONTH TARGET", "TARGET");
      if (tgtCol >= 0) colTarget = tgtCol;

      // MTD column — CRITICAL: we want the TOTAL MTD, not Indomie MTD or Other MTD
      // Try specific exact matches first, then fallback
      // "TOTAL MTD" > "SV MTD" > exact "MTD" > substring "MTD"
      const totalMtdCol = findColExact(hdr, "TOTAL MTD", "TOT MTD", "SV MTD", "TOTAL", "MTD");
      if (totalMtdCol >= 0) {
        colMTD = totalMtdCol;
      } else {
        // Scan right: find the LAST column containing "MTD" (usually total is rightmost of the MTD group)
        let lastMtd = -1;
        (hdr as unknown[]).forEach((c, i) => {
          if (cellContains(c, "MTD")) lastMtd = i;
        });
        if (lastMtd >= 0) colMTD = lastMtd;
        else colMTD = 2; // hard fallback
      }
    } else {
      // No header found — use hardcoded defaults for the known format
      // Known format: col0=supervisor, col1=target, col2=mtd
      colMTD = 2;
    }

    const start = hdrIdx >= 0 ? hdrIdx + 1 : 0;

    for (let r = start; r < rows.length; r++) {
      const row = rows[r] as unknown[];
      if (!row) continue;
      const nameVal = row[colName];
      if (!nameVal || typeof nameVal !== "string") continue;
      const name = str(nameVal);
      if (!name) continue;

      const nl = name.toLowerCase();
      // Skip header/total/blank rows
      if (nl.includes("total") || nl.includes("grand") || nl === "supervisor" || nl === "name") continue;
      // Skip rows that look like headers
      if (nl.includes("month") || nl.includes("target") || nl.includes("mtd")) continue;

      const target = num(row[colTarget]);
      const mtd    = num(row[colMTD]);

      // A valid supervisor row has at least one non-zero value and looks like a real name
      if (target === 0 && mtd === 0) continue;
      if (name.length < 2) continue;

      const pct = target > 0 ? Math.round((mtd / target) * 1000) / 10 : 0;
      supervisorData.push({ name, target: Math.round(target), mtd: Math.round(mtd), pct });
      overallTarget += target;
      overallMTD    += mtd;
    }

    // Try to extract Indomie / Other split from this sheet
    // The supervisor sheet may have: name | month_target | indomie_mtd | other_mtd | total_mtd
    // Detect by looking for "INDOMIE" and "OTHER" header columns
    if (hdrIdx >= 0) {
      const hdr = rows[hdrIdx] as unknown[];
      const colIndomie = findColPriority(hdr, "INDOMIE");
      const colOther   = findColPriority(hdr, "OTHER");
      if (colIndomie >= 0) {
        // Re-enrich supervisorData with brand split
        for (let r = hdrIdx + 1; r < rows.length; r++) {
          const row  = rows[r] as unknown[];
          if (!row) continue;
          const name = str(row[colName]);
          if (!name) continue;
          const sv = supervisorData.find(s => s.name === name);
          if (!sv) continue;
          const indomie = num(row[colIndomie]);
          const other   = colOther >= 0 ? num(row[colOther]) : sv.mtd - indomie;
          // Store for brand split below — we'll carry it via a temp map
          (sv as any)._indomie = Math.round(indomie);
          (sv as any)._other   = Math.round(Math.max(0, other));
        }
      }
    }
  }

  // ── 4. Brandwise sheet ────────────────────────────────────────────────────
  const brandSheet = findSheet(wb, "BRANDWISE", "BRAND");
  const brandData: BrandRow[] = [];

  if (brandSheet) {
    const rows = toRows(brandSheet);

    // Override time-gone from brandwise header if present (it's often the most accurate)
    for (let r = 0; r < Math.min(rows.length, 8); r++) {
      const row = rows[r] as unknown[];
      if (!row) continue;
      for (let c = 0; c < row.length; c++) {
        if (cellContains(row[c], "TIME GONE") || cellContains(row[c], "TIME ELAPSED")) {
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

    // Find the data header row
    let hdrIdx = findHeaderRow(rows, "SUPPLIER", "BRAND");
    if (hdrIdx < 0) hdrIdx = findHeaderRow(rows, "BRAND", "TARGET");

    let colSupplier = 0;
    let colBrand    = 1;
    let colTarget   = 2; // ESF target — hard fallback for the known format
    let colMTD      = 5; // SV MTD    — hard fallback for the known format

    if (hdrIdx >= 0) {
      const hdr = rows[hdrIdx] as unknown[];

      const sCol = findColExact(hdr, "SUPPLIER");
      if (sCol >= 0) colSupplier = sCol;

      const bCol = findColExact(hdr, "BRAND");
      if (bCol >= 0) colBrand = bCol;

      // Target: prefer "SV TARGET" (sales value target), then "ESF TARGET", then "TARGET"
      const tCol = findColExact(hdr, "SV TARGET", "ESF TARGET", "TARGET");
      if (tCol >= 0) colTarget = tCol;

      // MTD: prefer "SV MTD" (sales value MTD — this is the AED value we want)
      // If there are multiple MTD columns, "SV MTD" is the one we want
      const mCol = findColExact(hdr, "SV MTD", "MTD");
      if (mCol >= 0) colMTD = mCol;
      // If the exact match didn't work, scan for the last "MTD" column (SV MTD is usually rightmost)
      if (mCol < 0) {
        let lastMtd = -1;
        (hdr as unknown[]).forEach((c, i) => { if (cellContains(c, "MTD")) lastMtd = i; });
        if (lastMtd >= 0) colMTD = lastMtd;
      }
    }

    // Extract overall KPIs from any "ACHIEVEMENT VS" / "GRAND TOTAL" row before the header
    const searchUntil = hdrIdx >= 0 ? hdrIdx : Math.min(rows.length, 10);
    for (let r = 0; r < searchUntil; r++) {
      const row = rows[r] as unknown[];
      if (!row) continue;
      const rowText = row.map(c => str(c).toUpperCase()).join(" ");
      if (rowText.includes("ACHIEVEMENT VS") || rowText.includes("GRAND TOTAL") || rowText.includes("OVERALL")) {
        const tgt = num(row[colTarget]);
        const mtd = num(row[colMTD]);
        if (tgt > 0 && mtd > 0 && overallTarget === 0) {
          overallTarget = tgt;
          overallMTD    = mtd;
        }
      }
    }

    const start = hdrIdx >= 0 ? hdrIdx + 1 : 5;

    for (let r = start; r < rows.length; r++) {
      const row = rows[r] as unknown[];
      if (!row) continue;

      const supplier = str(row[colSupplier]);
      const brand    = str(row[colBrand]);
      if (!supplier || !brand) continue;
      // Skip header/total/placeholder rows
      if (brand.toLowerCase() === "brand" || supplier.toLowerCase() === "supplier") continue;
      if (brand.toLowerCase().includes("total") || supplier.toLowerCase().includes("total")) continue;
      if (brand === "MISSING BRAND") continue;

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

  // ── 7. Finalise overall KPIs ──────────────────────────────────────────────
  if ((overallTarget === 0 || overallMTD === 0) && supervisorData.length > 0) {
    overallTarget = supervisorData.reduce((s, d) => s + d.target, 0);
    overallMTD    = supervisorData.reduce((s, d) => s + d.mtd, 0);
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
const KA_KEYWORDS = ["RACHA", "MANJU", "AFROZE", "RINU", "RANI", "C4", "SPINNEYS", "AL WAFA", "AL MAYA", "AJMAN"];

function extractKeyAccounts(wb: XLSX.WorkBook): KeyAccountRow[] {
  const results: KeyAccountRow[] = [];
  const seen = new Set<string>();

  // 1. Try a dedicated KA sheet
  const kaSheet = findSheet(wb, "KEY ACCOUNT", "KA SUMMARY", "KEY ACC");
  if (kaSheet) {
    const rows   = toRows(kaSheet);
    let hdrIdx   = findHeaderRow(rows, "MANAGER", "TARGET");
    if (hdrIdx < 0) hdrIdx = findHeaderRow(rows, "NAME", "TARGET");
    const hdr    = hdrIdx >= 0 ? (rows[hdrIdx] as unknown[]) : null;
    const cName  = hdr ? findColExact(hdr, "MANAGER", "NAME")        : 0;
    const cGroup = hdr ? findColExact(hdr, "GROUP", "CUSTOMER")      : -1;
    const cTgt   = hdr ? findColExact(hdr, "MONTH TARGET", "TARGET") : 1;
    const cMTD   = hdr ? findColExact(hdr, "TOTAL MTD", "MTD")       : 2;
    const start  = hdrIdx >= 0 ? hdrIdx + 1 : 0;
    for (let r = start; r < rows.length; r++) {
      const row  = rows[r] as unknown[];
      const name = str(row[cName >= 0 ? cName : 0]);
      if (!name || name.toLowerCase().includes("total")) continue;
      const tgt  = num(row[cTgt >= 0 ? cTgt : 1]);
      const mtd  = num(row[cMTD >= 0 ? cMTD : 2]);
      if (tgt === 0 && mtd === 0) continue;
      const grp  = cGroup >= 0 && row[cGroup] ? str(row[cGroup]) : name;
      const pct  = tgt > 0 ? Math.round((mtd / tgt) * 1000) / 10 : 0;
      if (!seen.has(name)) { seen.add(name); results.push({ manager: name, group: grp, target: Math.round(tgt), mtd: Math.round(mtd), pct }); }
    }
  }

  // 2. If no dedicated KA sheet, scan supervisor sheet for known KA names
  if (results.length === 0) {
    const supSheet = findSheet(wb, "SUPERVISOR SUMMARY", "SUPERVISOR");
    if (supSheet) {
      const rows = toRows(supSheet);
      for (const rawRow of rows as unknown[][]) {
        if (!rawRow) continue;
        const name = str(rawRow[0]);
        if (!name) continue;
        if (KA_KEYWORDS.some(kw => name.toUpperCase().includes(kw))) {
          const tgt = num(rawRow[1]);
          const mtd = num(rawRow[2]);
          if ((tgt > 0 || mtd > 0) && !seen.has(name)) {
            seen.add(name);
            results.push({ manager: name, group: str(rawRow[3]) || name, target: Math.round(tgt), mtd: Math.round(mtd), pct: tgt > 0 ? Math.round((mtd / tgt) * 1000) / 10 : 0 });
          }
        }
      }
    }
  }

  return results;
}

// ── Supervisor brand split ────────────────────────────────────────────────────
function buildBrandSplit(supervisors: SupervisorRow[], brandData: BrandRow[]): BrandSplitRow[] {
  // If supervisorData has _indomie attached (detected from the sheet), use that
  if (supervisors.some(sv => (sv as any)._indomie !== undefined)) {
    return supervisors.map(sv => ({
      name:    sv.name,
      indomie: (sv as any)._indomie ?? 0,
      other:   (sv as any)._other   ?? sv.mtd,
      total:   sv.mtd,
      target:  sv.target,
      pct:     sv.pct,
    }));
  }

  // Fallback: approximate from brand data proportions
  const totalIndomie = brandData
    .filter(b => b.brand.toUpperCase().includes("INDOMIE") || b.supplier.toUpperCase().includes("INDOFOOD"))
    .reduce((s, b) => s + b.mtd, 0);
  const totalAll = brandData.reduce((s, b) => s + b.mtd, 0);
  const indomieShare = totalAll > 0 ? totalIndomie / totalAll : 0.35;

  return supervisors.map(sv => ({
    name:    sv.name,
    indomie: Math.round(sv.mtd * indomieShare),
    other:   Math.round(sv.mtd * (1 - indomieShare)),
    total:   sv.mtd,
    target:  sv.target,
    pct:     sv.pct,
  }));
}
