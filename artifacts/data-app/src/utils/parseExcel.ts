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
function contains(a: unknown, sub: string): boolean {
  return typeof a === "string" && a.toUpperCase().includes(sub.toUpperCase());
}

// Find a sheet by trying multiple possible names (case-insensitive substring match)
function findSheet(wb: XLSX.WorkBook, ...candidates: string[]): XLSX.WorkSheet | null {
  const names = wb.SheetNames;
  for (const cand of candidates) {
    const found = names.find(n => n.toUpperCase().includes(cand.toUpperCase()));
    if (found) return wb.Sheets[found];
  }
  return null;
}

// Convert a sheet to a 2-D array of unknowns
function toRows(sheet: XLSX.WorkSheet): unknown[][] {
  return XLSX.utils.sheet_to_json<unknown[]>(sheet, { header: 1, defval: null });
}

// Find a row index whose cells contain ALL of the given keywords (case-insensitive)
function findHeaderRow(rows: unknown[][], ...keywords: string[]): number {
  for (let r = 0; r < Math.min(rows.length, 30); r++) {
    const row = rows[r] as unknown[];
    if (!row) continue;
    const rowText = row.map(c => str(c).toUpperCase()).join(" ");
    if (keywords.every(k => rowText.includes(k.toUpperCase()))) return r;
  }
  return -1;
}

// Find the column index of the first cell whose text contains `keyword`
function findCol(headerRow: unknown[], keyword: string): number {
  if (!headerRow) return -1;
  return (headerRow as unknown[]).findIndex(c => contains(c, keyword));
}

// ══════════════════════════════════════════════════════════════════════════════
export async function parseExcelFile(file: File): Promise<ParsedData> {
  const ab = await file.arrayBuffer();
  const wb = XLSX.read(ab, { type: "array", cellDates: true });

  // ── Defaults ──────────────────────────────────────────────────────────────
  let reportDate    = new Date().toLocaleDateString("en-US", { month: "long", day: "numeric", year: "numeric" });
  let timeGonePct   = 56.7;
  let daysGone      = 17;
  const daysTotal   = 30;

  // ── 1. Try to extract report date from ANY sheet header rows ──────────────
  for (const sname of wb.SheetNames) {
    const rows = toRows(wb.Sheets[sname]);
    for (let r = 0; r < Math.min(rows.length, 8); r++) {
      for (const cell of (rows[r] as unknown[])) {
        if (cell instanceof Date && !isNaN(cell.getTime())) {
          reportDate = cell.toLocaleDateString("en-US", { month: "long", day: "numeric", year: "numeric" });
          break;
        }
      }
    }
  }

  // ── 2. Extract time gone from ANY sheet ───────────────────────────────────
  outer:
  for (const sname of wb.SheetNames) {
    const rows = toRows(wb.Sheets[sname]);
    for (const row of rows as unknown[][]) {
      if (!row) continue;
      for (let c = 0; c < row.length; c++) {
        if (contains(row[c], "TIME GONE") || contains(row[c], "DAYS GONE") || contains(row[c], "TIME ELAPSED")) {
          // look for a percentage number in the next few cells
          for (let k = c + 1; k < Math.min(row.length, c + 6); k++) {
            const v = row[k];
            if (typeof v === "number" && v > 0) {
              const pct = v <= 1 ? v * 100 : v;
              if (pct > 0 && pct <= 100) {
                timeGonePct = Math.round(pct * 10) / 10;
                daysGone    = Math.round((timeGonePct / 100) * daysTotal);
                break outer;
              }
            }
          }
        }
      }
    }
  }

  // ── 3. Supervisor sheet ───────────────────────────────────────────────────
  const supSheet = findSheet(wb, "Supervisor Summary", "Supervisor", "Sup Summary");
  const supervisorData: SupervisorRow[]  = [];
  const salesExecData:  SalesExecRow[]   = [];
  let overallTarget = 0;
  let overallMTD    = 0;

  if (supSheet) {
    const rows = toRows(supSheet);
    // Find the header row — must contain SUPERVISOR/NAME and TARGET/MONTH
    let hdr = findHeaderRow(rows, "SUPERVISOR", "TARGET");
    if (hdr < 0) hdr = findHeaderRow(rows, "NAME", "TARGET");
    if (hdr < 0) hdr = findHeaderRow(rows, "SUPERVISOR", "MTD");

    const headerRow = hdr >= 0 ? (rows[hdr] as unknown[]) : null;
    const colName   = headerRow ? Math.max(findCol(headerRow, "SUPERVISOR"), findCol(headerRow, "NAME")) : 0;
    const colTarget = headerRow ? Math.max(findCol(headerRow, "TARGET"), findCol(headerRow, "MONTH TARGET")) : 1;
    const colMTD    = headerRow ? Math.max(findCol(headerRow, "MTD"), findCol(headerRow, "ACTUAL"), findCol(headerRow, "SALES")) : 2;

    const start = hdr >= 0 ? hdr + 1 : 0;

    for (let r = start; r < rows.length; r++) {
      const row = rows[r] as unknown[];
      if (!row || !row[colName >= 0 ? colName : 0]) continue;
      const name = str(row[colName >= 0 ? colName : 0]);
      if (!name) continue;
      const nameLow = name.toLowerCase();

      // Skip totals / grand total rows
      if (nameLow.includes("total") || nameLow.includes("grand") || nameLow === "supervisor" || nameLow === "name") continue;

      const tIdx = colTarget >= 0 ? colTarget : 1;
      const mIdx = colMTD    >= 0 ? colMTD    : 2;
      const target = num(row[tIdx]);
      const mtd    = num(row[mIdx]);
      if (target === 0 && mtd === 0) continue;

      const pct = target > 0 ? Math.round((mtd / target) * 1000) / 10 : 0;
      supervisorData.push({ name, target: Math.round(target), mtd: Math.round(mtd), pct });
      overallTarget += target;
      overallMTD    += mtd;
    }
  }

  // ── 4. Brandwise sheet ────────────────────────────────────────────────────
  const brandSheet = findSheet(wb, "Brandwise", "Brand", "Brands", "Product");
  const brandData: BrandRow[] = [];

  if (brandSheet) {
    const rows = toRows(brandSheet);

    // Extract time-gone override from first few rows
    for (let r = 0; r < Math.min(rows.length, 8); r++) {
      const row = rows[r] as unknown[];
      if (!row) continue;
      for (let c = 0; c < row.length; c++) {
        if (contains(row[c], "TIME GONE") || contains(row[c], "TIME ELAPSED")) {
          for (let k = c + 1; k < Math.min(row.length, c + 6); k++) {
            const v = row[k];
            if (typeof v === "number" && v > 0) {
              const pct = v <= 1 ? v * 100 : v;
              if (pct > 0 && pct <= 100) {
                timeGonePct = Math.round(pct * 10) / 10;
                daysGone    = Math.round((timeGonePct / 100) * daysTotal);
              }
            }
          }
        }
      }
    }

    // Find the header row containing SUPPLIER/BRAND and TARGET
    let hdr = findHeaderRow(rows, "SUPPLIER", "BRAND");
    if (hdr < 0) hdr = findHeaderRow(rows, "BRAND", "TARGET");
    if (hdr < 0) hdr = findHeaderRow(rows, "PRODUCT", "TARGET");

    const headerRow   = hdr >= 0 ? (rows[hdr] as unknown[]) : null;

    // Column detection — look for meaningful header names
    let colSupplier = headerRow ? findCol(headerRow, "SUPPLIER") : 0;
    let colBrand    = headerRow ? findCol(headerRow, "BRAND")    : 1;
    let colTarget   = -1;
    let colMTD      = -1;

    if (headerRow) {
      // Target: prefer "SV TARGET" or "ESF TARGET" or just "TARGET"
      colTarget = findCol(headerRow, "SV TARGET");
      if (colTarget < 0) colTarget = findCol(headerRow, "ESF TARGET");
      if (colTarget < 0) colTarget = findCol(headerRow, "TARGET");

      // MTD: prefer "SV MTD" or "MTD" or "ACTUAL" or "SALES"
      colMTD = findCol(headerRow, "SV MTD");
      if (colMTD < 0) colMTD = findCol(headerRow, "MTD");
      if (colMTD < 0) colMTD = findCol(headerRow, "ACTUAL");
      if (colMTD < 0) colMTD = findCol(headerRow, "SALES");
    }

    // Fallback column indices if header detection failed — use original structure
    if (colSupplier < 0) colSupplier = 0;
    if (colBrand    < 0) colBrand    = 1;
    if (colTarget   < 0) colTarget   = 2;  // ESF target col
    if (colMTD      < 0) colMTD      = 5;  // SV MTD col

    // Extract overall KPIs from rows before header
    for (let r = 0; r < Math.min(rows.length, hdr >= 0 ? hdr : 10); r++) {
      const row = rows[r] as unknown[];
      if (!row) continue;
      for (let c = 0; c < row.length; c++) {
        if (contains(row[c], "ACHIEVEMENT VS") || contains(row[c], "OVERALL") || contains(row[c], "GRAND TOTAL")) {
          const tgt = num(row[colTarget]);
          const mtd = num(row[colMTD]);
          if (tgt > 0 && mtd > 0 && overallTarget === 0) {
            overallTarget = tgt;
            overallMTD    = mtd;
          }
        }
      }
    }

    const start = hdr >= 0 ? hdr + 1 : 5;

    for (let r = start; r < rows.length; r++) {
      const row = rows[r] as unknown[];
      if (!row) continue;

      const supplier = str(row[colSupplier]);
      const brand    = str(row[colBrand]);
      if (!supplier || !brand) continue;
      if (brand.toLowerCase() === "brand" || supplier.toLowerCase() === "supplier") continue;
      if (brand.toLowerCase().includes("total") || supplier.toLowerCase().includes("total")) continue;
      if (brand === "MISSING BRAND") continue;

      const target = Math.max(0, Math.round(num(row[colTarget])));
      const mtd    = Math.round(num(row[colMTD]) * 100) / 100;

      if (target === 0 && (mtd === 0 || isNaN(mtd))) continue;

      const pct = target > 0 ? Math.round((mtd / target) * 1000) / 10 : null;
      brandData.push({ supplier, brand, target, mtd, pct });
    }
  }

  // ── 5. Key accounts — extract from supervisor sheet or summary ─────────────
  const keyAccountsData: KeyAccountRow[] = extractKeyAccounts(wb);

  // ── 6. Supervisor brand split (Indomie vs Other) ─────────────────────────
  const supervisorBrandSplit: BrandSplitRow[] = buildBrandSplit(wb, supervisorData, brandData);

  // ── 7. Finalise overall KPIs ──────────────────────────────────────────────
  // Re-sum from supervisorData if we didn't get it from the brandwise sheet header
  if ((overallTarget === 0 || overallMTD === 0) && supervisorData.length > 0) {
    overallTarget = supervisorData.reduce((s, d) => s + d.target, 0);
    overallMTD    = supervisorData.reduce((s, d) => s + d.mtd, 0);
  }

  const achievementPct = overallTarget > 0 ? Math.round((overallMTD / overallTarget) * 1000) / 10 : 0;

  return {
    reportDate,
    timeGonePct,
    daysGone,
    daysTotal,
    overallKPIs: { totalTarget: Math.round(overallTarget), totalMTD: Math.round(overallMTD), achievementPct },
    supervisorData,
    supervisorBrandSplit,
    keyAccountsData,
    brandData,
    salesExecData,
  };
}

// ── Key account extraction ────────────────────────────────────────────────────
const KA_KEYWORDS = ["C4", "SPINNEYS", "AL WAFA", "AL MAYA", "AJMAN CO", "MANJU", "RACHA", "AFROZE", "RINU", "RANI", "VIVA", "UNION", "EMIRATES COOP", "LULU"];

function extractKeyAccounts(wb: XLSX.WorkBook): KeyAccountRow[] {
  const results: KeyAccountRow[] = [];
  const seen = new Set<string>();

  // Try a dedicated KA sheet first
  const kaSheet = findSheet(wb, "Key Account", "KA ", "Key Acc");
  if (kaSheet) {
    const rows = toRows(kaSheet);
    let hdr = findHeaderRow(rows, "MANAGER", "TARGET");
    if (hdr < 0) hdr = findHeaderRow(rows, "NAME", "TARGET");
    const headerRow  = hdr >= 0 ? (rows[hdr] as unknown[]) : null;
    const cName      = headerRow ? Math.max(findCol(headerRow, "MANAGER"), findCol(headerRow, "NAME")) : 0;
    const cGroup     = headerRow ? findCol(headerRow, "GROUP") : -1;
    const cTarget    = headerRow ? Math.max(findCol(headerRow, "TARGET"), findCol(headerRow, "MONTH TARGET")) : 1;
    const cMTD       = headerRow ? Math.max(findCol(headerRow, "MTD"), findCol(headerRow, "ACTUAL")) : 2;
    const start      = hdr >= 0 ? hdr + 1 : 0;
    for (let r = start; r < rows.length; r++) {
      const row    = rows[r] as unknown[];
      const name   = str(row[cName >= 0 ? cName : 0]);
      if (!name || name.toLowerCase().includes("total")) continue;
      const target = num(row[cTarget >= 0 ? cTarget : 1]);
      const mtd    = num(row[cMTD    >= 0 ? cMTD    : 2]);
      if (target === 0 && mtd === 0) continue;
      const group  = cGroup >= 0 ? str(row[cGroup]) || name : name;
      const pct    = target > 0 ? Math.round((mtd / target) * 1000) / 10 : 0;
      if (!seen.has(name)) { seen.add(name); results.push({ manager: name, group, target: Math.round(target), mtd: Math.round(mtd), pct }); }
    }
  }

  // Scan ALL sheets for rows that look like key account managers
  if (results.length === 0) {
    for (const sname of wb.SheetNames) {
      const rows = toRows(wb.Sheets[sname]);
      for (const row of rows as unknown[][]) {
        if (!row) continue;
        const name = str(row[0]);
        if (!name) continue;
        if (KA_KEYWORDS.some(kw => name.toUpperCase().includes(kw))) {
          const target = num(row[1]);
          const mtd    = num(row[2]);
          if ((target > 0 || mtd > 0) && !seen.has(name)) {
            seen.add(name);
            results.push({ manager: name, group: str(row[3]) || name, target: Math.round(target), mtd: Math.round(mtd), pct: target > 0 ? Math.round((mtd / target) * 1000) / 10 : 0 });
          }
        }
      }
    }
  }

  return results;
}

// ── Supervisor brand split ────────────────────────────────────────────────────
function buildBrandSplit(wb: XLSX.WorkBook, supervisors: SupervisorRow[], brandData: BrandRow[]): BrandSplitRow[] {
  // Try to find Indomie per-supervisor totals by scanning the brandwise sheet
  // If not available, approximate: Indomie brands = any brand with "INDOMIE" in name
  const indomieBrands = new Set(brandData.filter(b => b.brand.toUpperCase().includes("INDOMIE")).map(b => b.brand));
  const totalIndomie  = brandData.filter(b => indomieBrands.has(b.brand)).reduce((s, b) => s + b.mtd, 0);

  // Try to look up per-supervisor indomie data from any sheet
  const splitSheet = findSheet(wb, "Supervisor Summary", "Supervisor", "Sup Summary");
  if (splitSheet) {
    const rows = toRows(splitSheet);
    // Look for a column containing "INDOMIE"
    let indomieCol = -1;
    for (let r = 0; r < Math.min(rows.length, 20) && indomieCol < 0; r++) {
      indomieCol = findCol(rows[r] as unknown[], "INDOMIE");
    }
    if (indomieCol >= 0) {
      let hdr = findHeaderRow(rows, "SUPERVISOR", "INDOMIE");
      if (hdr < 0) hdr = findHeaderRow(rows, "NAME", "INDOMIE");
      const headerRow = hdr >= 0 ? (rows[hdr] as unknown[]) : null;
      const cName   = headerRow ? Math.max(findCol(headerRow, "SUPERVISOR"), findCol(headerRow, "NAME")) : 0;
      const cTarget = headerRow ? Math.max(findCol(headerRow, "TARGET"), findCol(headerRow, "MONTH TARGET")) : 1;
      const cMTD    = headerRow ? Math.max(findCol(headerRow, "MTD"), findCol(headerRow, "TOTAL MTD")) : 2;
      const start   = hdr >= 0 ? hdr + 1 : 0;
      const result: BrandSplitRow[] = [];
      for (let r = start; r < rows.length; r++) {
        const row   = rows[r] as unknown[];
        const name  = str(row[cName >= 0 ? cName : 0]);
        if (!name || name.toLowerCase().includes("total")) continue;
        const sv    = supervisors.find(s => s.name.toUpperCase() === name.toUpperCase());
        if (!sv) continue;
        const ind   = num(row[indomieCol]);
        const other = sv.mtd - ind;
        result.push({ name, indomie: Math.round(ind), other: Math.round(Math.max(0, other)), total: sv.mtd, target: sv.target, pct: sv.pct });
      }
      if (result.length > 0) return result;
    }
  }

  // Fallback: proportional split based on known indomie share
  const indomieShare = totalIndomie > 0 && brandData.length > 0
    ? totalIndomie / brandData.reduce((s, b) => s + b.mtd, 0)
    : 0.6;

  return supervisors.map(sv => ({
    name:    sv.name,
    indomie: Math.round(sv.mtd * indomieShare),
    other:   Math.round(sv.mtd * (1 - indomieShare)),
    total:   sv.mtd,
    target:  sv.target,
    pct:     sv.pct,
  }));
}

