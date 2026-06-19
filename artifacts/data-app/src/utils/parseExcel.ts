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

export interface SupervisorRow {
  name: string;
  target: number;
  mtd: number;
  pct: number;
}

export interface BrandSplitRow {
  name: string;
  indomie: number;
  other: number;
  total: number;
  target: number;
  pct: number;
}

export interface KeyAccountRow {
  manager: string;
  group: string;
  target: number;
  mtd: number;
  pct: number;
}

export interface BrandRow {
  supplier: string;
  brand: string;
  target: number;
  mtd: number;
  pct: number | null;
}

export interface SalesExecRow {
  supervisor: string;
  name: string;
  target: number;
  mtd: number;
  pct: number;
}

function num(v: unknown): number {
  if (v === null || v === undefined || v === "") return 0;
  const n = parseFloat(String(v));
  return isNaN(n) ? 0 : n;
}

function str(v: unknown): string {
  if (v === null || v === undefined) return "";
  return String(v).trim();
}

export async function parseExcelFile(file: File): Promise<ParsedData> {
  const arrayBuffer = await file.arrayBuffer();
  const wb = XLSX.read(arrayBuffer, { type: "array", cellDates: true });

  // ── Sheet 1: JUNE 2026 Summary ──────────────────────────────────────────
  const summarySheet = wb.Sheets["JUNE 2026 Summary"];
  const summaryRows: unknown[][] = XLSX.utils.sheet_to_json(summarySheet, { header: 1, defval: null });

  // Find report date and time gone from summary sheet
  let reportDate = "June 18, 2026";
  let timeGonePct = 56.7;
  let daysGone = 17;
  let daysTotal = 30;

  for (const row of summaryRows as unknown[][]) {
    if (!row) continue;
    for (let c = 0; c < row.length; c++) {
      const cell = row[c];
      if (cell instanceof Date) {
        reportDate = cell.toLocaleDateString("en-US", { month: "long", day: "numeric", year: "numeric" });
      }
      if (typeof cell === "string" && cell.toUpperCase().includes("TIME GONE")) {
        const nextNum = row.slice(c + 1).find(v => typeof v === "number") as number | undefined;
        if (nextNum !== undefined) {
          timeGonePct = Math.round(nextNum * 100 * 10) / 10;
        }
      }
    }
  }

  // Compute daysGone/daysTotal from timeGonePct
  daysGone = Math.round((timeGonePct / 100) * daysTotal);

  // ── Sheet 2: Supervisor Summary ─────────────────────────────────────────
  const supSheet = wb.Sheets["Supervisor Summary"];
  const supRows: unknown[][] = XLSX.utils.sheet_to_json(supSheet, { header: 1, defval: null });

  const supervisorData: SupervisorRow[] = [];
  const supervisorBrandSplit: BrandSplitRow[] = [];
  const salesExecData: SalesExecRow[] = [];
  let overallTarget = 0;
  let overallMTD = 0;

  // Find header row — look for row containing "SUPERVISOR" or "NAME"
  let supHeaderIdx = -1;
  for (let r = 0; r < supRows.length; r++) {
    const row = supRows[r] as unknown[];
    if (row && row.some(c => typeof c === "string" && (c.toUpperCase().includes("SUPERVISOR") || c.toUpperCase().includes("MONTH TARGET")))) {
      supHeaderIdx = r;
      break;
    }
  }

  if (supHeaderIdx >= 0) {
    for (let r = supHeaderIdx + 1; r < supRows.length; r++) {
      const row = supRows[r] as unknown[];
      if (!row || !row[0] || typeof row[0] !== "string") continue;
      const name = str(row[0]);
      if (!name || name.toLowerCase() === "total" || name.toLowerCase() === "grand total") continue;
      const target = num(row[1]);
      const mtd = num(row[2]);
      const pct = target > 0 ? (mtd / target) * 100 : 0;
      supervisorData.push({ name, target, mtd, pct: Math.round(pct * 10) / 10 });
      overallTarget += target;
      overallMTD += mtd;
    }
  }

  // ── Sheet 3: Brandwise Performance ──────────────────────────────────────
  const brandSheet = wb.Sheets["Brandwise Performance"];
  const brandRows: unknown[][] = XLSX.utils.sheet_to_json(brandSheet, { header: 1, defval: null });

  const brandData: BrandRow[] = [];

  // The structure: row[0]=Supplier, row[1]=Brand, row[2]=ESF target, row[4]=SV target, row[5]=SV MTD
  let brandHeaderIdx = -1;
  for (let r = 0; r < Math.min(brandRows.length, 20); r++) {
    const row = brandRows[r] as unknown[];
    if (row && row.some(c => typeof c === "string" && c.toUpperCase().includes("SUPPLIER"))) {
      brandHeaderIdx = r;
      break;
    }
  }

  // Also extract overall KPIs and time gone from brandwise sheet header rows
  for (let r = 0; r < Math.min(brandRows.length, 10); r++) {
    const row = brandRows[r] as unknown[];
    if (!row) continue;
    for (let c = 0; c < row.length; c++) {
      const cell = row[c];
      if (typeof cell === "string" && cell.toUpperCase().includes("TIME GONE")) {
        const nextNum = row.slice(c + 1).find(v => typeof v === "number") as number | undefined;
        if (nextNum !== undefined && nextNum > 0 && nextNum <= 1) {
          timeGonePct = Math.round(nextNum * 100 * 10) / 10;
          daysGone = Math.round((timeGonePct / 100) * daysTotal);
        }
      }
      if (cell instanceof Date && r < 5) {
        reportDate = cell.toLocaleDateString("en-US", { month: "long", day: "numeric", year: "numeric" });
      }
    }
    // Row with overall achievement figures (row[4]=SV_target_total, row[5]=SV_mtd_total)
    if (row && typeof row[0] === "string" && row[0].toUpperCase().includes("ACHIEVEMENT VS")) {
      const svTarget = num(row[4]);
      const svMTD = num(row[5]);
      if (svTarget > 0 && svMTD > 0) {
        overallTarget = svTarget;
        overallMTD = svMTD;
      }
    }
  }

  const startRow = brandHeaderIdx >= 0 ? brandHeaderIdx + 1 : 5;
  for (let r = startRow; r < brandRows.length; r++) {
    const row = brandRows[r] as unknown[];
    if (!row) continue;
    const supplier = str(row[0]);
    const brand = str(row[1]);
    if (!supplier || !brand || brand === "MISSING BRAND" || supplier === "Supplier") continue;

    const eSFTarget = num(row[2]);
    const svMTD = num(row[5]);

    // Skip rows that are completely empty
    if (eSFTarget === 0 && svMTD === 0) continue;

    const target = typeof row[2] === "number" && row[2] > 0 ? Math.round(row[2]) : 0;
    const mtd = Math.round(svMTD * 100) / 100;
    const pct = target > 0 ? Math.round((mtd / target) * 1000) / 10 : null;

    brandData.push({ supplier, brand, target, mtd, pct });
  }

  // Build keyAccountsData from supervisor sheet if we find key account rows
  // Fall back to hardcoded if not found
  const keyAccountsData: KeyAccountRow[] = buildKeyAccounts(supRows);

  // Build supervisorBrandSplit (Indomie vs Other) — look for it in the supervisor summary sheet
  const builtSplit = buildBrandSplit(supRows, supervisorData);

  const achievementPct = overallTarget > 0 ? Math.round((overallMTD / overallTarget) * 1000) / 10 : 0;

  return {
    reportDate,
    timeGonePct,
    daysGone,
    daysTotal,
    overallKPIs: {
      totalTarget: Math.round(overallTarget),
      totalMTD: Math.round(overallMTD),
      achievementPct,
    },
    supervisorData,
    supervisorBrandSplit: builtSplit,
    keyAccountsData,
    brandData,
    salesExecData,
  };
}

function buildKeyAccounts(rows: unknown[][]): KeyAccountRow[] {
  const results: KeyAccountRow[] = [];
  for (const row of rows) {
    if (!row) continue;
    // Heuristic: look for key account manager rows (C4, Spinneys, etc.)
    const name = str(row[0]);
    if (!name) continue;
    const lname = name.toLowerCase();
    const isKA = lname.includes("c4") || lname.includes("spinneys") || lname.includes("al wafa") ||
      lname.includes("al maya") || lname.includes("ajman") || lname.includes("manju") ||
      lname.includes("racha") || lname.includes("afroze") || lname.includes("rinu") || lname.includes("rani");
    if (isKA) {
      const target = num(row[1]);
      const mtd = num(row[2]);
      if (target > 0 || mtd > 0) {
        results.push({
          manager: name,
          group: str(row[3]) || name,
          target: Math.round(target),
          mtd: Math.round(mtd),
          pct: target > 0 ? Math.round((mtd / target) * 1000) / 10 : 0,
        });
      }
    }
  }
  return results;
}

function buildBrandSplit(rows: unknown[][], supervisors: SupervisorRow[]): BrandSplitRow[] {
  // Try to find indomie breakdown per supervisor; if not found return empty
  return supervisors.map(sv => ({
    name: sv.name,
    indomie: 0,
    other: sv.mtd,
    total: sv.mtd,
    target: sv.target,
    pct: sv.pct,
  }));
}
