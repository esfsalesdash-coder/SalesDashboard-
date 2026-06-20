import { createHash } from "crypto";
import { Router, type IRouter } from "express";
import { getSheetValues, getSheetTabNames, findMonthlySummaryTab } from "../lib/googleSheets.js";

const router: IRouter = Router();

// ─── SERVER-SIDE CACHE ────────────────────────────────────────────────────────
// We cache the last successful parse so that:
//   1. Google Sheets API is called at most once per CACHE_TTL_MS window
//   2. Clients that send If-None-Match: <etag> receive a 304 when unchanged
//
// This means the dashboard only re-renders when the sheet actually changes.

const CACHE_TTL_MS = 30_000; // check for sheet changes at most every 30 s

interface ResponseCache {
  payload: string;   // serialised JSON
  etag:    string;   // SHA-256 of payload (first 16 hex chars)
  builtAt: number;   // Date.now() when cache was last populated
}

let cache: ResponseCache | null = null;

// ─── HELPERS ──────────────────────────────────────────────────────────────────

function num(v: string | undefined): number {
  if (!v) return 0;
  const s = v.trim().replace(/,/g, "").replace(/\s/g, "");
  if (s === "" || s === "-") return 0;
  // handle parentheses as negative: (197) → -197
  const neg = s.startsWith("(") && s.endsWith(")");
  const clean = neg ? s.slice(1, -1) : s;
  const n = parseFloat(clean);
  return isNaN(n) ? 0 : (neg ? -n : n);
}

function pct(mtd: number, target: number): number {
  if (target <= 0) return 0;
  return +((mtd / target) * 100).toFixed(1);
}

// ─── ROUTE ────────────────────────────────────────────────────────────────────

/**
 * GET /api/data/sales
 *
 * Parses the live Google Sheet and returns all dashboard data.
 * Reads 3 real sheet tabs:
 *   "JUNE 2026 Summary"   — sales exec rows + supervisor/manager totals
 *   "Supervisor Summary"  — brand target/MTD split + KAM data
 *   "Brandwise Performance" — brand-level data
 */
router.get("/data/sales", async (req, res) => {
  const sheetId = process.env["GOOGLE_SHEET_ID"];

  if (!sheetId) {
    res.status(503).json({
      error:
        "GOOGLE_SHEET_ID environment variable is not set. " +
        "Add it in the Replit Secrets panel (the spreadsheet ID from the sheet URL).",
    });
    return;
  }

  // ── Serve from cache when still fresh ─────────────────────────────────────
  // If we have a cached response that is younger than CACHE_TTL_MS, skip
  // hitting Google Sheets entirely. This caps Sheets API calls at once per
  // 30 s regardless of how often the frontend polls.
  if (cache && Date.now() - cache.builtAt < CACHE_TTL_MS) {
    res.setHeader("ETag", cache.etag);
    res.setHeader("Cache-Control", "no-store");
    if (req.headers["if-none-match"] === cache.etag) {
      res.status(304).end();
    } else {
      res.setHeader("Content-Type", "application/json");
      res.end(cache.payload);
    }
    return;
  }

  try {
    // Auto-discover the monthly summary tab (e.g. "JUNE 2026 Summary").
    // This makes the dashboard resilient to month rollovers without code changes.
    const allTabs = await getSheetTabNames(sheetId);
    const monthlySummaryTab = findMonthlySummaryTab(allTabs);

    const [juneSummaryRows, supervisorSummaryRows, brandwiseRows] =
      await Promise.all([
        getSheetValues(sheetId, `${monthlySummaryTab}!A1:J200`),
        getSheetValues(sheetId, "Supervisor Summary!A1:O50"),
        getSheetValues(sheetId, "Brandwise Performance!A1:I200"),
      ]);

    // ── Row 0 of JUNE 2026 Summary: report date + time gone ─────────────────
    // Row 0: ["ACHIEVEMENT VS. TARGET - June 18, 2026","","","RETAIL","19/06/2026"," TIME GONE ","63%","60%",...]
    const headerRow = juneSummaryRows[0] ?? [];
    const reportDateMatch = (headerRow[0] ?? "").match(
      /ACHIEVEMENT VS\. TARGET\s*[-–]\s*(.+)/i,
    );
    const reportDate = reportDateMatch ? reportDateMatch[1].trim() : "";
    const timeGonePctRaw = (headerRow[6] ?? "").replace("%", "").trim();
    const timeGonePct = parseFloat(timeGonePctRaw) || 0;

    // Derive daysGone / daysTotal from timeGonePct (assume 30-day month)
    const daysTotal = 30;
    const daysGone = Math.round((timeGonePct / 100) * daysTotal);

    // ── Parse JUNE 2026 Summary (data rows start at index 2) ────────────────
    // Col A=supervisor, B=exec name+ID, C=zone, D=target, E=daily, F=MTD
    // TOTAL rows: col A ends with " TOTAL" or is a known subtotal label
    // Skip: header (row 1), section divider rows, grand total (row with "ESF RETAIL")

    // Section subtotal / divider labels that are NOT real supervisors
    const SECTION_LABELS = new Set([
      "PRESELL & VANSALES SUPERVISORS",
      "PRESELL TEAM",
      "WHOLESALES",
      "OUT OF HOME",
      "VANSALES REPRESENTATIVES",
      "PRESELL & VANSALES",
    ]);

    function isSectionLabel(row: string[]): boolean {
      const a = (row[0] ?? "").trim().toUpperCase().replace(/\s+/g, " ");
      return SECTION_LABELS.has(a);
    }

    // The 4 real managers in this org (Hadi is a supervisor under Richard, not a manager)
    const KNOWN_MANAGERS = ["RICHARD", "JIHAD", "DARIO", "SARAH M.", "SARA MOEEL"];

    function isManagerTotalRow(row: string[]): boolean {
      const a = (row[0] ?? "").trim().toUpperCase();
      return KNOWN_MANAGERS.some(m => a === `${m} TOTAL`);
    }

    function isTotalRow(row: string[]): boolean {
      const a = (row[0] ?? "").trim().toUpperCase();
      return a.endsWith(" TOTAL");
    }

    // Supervisor rollup rows: col A = supervisor name, col B same as col A
    // (e.g. ["IVICA","IVICA","Z0401","2,331,976",...]  — these are intermediate
    //  single-row summaries; treat as supervisor totals, not exec data)
    function isSupervisorSelfRow(row: string[]): boolean {
      const a = (row[0] ?? "").trim().toUpperCase();
      const b = (row[1] ?? "").trim().toUpperCase();
      return a !== "" && b !== "" && a === b;
    }

    // ── Build salesExecData + supervisorData + managerData ───────────────────
    const supervisorMap = new Map<string, { target: number; mtd: number; daily: number }>();
    const managerMap = new Map<string, { target: number; mtd: number }>();
    const salesExecData: Array<{
      supervisor: string; name: string; zone: string;
      target: number; mtd: number; pct: number;
    }> = [];

    // Supervisor name carry-forward: col A can be blank for sub-rows in same group
    let currentSupervisor = "";

    for (let i = 2; i < juneSummaryRows.length; i++) {
      const row = juneSummaryRows[i];
      if (!row || row.every(c => !c.trim())) continue; // skip blank rows

      const colA = (row[0] ?? "").trim();
      const colB = (row[1] ?? "").trim();
      const colC = (row[2] ?? "").trim();
      const target = num(row[3]);
      const mtd = num(row[5]);
      const dailyVal = num(row[4]);

      // Grand total row — stop parsing execs
      if (colA.toUpperCase().startsWith("ESF RETAIL")) break;

      // Manager total row → record manager
      if (isManagerTotalRow(row)) {
        const mgName = colA.replace(/ TOTAL$/i, "").trim();
        // Normalize manager name: RICHARD TOTAL → Richard, SARA MOEEL → Sarah M.
        const normalizedMgr = mgName === "SARA MOEEL" ? "Sarah M." :
          mgName.charAt(0).toUpperCase() + mgName.slice(1).toLowerCase();
        managerMap.set(normalizedMgr, { target, mtd });
        continue;
      }

      // Supervisor-self row (e.g. IVICA/IVICA) → supervisor total
      if (isSupervisorSelfRow(row)) {
        const svName = colA.charAt(0).toUpperCase() + colA.slice(1).toLowerCase();
        const existing = supervisorMap.get(svName);
        if (!existing) {
          supervisorMap.set(svName, { target, mtd, daily: dailyVal });
        }
        currentSupervisor = svName;
        continue;
      }

      // Section label rows (PRESELL TEAM, WHOLESALES, etc.) — skip entirely
      if (isSectionLabel(row)) continue;

      // Supervisor TOTAL row → record supervisor total
      if (isTotalRow(row) && !colB) {
        // e.g. "FARES TOTAL" or "HADI TOTAL"
        const nameRaw = colA.replace(/ TOTAL$/i, "").trim();
        if (nameRaw) {
          const svName = nameRaw.charAt(0).toUpperCase() + nameRaw.slice(1).toLowerCase();
          // Only store if not a manager-level name
          if (!KNOWN_MANAGERS.includes(nameRaw.toUpperCase())) {
            supervisorMap.set(svName, { target, mtd, daily: dailyVal });
          }
        }
        continue;
      }

      // Regular exec row — col A = supervisor, col B = "ID Name" or just "Name"
      if (colA && colB) {
        // Strip leading numeric ID from name (e.g. "646 Mujahid Hussain" → "Mujahid Hussain")
        const nameClean = colB.replace(/^\d+\s+/, "").trim();
        const svName = colA.charAt(0).toUpperCase() + colA.slice(1).toLowerCase();
        currentSupervisor = svName;
        const t = target;
        const m = mtd;
        salesExecData.push({
          supervisor: svName,
          name: nameClean,
          zone: colC,
          target: t,
          mtd: m,
          pct: pct(m, t),
        });
      }
    }

    // ── Supervisor Summary: rows 2–16 → brand target/MTD split ─────────────
    // Row 0: header row 1 (noise)
    // Row 1: ["Manager","Supervisor","Indomie","Other Brands","TARGET",...,"Indomie Target","Other Brands Target","TOTAL","Indomie MTD","Other Brands MTD","MTD TOTAL","TARGET % Ach"]
    // Rows 2+: data (col A = manager, col B = supervisor — col A blank when same manager continues)
    // Last data row is "Total" — stop there

    const supervisorBrandTargetSplit: Array<{
      name: string; manager: string;
      indomie: number; other: number; total: number;
    }> = [];

    const supervisorBrandSplit: Array<{
      name: string; indomie: number; other: number; total: number; target: number; pct: number;
    }> = [];

    let currentManager = "";

    for (let i = 2; i < supervisorSummaryRows.length; i++) {
      const row = supervisorSummaryRows[i];
      if (!row || row.every(c => !c.trim())) continue;

      const mgr = (row[0] ?? "").trim();
      const sv = (row[1] ?? "").trim();

      // Stop at "Total" summary row
      if (sv.toLowerCase() === "total") break;

      if (mgr) currentManager = mgr;
      if (!sv || !currentManager) continue;

      // Supervisor Summary cols (0-indexed):
      // 0=Manager, 1=Supervisor
      // 2=Indomie committed, 3=Other committed, 4=TARGET committed
      // 6=Indomie Target, 7=Other Brands Target, 8=TOTAL target
      // 9=Indomie MTD, 10=Other Brands MTD, 11=MTD TOTAL, 12=TARGET % Ach

      const indomieTarget = num(row[6]);
      const otherTarget   = num(row[7]);
      const total         = num(row[8]) || (indomieTarget + otherTarget);
      const indomie_mtd   = num(row[9]);
      const other_mtd     = num(row[10]);
      const mtdTotal      = num(row[11]) || (indomie_mtd + other_mtd);
      const svTarget      = num(row[4]) || total;

      // Normalize supervisor name
      const svNorm = sv === "E-COMMERCE" ? "E-Com" :
        sv === "Pharma / Out of Home" ? "OOH/Dario" :
        sv.charAt(0).toUpperCase() + sv.slice(1).toLowerCase();

      // Normalize manager name
      const mgrNorm = currentManager === "Sarah M." ? "Sarah M." : currentManager;

      supervisorBrandTargetSplit.push({
        name:    svNorm,
        manager: mgrNorm,
        indomie: indomieTarget,
        other:   otherTarget,
        total,
      });

      supervisorBrandSplit.push({
        name:    svNorm,
        indomie: indomie_mtd,
        other:   other_mtd,
        total:   mtdTotal,
        target:  svTarget,
        pct:     pct(mtdTotal, svTarget),
      });
    }

    // De-duplicate both split arrays by supervisor name, keeping the LAST occurrence.
    // Reza appears under both Jihad and Dario in the sheet; the last entry (Dario)
    // is the canonical one per the org structure.
    {
      const btsMap = new Map<string, (typeof supervisorBrandTargetSplit)[0]>();
      for (const e of supervisorBrandTargetSplit) btsMap.set(e.name, e);
      supervisorBrandTargetSplit.length = 0;
      for (const e of btsMap.values()) supervisorBrandTargetSplit.push(e);

      const bsMap = new Map<string, (typeof supervisorBrandSplit)[0]>();
      for (const e of supervisorBrandSplit) bsMap.set(e.name, e);
      supervisorBrandSplit.length = 0;
      for (const e of bsMap.values()) supervisorBrandSplit.push(e);
    }

    // ── KAM data from Supervisor Summary (rows after the "Total" row) ────────
    // Structure: header row "KEY ACCOUNTS | CUSTOMER GROUPS | ... | Indomie Target | Other Brands Target | TARGET | Indomie MTD | Other Brands MTD | MTD Ach | % Ach"
    // Data rows: KAE name | group | ... | indomie_target | other_target | target | indomie_mtd | other_mtd | mtd | pct
    // KAM TOTAL rows: "Deepshika | TOTAL | ..."

    const keyAccountsData: Array<{
      kam: string; manager: string; group: string;
      target: number; mtd: number; pct: number;
      indomie_target: number; other_target: number;
      indomie_mtd: number; other_mtd: number;
    }> = [];

    let inKamSection = false;
    let currentKam = "";

    for (let i = 0; i < supervisorSummaryRows.length; i++) {
      const row = supervisorSummaryRows[i];
      if (!row || row.every(c => !c.trim())) continue;

      const colA = (row[0] ?? "").trim();
      const colB = (row[1] ?? "").trim();

      // Detect start of KAM section header rows
      if (colA === "KEY ACCOUNTS" && colB === "CUSTOMER GROUPS") {
        inKamSection = true;
        continue;
      }

      if (!inKamSection) continue;

      // Skip blank spacer rows
      if (!colA && !colB) continue;

      // KAM total rows: colA is a name, colB is "TOTAL" (e.g. "Deepshika TOTAL" or "RINU TOTAL")
      if (colB.toUpperCase() === "TOTAL" || colA.toUpperCase().includes("TOTAL")) {
        // This is a subtotal row — skip it, we compute kamData from keyAccountsData
        continue;
      }

      // Skip rows that look like channel/zone header rows (col D/E = CHANNEL/VANS etc.)
      const colD = (row[3] ?? "").trim().toUpperCase();
      const colG = (row[6] ?? "").trim().toUpperCase();
      if (colD === "CHANNEL" || colG === "ZONE MANAGER") continue;
      if (colA.toUpperCase() === "VANS" || colA.toUpperCase() === "PRESELL" || colA.toUpperCase() === "B-CLASS AIN") continue;

      // KAE data row: col A = KAE name, col B = group
      // cols: 0=KAE, 1=group, ..., 6=Indomie Target, 7=Other Brands Target, 8=TARGET, 9=Indomie MTD, 10=Other Brands MTD, 11=MTD Ach
      const indomie_target = num(row[6]);
      const other_target   = num(row[7]);
      const target         = num(row[8]) || (indomie_target + other_target);
      const indomie_mtd    = num(row[9]);
      const other_mtd      = num(row[10]);
      const mtd            = num(row[11]) || (indomie_mtd + other_mtd);

      // If target and mtd are both 0, skip noise rows
      if (target === 0 && mtd === 0 && !colB) continue;

      // Track KAM — we have sections with a named KAE as the "manager" under a KAM
      // Deepshika's KAEs: Racha/Zidan, Manju, Afroze
      // Rinu's KAEs: Rinu, Rani
      const DEEPSHIKA_KAES = ["RACHA /ZIDAN", "RACHA/ZIDAN", "MANJU", "AFROZE"];
      const RINU_KAES = ["RINU", "RANI"];

      const kaeUpper = colA.toUpperCase();
      if (DEEPSHIKA_KAES.some(k => kaeUpper.includes(k.split("/")[0]!))) {
        currentKam = "Deepshikha";
      } else if (RINU_KAES.some(k => kaeUpper === k)) {
        currentKam = "Rinu";
      } else if (/^sara[h]?\s+(m\.|moeel)$/i.test(colA)) {
        // Sara M. / Sarah M. / Sara Moeel / Sarah Moeel = manager, not a KAM — skip
        continue;
      }

      if (!currentKam || !colA) continue;
      if (target === 0 && mtd === 0) continue;

      // Normalize KAE manager name
      const kaeMgr = colA === "Racha /Zidan" ? "Racha/Zidan" : colA;

      keyAccountsData.push({
        kam:            currentKam,
        manager:        kaeMgr,
        group:          colB,
        target,
        mtd,
        pct:            pct(mtd, target),
        indomie_target,
        other_target,
        indomie_mtd,
        other_mtd,
      });
    }

    // ── KAM summaries (derived) ──────────────────────────────────────────────
    const kamMap = new Map<string, {
      target: number; mtd: number;
      indomie_target: number; other_target: number;
      indomie_mtd: number; other_mtd: number;
    }>();
    for (const ka of keyAccountsData) {
      const cur = kamMap.get(ka.kam) ?? {
        target: 0, mtd: 0,
        indomie_target: 0, other_target: 0,
        indomie_mtd: 0, other_mtd: 0,
      };
      kamMap.set(ka.kam, {
        target:         cur.target         + ka.target,
        mtd:            cur.mtd            + ka.mtd,
        indomie_target: cur.indomie_target + ka.indomie_target,
        other_target:   cur.other_target   + ka.other_target,
        indomie_mtd:    cur.indomie_mtd    + ka.indomie_mtd,
        other_mtd:      cur.other_mtd      + ka.other_mtd,
      });
    }
    const kamData = [...kamMap.entries()].map(([name, v]) => ({
      name,
      ...v,
      pct: pct(v.mtd, v.target),
    }));

    // ── Build final supervisorData array ─────────────────────────────────────
    // Use the Supervisor Summary tab as the canonical source — it has the complete
    // list: ATEIA/ASHLEY, Hadi, Naushad, Fares, Tehsin, Reza, Latheef, Ivica,
    // Sajith, Affan, Hani, E-Com (E-COMMERCE, Sarah M.'s supervisor).
    // OOH/Dario is a channel label, not a real supervisor — exclude it.
    //
    // Reza appears under BOTH Jihad and Dario in the sheet (real duplication);
    // de-duplicate by keeping only the first occurrence by supervisor name.
    const PSEUDO_SUPERVISORS = new Set(["OOH/Dario"]);
    const supervisorData = supervisorBrandSplit
      .filter(sv => !PSEUDO_SUPERVISORS.has(sv.name))
      .map(sv => ({
        name:   sv.name,
        target: sv.target,
        mtd:    sv.total,
        pct:    sv.pct,
        daily:  0,
      }));

    // ── Build managerData ────────────────────────────────────────────────────
    // The Supervisor Summary tab's manager column is the source of truth for who
    // reports to whom.  Build manager totals by aggregating supervisorBrandSplit
    // (MTD) and supervisorBrandTargetSplit (target) for each unique manager.
    //
    // supervisorBrandTargetSplit is already de-duplicated (last occurrence wins,
    // so Reza maps to Dario — his correct manager per the org structure).
    const derivedManagerMap = new Map<string, { target: number; mtd: number }>();

    for (const bs of supervisorBrandTargetSplit) {
      const mgrRaw = bs.manager;
      if (!mgrRaw) continue;

      const cur = derivedManagerMap.get(mgrRaw) ?? { target: 0, mtd: 0 };
      const bsMtd = supervisorBrandSplit.find(s => s.name === bs.name);
      derivedManagerMap.set(mgrRaw, {
        target: cur.target + bs.total,
        mtd:    cur.mtd    + (bsMtd?.total ?? 0),
      });
    }

    // managerMap (from JUNE 2026 Summary TOTAL rows) is intentionally NOT used
    // to override derivedManagerMap. The "RICHARD TOTAL" row in that sheet only
    // captures ATEIA/ASHLEY's portion (16.4M), not Richard's full team total
    // (which includes Hadi's 5.7M). The Supervisor Summary derivation is correct.

    const managerData = [...derivedManagerMap.entries()].map(([name, v]) => ({
      name,
      target: v.target,
      mtd:    v.mtd,
      pct:    pct(v.mtd, v.target),
    }));

    // ── Overall KPIs ─────────────────────────────────────────────────────────
    // Use grand total from last row of JUNE 2026 Summary
    const grandRow = juneSummaryRows.find(r =>
      (r[0] ?? "").toUpperCase().startsWith("ESF RETAIL"),
    );
    const totalTarget    = grandRow ? num(grandRow[3]) : managerData.reduce((s, d) => s + d.target, 0);
    const totalMTD       = grandRow ? num(grandRow[5]) : managerData.reduce((s, d) => s + d.mtd, 0);
    const achievementPct = +pct(totalMTD, totalTarget).toFixed(2);
    const overallKPIs    = { totalTarget, totalMTD, achievementPct };

    // ── Brandwise Performance ─────────────────────────────────────────────────
    // Row 4 = header: ["Supplier","Brand","ESF RETAIL BRAND TARGET","ESF RETAIL ACHIEVEMENT...","SV COMMITTED","SV ACHIEVEMENT","% ACHIEVEMENT",...]
    // Data rows from index 5: col A=supplier, B=brand, C=ESF target, F=SV achievement (MTD)
    const brandData: Array<{
      supplier: string; brand: string;
      target: number; mtd: number; pct: number | null;
    }> = [];

    for (let i = 5; i < brandwiseRows.length; i++) {
      const row = brandwiseRows[i];
      if (!row || row.every(c => !c.trim())) continue;

      const supplier = (row[0] ?? "").trim();
      const brand    = (row[1] ?? "").trim();
      if (!supplier || !brand || supplier.toUpperCase() === "MISSING BRAND") continue;

      const target = num(row[2]);   // col C = ESF RETAIL BRAND TARGET
      const mtd    = num(row[5]);   // col F = SV ACHIEVEMENT (actual MTD sales)

      brandData.push({
        supplier,
        brand,
        target,
        mtd,
        pct: target > 0 ? pct(mtd, target) : null,
      });
    }

    req.log.info({ sheetId, supervisors: supervisorData.length, brands: brandData.length }, "Sales data fetched");

    const payload = JSON.stringify({
      reportDate,
      timeGonePct,
      daysGone,
      daysTotal,
      overallKPIs,
      supervisorData,
      salesExecData,
      managerData,
      supervisorBrandTargetSplit,
      supervisorBrandSplit,
      keyAccountsData,
      kamData,
      brandData,
    });

    const etag = `"${createHash("sha256").update(payload).digest("hex").slice(0, 16)}"`;
    cache = { payload, etag, builtAt: Date.now() };

    res.setHeader("ETag", etag);
    res.setHeader("Cache-Control", "no-store");

    if (req.headers["if-none-match"] === etag) {
      res.status(304).end();
    } else {
      res.setHeader("Content-Type", "application/json");
      res.end(payload);
    }
  } catch (err) {
    req.log.error({ err }, "Failed to fetch sales data from Google Sheets");
    const message = err instanceof Error ? err.message : "Unknown error";
    res.status(502).json({
      error: `Could not load data from Google Sheets: ${message}`,
    });
  }
});

export default router;
