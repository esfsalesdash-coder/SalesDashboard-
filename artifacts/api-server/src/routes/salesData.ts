import { Router, type IRouter } from "express";
import { getSheetValues } from "../lib/googleSheets.js";

const router: IRouter = Router();

// ─── HELPERS ──────────────────────────────────────────────────────────────────

function num(v: string | undefined): number {
  if (!v || v.trim() === "" || v.trim() === "-") return 0;
  return parseFloat(v.replace(/,/g, "")) || 0;
}

function pct(mtd: number, target: number): number {
  if (target <= 0) return 0;
  return +((mtd / target) * 100).toFixed(1);
}

/** Rows → array of objects keyed by the header row (row 0). */
function toObjects(rows: string[][]): Record<string, string>[] {
  if (rows.length < 2) return [];
  const headers = rows[0].map(h => h.trim().toLowerCase());
  return rows.slice(1).filter(r => r.some(c => c.trim() !== "")).map(r => {
    const obj: Record<string, string> = {};
    headers.forEach((h, i) => { obj[h] = r[i]?.trim() ?? ""; });
    return obj;
  });
}

// ─── ROUTE ────────────────────────────────────────────────────────────────────

/**
 * GET /api/data/sales
 *
 * Returns all dashboard data parsed from the connected Google Sheet.
 * Requires env vars:
 *   GOOGLE_SHEET_ID              — the spreadsheet ID
 *   GOOGLE_SHEETS_CONNECTION_ID  — the Replit connector connection ID
 *
 * Expected sheet tabs (all have headers in row 1):
 *   Config       — key | value  (reportDate, daysGone, daysTotal)
 *   Supervisors  — name | manager | target | mtd | daily
 *   SalesExec    — supervisor | name | zone | target | mtd
 *   Managers     — name | target | mtd
 *   BrandTargets — name | manager | indomie | other | total
 *   BrandMTD     — name | indomie | other | total | target
 *   KeyAccounts  — kam | manager | group | target | mtd | indomie_target | other_target | indomie_mtd | other_mtd
 *   Brands       — supplier | brand | target | mtd
 */
router.get("/data/sales", async (req, res) => {
  const sheetId      = process.env["GOOGLE_SHEET_ID"];
  const connectionId = process.env["GOOGLE_SHEETS_CONNECTION_ID"];

  if (!sheetId) {
    res.status(503).json({
      error: "GOOGLE_SHEET_ID environment variable is not set. " +
        "Add it in the Replit Secrets panel (the spreadsheet ID from the sheet URL).",
    });
    return;
  }
  if (!connectionId) {
    res.status(503).json({
      error: "GOOGLE_SHEETS_CONNECTION_ID environment variable is not set. " +
        "Complete the Google Sheets OAuth setup in the Replit integration panel.",
    });
    return;
  }

  try {
    const fetch = (tab: string) => getSheetValues(sheetId, tab, connectionId);

    const [
      configRows,
      supervisorRows,
      salesExecRows,
      managerRows,
      brandTargetRows,
      brandMtdRows,
      keyAccountRows,
      brandRows,
    ] = await Promise.all([
      fetch("Config"),
      fetch("Supervisors"),
      fetch("SalesExec"),
      fetch("Managers"),
      fetch("BrandTargets"),
      fetch("BrandMTD"),
      fetch("KeyAccounts"),
      fetch("Brands"),
    ]);

    // ── Config ──────────────────────────────────────────────────────────────
    const configMap: Record<string, string> = {};
    for (const row of configRows) {
      if (row.length >= 2) configMap[row[0].trim().toLowerCase()] = row[1].trim();
    }
    const reportDate = configMap["reportdate"] ?? "";
    const daysGone   = num(configMap["daysgone"]);
    const daysTotal  = num(configMap["daystotal"]) || 30;

    // ── Supervisors ─────────────────────────────────────────────────────────
    const supervisorData = toObjects(supervisorRows).map(r => ({
      name:   r["name"],
      target: num(r["target"]),
      mtd:    num(r["mtd"]),
      pct:    pct(num(r["mtd"]), num(r["target"])),
      daily:  num(r["daily"]),
    }));

    // ── Sales Executives ────────────────────────────────────────────────────
    const salesExecData = toObjects(salesExecRows).map(r => {
      const t = num(r["target"]);
      const m = num(r["mtd"]);
      return {
        supervisor: r["supervisor"],
        name:       r["name"],
        zone:       r["zone"],
        target:     t,
        mtd:        m,
        pct:        pct(m, t),
      };
    });

    // ── Managers ────────────────────────────────────────────────────────────
    const managerData = toObjects(managerRows).map(r => {
      const t = num(r["target"]);
      const m = num(r["mtd"]);
      return { name: r["name"], target: t, mtd: m, pct: pct(m, t) };
    });

    // ── Overall KPIs ────────────────────────────────────────────────────────
    const totalTarget    = managerData.reduce((s, d) => s + d.target, 0);
    const totalMTD       = managerData.reduce((s, d) => s + d.mtd, 0);
    const achievementPct = +pct(totalMTD, totalTarget).toFixed(2);
    const timeGonePct    = daysTotal > 0 ? +((daysGone / daysTotal) * 100).toFixed(1) : 0;

    const overallKPIs = { totalTarget, totalMTD, achievementPct };

    // ── Brand Targets (supervisor → indomie/other target split) ─────────────
    const supervisorBrandTargetSplit = toObjects(brandTargetRows).map(r => ({
      name:    r["name"],
      manager: r["manager"],
      indomie: num(r["indomie"]),
      other:   num(r["other"]),
      total:   num(r["total"]) || (num(r["indomie"]) + num(r["other"])),
    }));

    // ── Brand MTD (supervisor → indomie/other MTD split) ───────────────────
    const supervisorBrandSplit = toObjects(brandMtdRows).map(r => {
      const indomie = num(r["indomie"]);
      const other   = num(r["other"]);
      const total   = num(r["total"]) || (indomie + other);
      const target  = num(r["target"]);
      return {
        name:   r["name"],
        indomie,
        other,
        total,
        target,
        pct:    pct(total, target),
      };
    });

    // ── Key Accounts ────────────────────────────────────────────────────────
    const keyAccountsData = toObjects(keyAccountRows).map(r => {
      const t = num(r["target"]);
      const m = num(r["mtd"]);
      return {
        kam:            r["kam"],
        manager:        r["manager"],
        group:          r["group"],
        target:         t,
        mtd:            m,
        pct:            pct(m, t),
        indomie_target: num(r["indomie_target"]),
        other_target:   num(r["other_target"]),
        indomie_mtd:    num(r["indomie_mtd"]),
        other_mtd:      num(r["other_mtd"]),
      };
    });

    // ── KAM summaries (derived from keyAccountsData) ────────────────────────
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

    // ── Brands ──────────────────────────────────────────────────────────────
    const brandData = toObjects(brandRows).map(r => {
      const t = num(r["target"]);
      const m = num(r["mtd"]);
      return {
        supplier: r["supplier"],
        brand:    r["brand"],
        target:   t,
        mtd:      m,
        pct:      t > 0 ? pct(m, t) : null,
      };
    });

    req.log.info({ sheetId }, "Sales data fetched successfully");

    res.json({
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
  } catch (err) {
    req.log.error({ err }, "Failed to fetch sales data from Google Sheets");
    const message = err instanceof Error ? err.message : "Unknown error";
    res.status(502).json({
      error: `Could not load data from Google Sheets: ${message}`,
    });
  }
});

export default router;
