import { Router, type IRouter } from "express";
import { ReplitConnectors } from "@replit/connectors-sdk";

const router: IRouter = Router();

router.get("/data/sheets-info", async (req, res) => {
  const sheetId = process.env["GOOGLE_SHEET_ID"];
  if (!sheetId) {
    res.status(503).json({ error: "GOOGLE_SHEET_ID not set" });
    return;
  }
  try {
    const connectors = new ReplitConnectors();
    const r = await connectors.proxy(
      "google-sheet",
      `/v4/spreadsheets/${encodeURIComponent(sheetId)}?fields=sheets.properties`,
      { method: "GET" },
    );
    const data = await r.json() as { sheets?: Array<{ properties: { title: string; sheetId: number } }> };
    const tabs = data.sheets?.map(s => s.properties.title) ?? [];
    res.json({ tabs });
  } catch (err) {
    res.status(500).json({ error: String(err) });
  }
});

// Preview first N rows of any tab
router.get("/data/sheet-preview", async (req, res) => {
  const sheetId = process.env["GOOGLE_SHEET_ID"];
  const tab = req.query["tab"] as string | undefined;
  const rows = parseInt(req.query["rows"] as string ?? "5", 10);
  if (!sheetId || !tab) {
    res.status(400).json({ error: "sheetId and tab required" });
    return;
  }
  try {
    const connectors = new ReplitConnectors();
    const range = `${encodeURIComponent(tab)}!A1:Z${rows}`;
    const r = await connectors.proxy(
      "google-sheet",
      `/v4/spreadsheets/${encodeURIComponent(sheetId)}/values/${range}`,
      { method: "GET" },
    );
    const data = await r.json() as { values?: string[][] };
    res.json({ tab, rows: data.values ?? [] });
  } catch (err) {
    res.status(500).json({ error: String(err) });
  }
});

export default router;
