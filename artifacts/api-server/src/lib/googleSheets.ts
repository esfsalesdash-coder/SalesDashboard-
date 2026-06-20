/**
 * Google Sheets client — uses the Replit connectors-sdk proxy.
 * Authentication and token refresh are handled automatically by the SDK.
 *
 * The proxy routes requests through:
 *   https://sheets.googleapis.com/v4/spreadsheets/...
 */

import { ReplitConnectors } from "@replit/connectors-sdk";

/**
 * Return all tab names in a spreadsheet.
 */
export async function getSheetTabNames(spreadsheetId: string): Promise<string[]> {
  const connectors = new ReplitConnectors();
  const path =
    `/v4/spreadsheets/${encodeURIComponent(spreadsheetId)}` +
    `?fields=sheets.properties.title`;
  const res = await connectors.proxy("google-sheet", path, { method: "GET" });
  if (!res.ok) {
    const body = await res.text();
    throw new Error(`Google Sheets API error (${res.status}): ${body}`);
  }
  const data = (await res.json()) as {
    sheets?: Array<{ properties: { title: string } }>;
  };
  return data.sheets?.map(s => s.properties.title) ?? [];
}

/**
 * Find the monthly achievement-summary tab (e.g. "JUNE 2026 Summary").
 * Looks for a tab whose name ends with "Summary" but is NOT one of the fixed
 * structural tabs. Throws if none is found.
 */
export function findMonthlySummaryTab(tabs: string[]): string {
  const FIXED_TABS = new Set([
    "Supervisor Summary",
    "Brandwise Performance",
    "Brand Targets",
    "Zone Target",
    "Mapping",
    "Sheet1",
    "Calendar",
    "Sales Data Dump",
  ]);
  const candidates = tabs.filter(
    t => t.toLowerCase().endsWith("summary") && !FIXED_TABS.has(t),
  );
  if (candidates.length === 0) {
    throw new Error(
      `No monthly summary tab found. Expected a tab ending in "Summary" ` +
      `(e.g. "JUNE 2026 Summary"). Available tabs: ${tabs.join(", ")}`,
    );
  }
  // If multiple candidates, prefer the last one (most recent)
  return candidates[candidates.length - 1]!;
}

/**
 * Fetch all values for a named range/sheet from a Google Spreadsheet.
 * Returns rows × columns as a 2-D string array.
 *
 * @param spreadsheetId  The Sheets spreadsheet ID from the URL.
 * @param range          A1 notation, e.g. "Supervisors" or "Config!A1:B20".
 */
export async function getSheetValues(
  spreadsheetId: string,
  range: string,
): Promise<string[][]> {
  const connectors = new ReplitConnectors();

  const path =
    `/v4/spreadsheets/${encodeURIComponent(spreadsheetId)}` +
    `/values/${encodeURIComponent(range)}`;

  const res = await connectors.proxy("google-sheet", path, { method: "GET" });

  if (!res.ok) {
    const body = await res.text();
    throw new Error(`Google Sheets API error (${res.status}): ${body}`);
  }

  const data = (await res.json()) as { values?: string[][] };
  return data.values ?? [];
}
