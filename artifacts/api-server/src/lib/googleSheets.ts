/**
 * Google Sheets client — uses the Replit connectors-sdk proxy.
 * Authentication and token refresh are handled automatically by the SDK.
 *
 * The proxy routes requests through:
 *   https://sheets.googleapis.com/v4/spreadsheets/...
 */

import { ReplitConnectors } from "@replit/connectors-sdk";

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
