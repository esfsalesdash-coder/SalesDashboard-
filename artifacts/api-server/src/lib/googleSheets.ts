/**
 * Google Sheets client — dual-mode:
 *  • On Replit (REPL_ID is set): routes through the Replit connectors-sdk proxy (OAuth auto-managed)
 *  • Standalone / Hostinger: calls the Sheets REST API directly using GOOGLE_API_KEY
 */

async function sheetsRequest(path: string): Promise<Response> {
  if (process.env["REPL_ID"]) {
    const { ReplitConnectors } = await import("@replit/connectors-sdk");
    const connectors = new ReplitConnectors();
    return connectors.proxy("google-sheet", path, { method: "GET" }) as Promise<Response>;
  }

  const apiKey = process.env["GOOGLE_API_KEY"];
  if (!apiKey) {
    throw new Error(
      "GOOGLE_API_KEY environment variable is required when running outside Replit. " +
        "Set it to a Google Cloud API key with the Sheets API enabled.",
    );
  }
  const sep = path.includes("?") ? "&" : "?";
  const url = `https://sheets.googleapis.com${path}${sep}key=${encodeURIComponent(apiKey)}`;
  return fetch(url);
}

/**
 * Return all tab names in a spreadsheet.
 */
export async function getSheetTabNames(spreadsheetId: string): Promise<string[]> {
  const path =
    `/v4/spreadsheets/${encodeURIComponent(spreadsheetId)}` +
    `?fields=sheets.properties.title`;
  const res = await sheetsRequest(path);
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
  return candidates[candidates.length - 1]!;
}

/**
 * Fetch all values for a named range/sheet from a Google Spreadsheet.
 * Returns rows × columns as a 2-D string array.
 */
export async function getSheetValues(
  spreadsheetId: string,
  range: string,
): Promise<string[][]> {
  const path =
    `/v4/spreadsheets/${encodeURIComponent(spreadsheetId)}` +
    `/values/${encodeURIComponent(range)}`;

  const res = await sheetsRequest(path);

  if (!res.ok) {
    const body = await res.text();
    throw new Error(`Google Sheets API error (${res.status}): ${body}`);
  }

  const data = (await res.json()) as { values?: string[][] };
  return data.values ?? [];
}
