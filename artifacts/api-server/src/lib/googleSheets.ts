/**
 * Google Sheets client — powered by the Replit Google Sheets connector.
 *
 * After the user completes OAuth, this file is updated with the real
 * connector snippet (getUncachableGoogleSheetClient).  Until then every
 * call throws so the error surfaces clearly in the dashboard.
 *
 * SETUP STEPS (one-time):
 *   1. Connect your Google account via the Replit integration panel.
 *   2. Set the GOOGLE_SHEET_ID environment variable to your spreadsheet ID
 *      (the long string in the URL: docs.google.com/spreadsheets/d/<ID>/edit).
 */

// ─── TOKEN HELPER ────────────────────────────────────────────────────────────
// Reads a fresh access token from the Replit connector proxy.
// Never cache this — tokens expire.
async function getAccessToken(connectionId: string): Promise<string> {
  const hostname = process.env["REPLIT_CONNECTORS_HOSTNAME"];
  const identity = process.env["REPL_IDENTITY"];
  const renewal  = process.env["WEB_REPL_RENEWAL"];

  if (!hostname || !identity) {
    throw new Error(
      "REPLIT_CONNECTORS_HOSTNAME / REPL_IDENTITY are not set. " +
        "This app must run inside a Replit environment.",
    );
  }

  const res = await fetch(
    `https://${hostname}/api/v2/connection/${connectionId}/token`,
    {
      headers: {
        Authorization: `Bearer ${identity}`,
        ...(renewal ? { "X-Replit-Renewal": renewal } : {}),
      },
    },
  );

  if (!res.ok) {
    const body = await res.text();
    throw new Error(
      `Failed to get Google token from connector proxy (${res.status}): ${body}`,
    );
  }

  const json = (await res.json()) as { access_token?: string };
  if (!json.access_token) {
    throw new Error(
      "Connector proxy returned a response with no access_token. " +
        "Re-connect your Google account in the Replit integration panel.",
    );
  }
  return json.access_token;
}

// ─── PUBLIC API ───────────────────────────────────────────────────────────────

/**
 * Fetch all values for a named range/sheet from a Google Spreadsheet.
 * Returns rows × columns as a 2-D string array (empty cells omitted from
 * trailing columns, matching the Google Sheets API default).
 *
 * @param spreadsheetId  The Sheets spreadsheet ID from the URL.
 * @param range          A1 notation, e.g. "Supervisors" or "Config!A1:B20".
 * @param connectionId   The Replit connector connection ID (conn_google-sheet_…).
 */
export async function getSheetValues(
  spreadsheetId: string,
  range: string,
  connectionId: string,
): Promise<string[][]> {
  const token = await getAccessToken(connectionId);

  const url =
    `https://sheets.googleapis.com/v4/spreadsheets/${encodeURIComponent(spreadsheetId)}` +
    `/values/${encodeURIComponent(range)}`;

  const res = await fetch(url, {
    headers: { Authorization: `Bearer ${token}` },
  });

  if (!res.ok) {
    const body = await res.text();
    throw new Error(`Google Sheets API error (${res.status}): ${body}`);
  }

  const data = (await res.json()) as { values?: string[][] };
  return data.values ?? [];
}
