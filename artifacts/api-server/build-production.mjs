/**
 * Production build for Hostinger deployment.
 * Bundles src/index-production.ts → ../../hostinger-dist/server.mjs
 * Then copies the React static build into ../../hostinger-dist/public/
 *
 * Pino is kept external (not bundled) and declared as a dependency
 * so users just run  `npm install`  once on the server.
 */

import { createRequire } from "node:module";
import path from "node:path";
import { fileURLToPath } from "node:url";
import { build as esbuild } from "esbuild";
import { rm, cp, mkdir, writeFile } from "node:fs/promises";

globalThis.require = createRequire(import.meta.url);

const artifactDir = path.dirname(fileURLToPath(import.meta.url));
const workspaceRoot = path.resolve(artifactDir, "../..");
const outDir = path.resolve(workspaceRoot, "hostinger-dist");

// Exact versions installed in the monorepo
const pinoVersion = "^9.14.0";
const pinoHttpVersion = "^10.5.0";

async function buildAll() {
  await rm(outDir, { recursive: true, force: true });
  await mkdir(outDir, { recursive: true });

  console.log("▶  Bundling server...");
  await esbuild({
    entryPoints: [path.resolve(artifactDir, "src/index-production.ts")],
    platform: "node",
    bundle: true,
    format: "esm",
    outfile: path.join(outDir, "server.mjs"),   // single outfile, no naming conflict
    logLevel: "info",
    external: [
      // Keep pino external — installed via npm install on the host
      "pino",
      "pino-http",
      "pino-pretty",
      "thread-stream",
      // Native / optional packages that can't be bundled
      "*.node",
      "sharp",
      "better-sqlite3",
      "sqlite3",
      "canvas",
      "bcrypt",
      "argon2",
      "fsevents",
      "re2",
      "bufferutil",
      "utf-8-validate",
      "pg-native",
      "@google-cloud/*",
      "googleapis",
      "firebase-admin",
    ],
    sourcemap: false,
    banner: {
      js: `import { createRequire as __bannerCrReq } from 'node:module';
import __bannerPath from 'node:path';
import __bannerUrl from 'node:url';

globalThis.require = __bannerCrReq(import.meta.url);
globalThis.__filename = __bannerUrl.fileURLToPath(import.meta.url);
globalThis.__dirname = __bannerPath.dirname(globalThis.__filename);
`,
    },
  });

  console.log("▶  Copying React frontend...");
  const reactBuild = path.resolve(artifactDir, "../data-app/dist/public");
  await cp(reactBuild, path.join(outDir, "public"), { recursive: true });

  console.log("▶  Writing package.json...");
  await writeFile(
    path.join(outDir, "package.json"),
    JSON.stringify(
      {
        name: "sales-dashboard",
        version: "1.0.0",
        type: "module",
        scripts: {
          start: "node server.mjs",
        },
        engines: { node: ">=18" },
        dependencies: {
          pino: pinoVersion,
          "pino-http": pinoHttpVersion,
          "pino-pretty": "^13.1.3",
          "thread-stream": "3.1.0",
        },
      },
      null,
      2,
    ),
  );

  console.log("▶  Writing .env.example...");
  await writeFile(
    path.join(outDir, ".env.example"),
    `# Port for the Node.js server (Hostinger sets this automatically)
PORT=3000

# Your Google Spreadsheet ID  (the long string in the sheet URL)
# https://docs.google.com/spreadsheets/d/THIS_PART/edit
GOOGLE_SHEET_ID=your_spreadsheet_id_here

# Google Cloud API Key with Google Sheets API enabled
# console.cloud.google.com → APIs & Services → Credentials → Create API Key
# Restrict it to "Google Sheets API" for security
GOOGLE_API_KEY=your_google_api_key_here

# Logging mode — keep as production for clean JSON logs
NODE_ENV=production
`,
  );

  console.log("▶  Writing SETUP.md...");
  await writeFile(
    path.join(outDir, "SETUP.md"),
    `# Sales Dashboard — Hostinger Deployment Guide

## Package contents

\`\`\`
server.mjs       ← Bundled Node.js / Express server
public/          ← Built React dashboard (HTML, CSS, JS)
package.json     ← App manifest + dependencies list
.env.example     ← Copy this to .env and fill in your values
SETUP.md         ← This guide
\`\`\`

---

## Step 1 — Get a Google API Key

1. Open [Google Cloud Console](https://console.cloud.google.com/)
2. Create or select a project
3. Go to **APIs & Services → Library**, search "Google Sheets API" and **Enable** it
4. Go to **APIs & Services → Credentials → Create Credentials → API Key**
5. Restrict the key to **Google Sheets API** (recommended)
6. **Important:** Open your Google Sheet → Share → set to _"Anyone with the link — Viewer"_

---

## Step 2 — Upload files to Hostinger

1. Log into **hPanel** → Hosting → Manage
2. Open **File Manager** (or connect via FTP)
3. Navigate to your Node.js app root folder (e.g. \`/home/user/htdocs/yourdomain.com/\`)
4. Upload **all files** from this package keeping the folder structure:
   \`\`\`
   server.mjs
   package.json
   .env.example        ← rename to .env and fill in
   public/
     index.html
     assets/
   \`\`\`

---

## Step 3 — Set Environment Variables

### Option A — .env file (recommended)
Copy \`.env.example\` → \`.env\` in the same folder, then fill in:
\`\`\`
GOOGLE_SHEET_ID=1BxiMVs0XRA5nFMdKvBdBZjgmUUqptlbs74OgVE2upms
GOOGLE_API_KEY=AIzaSyD...your_key_here
NODE_ENV=production
\`\`\`

### Option B — Hostinger panel
hPanel → Node.js → Environment Variables → add each variable individually

---

## Step 4 — Install dependencies & start

In Hostinger's **SSH terminal** or terminal panel:

\`\`\`bash
cd /path/to/your/app
npm install
node server.mjs
\`\`\`

Or configure via hPanel → **Node.js**:
- **Node.js version:** 18 or higher
- **Application startup file:** \`server.mjs\`
- **Run command:** \`node server.mjs\`

Then click **Restart**.

---

## Step 5 — Verify

Visit your domain — the Sales Dashboard should load.
Check \`/api/healthz\` (e.g. \`https://yourdomain.com/api/healthz\`) — should return \`{"status":"ok"}\`.

---

## Updating data

- **Different spreadsheet:** change \`GOOGLE_SHEET_ID\` in .env and restart
- **Different Google account:** just share the new sheet with public Viewer access and update the ID
- **UI/logic changes:** rebuild in Replit → download a new package → re-upload
`,
  );

  console.log(`\n✅  Done! Hostinger package ready at:\n    ${outDir}\n`);
  console.log("   Zip the entire hostinger-dist/ folder and upload to Hostinger.");
}

buildAll().catch(err => {
  console.error(err);
  process.exit(1);
});
