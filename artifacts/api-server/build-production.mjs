/**
 * Production build for Hostinger deployment.
 * Bundles src/index-production.ts → ../../hostinger-dist/server.mjs
 * Then copies the React static build into ../../hostinger-dist/public/
 */

import { createRequire } from "node:module";
import path from "node:path";
import { fileURLToPath } from "node:url";
import { build as esbuild } from "esbuild";
import esbuildPluginPino from "esbuild-plugin-pino";
import { rm, cp, mkdir, writeFile } from "node:fs/promises";

globalThis.require = createRequire(import.meta.url);

const artifactDir = path.dirname(fileURLToPath(import.meta.url));
const workspaceRoot = path.resolve(artifactDir, "../..");
const outDir = path.resolve(workspaceRoot, "hostinger-dist");

async function buildAll() {
  await rm(outDir, { recursive: true, force: true });
  await mkdir(outDir, { recursive: true });

  console.log("▶ Bundling server...");
  await esbuild({
    entryPoints: [path.resolve(artifactDir, "src/index-production.ts")],
    platform: "node",
    bundle: true,
    format: "esm",
    outdir: outDir,
    outExtension: { ".js": ".mjs" },
    entryNames: "server",
    logLevel: "info",
    external: [
      "*.node",
      "sharp",
      "better-sqlite3",
      "sqlite3",
      "canvas",
      "bcrypt",
      "argon2",
      "fsevents",
      "re2",
      "farmhash",
      "xxhash-addon",
      "bufferutil",
      "utf-8-validate",
      "ssh2",
      "cpu-features",
      "dtrace-provider",
      "isolated-vm",
      "lightningcss",
      "pg-native",
      "oracledb",
      "mongodb-client-encryption",
      "nodemailer",
      "knex",
      "typeorm",
      "@prisma/client",
      "@mikro-orm/*",
      "@grpc/*",
      "@google-cloud/*",
      "googleapis",
      "firebase-admin",
    ],
    sourcemap: false,
    plugins: [esbuildPluginPino({ transports: ["pino-pretty"] })],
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

  console.log("▶ Copying React frontend...");
  const reactBuild = path.resolve(artifactDir, "../data-app/dist/public");
  await cp(reactBuild, path.join(outDir, "public"), { recursive: true });

  console.log("▶ Writing package.json...");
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
        engines: {
          node: ">=18",
        },
      },
      null,
      2,
    ),
  );

  console.log("▶ Writing .env.example...");
  await writeFile(
    path.join(outDir, ".env.example"),
    `# Port for the Node.js server (Hostinger usually sets this automatically)
PORT=3000

# Your Google Spreadsheet ID (from the sheet URL)
# https://docs.google.com/spreadsheets/d/THIS_PART/edit
GOOGLE_SHEET_ID=your_spreadsheet_id_here

# Google Cloud API Key with Google Sheets API enabled
# Steps: console.cloud.google.com → APIs & Services → Credentials → Create API Key
# Then restrict it to "Google Sheets API" and your Hostinger IP/domain
GOOGLE_API_KEY=your_google_api_key_here

# Set to production for optimized logging
NODE_ENV=production
`,
  );

  console.log("▶ Writing SETUP.md...");
  await writeFile(
    path.join(outDir, "SETUP.md"),
    `# Sales Dashboard — Hostinger Deployment Guide

## What's in this package

\`\`\`
server.mjs       ← Node.js server (Express API + serves React frontend)
public/          ← Built React dashboard (HTML, JS, CSS)
package.json     ← Node.js app config
.env.example     ← Environment variable template
\`\`\`

---

## Step 1 — Get a Google API Key

1. Go to [Google Cloud Console](https://console.cloud.google.com/)
2. Create a project (or use an existing one)
3. Enable the **Google Sheets API** (APIs & Services → Library → search "Sheets")
4. Go to **APIs & Services → Credentials → Create Credentials → API Key**
5. (Recommended) Restrict the key to "Google Sheets API"
6. **Make sure your Google Sheet is shared as "Anyone with the link can view"**

---

## Step 2 — Upload to Hostinger

1. Log into Hostinger hPanel → **Hosting → Manage**
2. Open **File Manager** (or use FTP)
3. Navigate to your Node.js app's root directory (usually \`/home/user/app/\`)
4. Upload ALL files from this package — keeping the folder structure intact

---

## Step 3 — Set Environment Variables

In Hostinger hPanel → **Node.js** → **Environment Variables**, add:

| Variable           | Value                              |
|--------------------|------------------------------------|
| GOOGLE_SHEET_ID    | Your spreadsheet ID from the URL   |
| GOOGLE_API_KEY     | Your API key from Step 1           |
| NODE_ENV           | production                         |

> PORT is usually set automatically by Hostinger. If not, add it too.

---

## Step 4 — Configure the Node.js App

In Hostinger hPanel → **Node.js**:
- **Node.js version**: 18 or higher
- **Application root**: the folder you uploaded to
- **Application startup file**: \`server.mjs\`
- **Run command**: \`node server.mjs\`

---

## Step 5 — Start the App

Click **Restart** (or **Start**) in the Hostinger Node.js panel.

The dashboard will be accessible at your domain — no extra build steps needed.

---

## Updating the Google Sheet

- To point to a different spreadsheet: change \`GOOGLE_SHEET_ID\` in Environment Variables and restart
- The sheet must have the same tab structure the dashboard expects
- Make sure the new sheet is also shared as "Anyone with the link can view"
`,
  );

  console.log(`\n✅ Hostinger package ready at: ${outDir}`);
  console.log("   Next: zip the hostinger-dist/ folder and upload to Hostinger.");
}

buildAll().catch(err => {
  console.error(err);
  process.exit(1);
});
