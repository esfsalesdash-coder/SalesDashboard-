# Sales Dashboard — Hostinger Deployment Guide

## Package contents

```
server.mjs       ← Bundled Node.js / Express server
public/          ← Built React dashboard (HTML, CSS, JS)
package.json     ← App manifest + dependencies list
.env.example     ← Copy this to .env and fill in your values
SETUP.md         ← This guide
```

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
3. Navigate to your Node.js app root folder (e.g. `/home/user/htdocs/yourdomain.com/`)
4. Upload **all files** from this package keeping the folder structure:
   ```
   server.mjs
   package.json
   .env.example        ← rename to .env and fill in
   public/
     index.html
     assets/
   ```

---

## Step 3 — Set Environment Variables

### Option A — .env file (recommended)
Copy `.env.example` → `.env` in the same folder, then fill in:
```
GOOGLE_SHEET_ID=1BxiMVs0XRA5nFMdKvBdBZjgmUUqptlbs74OgVE2upms
GOOGLE_API_KEY=AIzaSyD...your_key_here
NODE_ENV=production
```

### Option B — Hostinger panel
hPanel → Node.js → Environment Variables → add each variable individually

---

## Step 4 — Install dependencies & start

In Hostinger's **SSH terminal** or terminal panel:

```bash
cd /path/to/your/app
npm install
node server.mjs
```

Or configure via hPanel → **Node.js**:
- **Node.js version:** 18 or higher
- **Application startup file:** `server.mjs`
- **Run command:** `node server.mjs`

Then click **Restart**.

---

## Step 5 — Verify

Visit your domain — the Sales Dashboard should load.
Check `/api/healthz` (e.g. `https://yourdomain.com/api/healthz`) — should return `{"status":"ok"}`.

---

## Updating data

- **Different spreadsheet:** change `GOOGLE_SHEET_ID` in .env and restart
- **Different Google account:** just share the new sheet with public Viewer access and update the ID
- **UI/logic changes:** rebuild in Replit → download a new package → re-upload
