# Google Sheet Template — Sales vs. Target Dashboard

## Setup

1. Create a new Google Sheet (or copy your existing data into one).
2. Share it with the Google account you connected to Replit.
3. Copy the **Spreadsheet ID** from the URL:
   `https://docs.google.com/spreadsheets/d/**<SPREADSHEET_ID>**/edit`
4. Add it as a Replit Secret named `GOOGLE_SHEET_ID`.

---

## Required Tabs

The sheet must have **exactly these tab names** (case-sensitive).
Each tab has headers in **row 1**; data starts from row 2.

---

### Tab: `Config`

Key–value pairs. Column A = key, Column B = value.

| A (key)    | B (value)   |
|------------|-------------|
| reportDate | June 18, 2026 |
| daysGone   | 17          |
| daysTotal  | 30          |

> `daysTotal` defaults to 30 if blank. `totalTarget` and `totalMTD` are
> computed automatically from the Managers tab — do not add them here.

---

### Tab: `Supervisors`

| name         | manager  | target   | mtd     | daily  |
|--------------|----------|----------|---------|--------|
| ATEIA/ASHLEY | Richard  | 16434085 | 9231174 | 937146 |
| Naushad      | Jihad    | …        | …       | …      |

- `daily` = daily run rate (can leave 0 if not tracked)
- `pct` is computed automatically; do not add it as a column

---

### Tab: `SalesExec`

| supervisor   | name              | zone  | target  | mtd    |
|--------------|-------------------|-------|---------|--------|
| ATEIA/ASHLEY | Youssef Y. Zawaneh | Z0001 | 0       | 746940 |
| Naushad      | Faisal Valiyakath  | Z0200 | 1817384 | 1057643 |

- Leave `target` as 0 for executives without individual targets

---

### Tab: `Managers`

| name     | target   | mtd      |
|----------|----------|----------|
| Richard  | 22119048 | 12410716 |
| Jihad    | 11998694 | 6858065  |
| Dario    | 19149030 | 6953633  |
| Sarah M. | 13172068 | 7431206  |

> Overall KPIs (Total Target, Total MTD, % Achieved) are derived from this tab.

---

### Tab: `BrandTargets`

Indomie vs. Other Brands **target** split per supervisor.

| name         | manager | indomie | other    | total    |
|--------------|---------|---------|----------|----------|
| ATEIA/ASHLEY | Richard | 2873614 | 13560471 | 16434085 |

- `total` can be left blank; it will be computed as `indomie + other`

---

### Tab: `BrandMTD`

Indomie vs. Other Brands **MTD actuals** per supervisor.

| name         | indomie | other   | total   | target   |
|--------------|---------|---------|---------|----------|
| ATEIA/ASHLEY | 1107784 | 8123390 | 9231174 | 16434085 |
| E-Com        | 747626  | 6683580 | 7431206 | 13172068 |

- Use `E-Com` for the e-commerce / Sara Moeel row (matches the chart label)
- `total` can be left blank; computed as `indomie + other`

---

### Tab: `KeyAccounts`

One row per KAE (Key Account Executive).

| kam         | manager      | group                       | target   | mtd     | indomie_target | other_target | indomie_mtd | other_mtd |
|-------------|--------------|-----------------------------|----------|---------|----------------|--------------|-------------|-----------|
| Deepshikha  | Racha/Zidan  | C4                          | 12042000 | 6752608 | 1980000        | 10062000     | 876465      | 5876143   |
| Deepshikha  | Manju        | Spinneys & TCS              | 3875325  | 3409615 | 144000         | 3731325      | 134393      | 3275223   |
| Rinu        | Rinu         | Al Maya / EMKE / Union Coop | 4200924  | 2554651 | 1497600        | 2703324      | 662294      | 1892357   |

- KAM summary cards are computed automatically by summing KAE rows per `kam`

---

### Tab: `Brands`

One row per brand/SKU from the Brandwise Performance sheet.

| supplier | brand     | target   | mtd     |
|----------|-----------|----------|---------|
| ALPRO    | ALPRO DRNK | 4600000 | 3143168 |
| BARILLA  | BAR. PASTA | 2500000 | 1223312 |

- Leave `target` as 0 for brands with no target set
- `pct` is computed automatically

---

## Updating Daily

1. Open your Google Sheet.
2. Paste the new numbers into the relevant tabs.
3. Refresh the dashboard in the browser — it fetches live data on every load.

No code changes are needed.
