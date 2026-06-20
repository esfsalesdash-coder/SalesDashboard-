---
name: Sales dashboard data quirks (data-app)
description: Non-obvious source-Excel parsing rules and where Richard's supervisor target comes from (Supervisor Summary sheet) for the Sales vs Target dashboard.
---

Source: `attached_assets/SALES_VS._TARGET_*.xlsx`, sheet "JUNE 2026 Summary". Cols: A=SUPERVISOR group, B=SALES EXECUTIVE/ID, C=ZONE, D=TARGET, E=Daily Sales, F=MTD, G=% ACHIEVED. Blocks end in "[NAME] TOTAL" rows. Static data lives in `artifacts/data-app/src/data/salesData.ts`.

## Executive drill-down: exclude rollup rows
Some supervisors (Ivica, Reza, Sajith, Hani) appear as a **rollup row where col A == col B** (e.g. "IVICA | IVICA | Z0401") that already equals the supervisor total, AND their individual execs are listed separately. Including both double-counts.
**Rule:** when building `salesExecData`, skip rows where `colB.toUpperCase() === colA.toUpperCase()`. After this, each group's exec rows sum exactly to its supervisor total.
**Why:** the architect caught Ivica/Reza/Sajith ~doubled vs `supervisorData`; verified the individual execs sum to the rollup.

## Richard's supervisor target comes from the "Supervisor Summary" sheet
Richard's per-executive rows all have target=0 in the "JUNE 2026 Summary" sheet (target only at group level). The authoritative supervisor target is in the **"Supervisor Summary" sheet, TARGET section**: Indomie Target + Other Brands Target = TOTAL. Richard's TOTAL = **16,434,085** (Indomie 2,873,614 + Other 13,560,471). Grand TOTAL of that section = 66,425,000.
**Decision (current):** in `supervisorData`, Richard's `target` = 16434085, `pct` = 56.2 (9,231,174 / 16,434,085). He appears normally in the table and BOTH achievement-% charts. `supervisorData` is plain numbers (no `null`); an earlier "leave it empty / null" treatment was reversed per user — always source Richard's target from the Supervisor Summary sheet.
**Drill-down caveat:** `salesExecData` Richard execs still have target=0 (no per-exec breakdown exists). Only the supervisor-level target is known.

## Supervisor universe
13 groups exist in the source: Richard, Naushad, Hadi, Latheef, Affan, Fares, Tehsin, Ivica, Reza, Sajith, OOH/Dario, Hani, E-Commerce (=SARA MOEEL). `overallKPIs.totalTarget` already accounts for all 13 (incl. Hani 1.48M + E-Commerce 13.17M). Keep `supervisorData` and the drill-down groups in sync with this set.

## Tooling note
xlsx parsing for analysis: `node` with `require('/home/runner/workspace/node_modules/xlsx/xlsx.js')` (the code_execution sandbox XLSX import and /tmp require both fail — use the full node_modules path).
