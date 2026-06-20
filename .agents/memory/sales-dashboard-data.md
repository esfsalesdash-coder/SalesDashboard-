---
name: Sales dashboard data quirks (data-app)
description: Non-obvious source-Excel parsing rules and the Richard "no per-supervisor target" decision for the Sales vs Target dashboard.
---

Source: `attached_assets/SALES_VS._TARGET_*.xlsx`, sheet "JUNE 2026 Summary". Cols: A=SUPERVISOR group, B=SALES EXECUTIVE/ID, C=ZONE, D=TARGET, E=Daily Sales, F=MTD, G=% ACHIEVED. Blocks end in "[NAME] TOTAL" rows. Static data lives in `artifacts/data-app/src/data/salesData.ts`.

## Executive drill-down: exclude rollup rows
Some supervisors (Ivica, Reza, Sajith, Hani) appear as a **rollup row where col A == col B** (e.g. "IVICA | IVICA | Z0401") that already equals the supervisor total, AND their individual execs are listed separately. Including both double-counts.
**Rule:** when building `salesExecData`, skip rows where `colB.toUpperCase() === colA.toUpperCase()`. After this, each group's exec rows sum exactly to its supervisor total.
**Why:** the architect caught Ivica/Reza/Sajith ~doubled vs `supervisorData`; verified the individual execs sum to the rollup.

## Richard's group has no per-executive target
Richard's group (col A = "ATEIA/ASHLEY") execs all have target=0 in the source; only the "RICHARD TOTAL" row carries the 16.4M target (set at group level, not distributed). User instruction: "If Richard supervisor doesn't have target then leave it empty."
**Decision:** in `supervisorData`, Richard's `target` and `pct` are `null`. Table shows "—" for his target/balance/%/progress but still shows MTD; he is filtered OUT of the two achievement-% charts (can't rank achievement without a target). A footnote explains this.
**Why company totals stay 66.4M:** `overallKPIs.totalTarget` (66,438,842) is the official source grand total and DOES include Richard's group target. The summary footer uses `overallKPIs` directly so it stays self-consistent (balance = target − mtd, % matches) and equals the top KPI cards — only Richard's individual row hides the value.

## Supervisor universe
13 groups exist in the source: Richard, Naushad, Hadi, Latheef, Affan, Fares, Tehsin, Ivica, Reza, Sajith, OOH/Dario, Hani, E-Commerce (=SARA MOEEL). `overallKPIs.totalTarget` already accounts for all 13 (incl. Hani 1.48M + E-Commerce 13.17M). Keep `supervisorData` and the drill-down groups in sync with this set.

## Tooling note
xlsx parsing for analysis: `node` with `require('/home/runner/workspace/node_modules/xlsx/xlsx.js')` (the code_execution sandbox XLSX import and /tmp require both fail — use the full node_modules path).
