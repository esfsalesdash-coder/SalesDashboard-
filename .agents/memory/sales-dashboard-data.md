---
name: Sales dashboard data quirks
description: Real Google Sheet tab structure for the Sales vs Target Dashboard live parser
---

## Sheet tabs used
- **JUNE 2026 Summary** — row 0 = title+date+timeGonePct (col 6), row 1 = header, data rows start row 2. Used for salesExecData only.
- **Supervisor Summary** — row 0 = subheader, row 1 = real header, data rows 2–15 (manager col A carries forward), rows 20+ = KAM sections. **Canonical source for supervisor and manager lists.**
- **Brandwise Performance** — row 4 = header, data rows from row 5 (col A=supplier, B=brand, C=ESF target, F=SV achievement MTD)

## Correct org structure (4 managers, 11 supervisors)
Managers: **Richard, Jihad, Dario, Sarah M.** — that's it. Hadi is a supervisor under Richard.

- Richard → ATEIA/ASHLEY, Hadi
- Jihad → Naushad, Fares, Tehsin, Reza
- Dario → Latheef, Ivica, Reza*, Sajith, Affan, Hani, Pharma/Out of Home
- Sarah M. → E-COMMERCE

*Reza appears under BOTH Jihad and Dario in the sheet (real duplication). De-duplicate: keep first occurrence in supervisorData.

**supervisorData is built from supervisorBrandSplit (Supervisor Summary tab) NOT from JUNE 2026 Summary TOTAL rows.** This ensures ATEIA/ASHLEY, Hadi, and Affan are included (they have no TOTAL rows in JUNE 2026 Summary).

Exclude from supervisorData: "E-Com" and "OOH/Dario" (pseudo-supervisors / channel labels).

## managerData derivation
Built by aggregating supervisorBrandTargetSplit per manager name. Do NOT override with "RICHARD TOTAL" row from JUNE 2026 Summary — that row only captures ATEIA/ASHLEY's portion (16.4M), not Richard's full team total (ATEIA/ASHLEY 16.4M + Hadi 5.7M = 22.1M).

## JUNE 2026 Summary row types (for salesExecData parsing only)
- **Exec rows**: col A = supervisor name, col B = "ID Name", col C = zone (Z0XXX), col D = target, col F = MTD
- **Supervisor TOTAL rows**: col A = "FARES TOTAL" etc. — only FARES, TEHSIN, NAUSHAD, LATHEEF, RICHARD, HADI have explicit TOTAL rows. Not used for supervisorData (use Supervisor Summary instead).
- **Supervisor self-rows**: col A = col B (e.g. "IVICA"/"IVICA") — single-row summary for IVICA, REZA, SAJITH, HANI
- **Section labels** (skip): "PRESELL & VANSALES SUPERVISORS", "PRESELL TEAM", "WHOLESALES", "OUT OF HOME", "VANSALES REPRESENTATIVES"
- **Grand total row**: starts with "ESF RETAIL" — stop parsing here

## Affan in JUNE 2026 Summary
Affan's exec rows appear under the "WHOLESALES" section label (which is skipped). Affan's supervisor data comes entirely from Supervisor Summary. His exec drill-down data is attributed to supervisor "Affan" via salesExecData.

## ATEIA/ASHLEY in JUNE 2026 Summary
ATEIA/ASHLEY execs all have target=0 (per-exec breakdown not in this sheet). ATEIA/ASHLEY supervisor target (16,434,085) comes from Supervisor Summary.

## KAM sections (Supervisor Summary, after Total row ~row 17)
- Sections delimited by "KEY ACCOUNTS / CUSTOMER GROUPS" header rows
- Deepshikha's KAEs: Racha/Zidan (C4), Manju (SPINNEYS/TCS), Afroze (AL WAFA etc.)
- Rinu's KAEs: Rinu (AL MAYA/EMKE/UNION COOP), Rani (AJMAN COOP etc.)
- Skip Sarah Moeel row and RINU TOTAL/channel header rows

## Number formatting in sheets
- Comma thousands: "2,635,199" — strip commas
- Negative parentheses: "(197)" → -197
- Spaces in cells: trim aggressively
- #ERROR! cells: parse as 0
