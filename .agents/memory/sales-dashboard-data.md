---
name: Sales dashboard data quirks
description: Real Google Sheet tab structure for the Sales vs Target Dashboard live parser
---

## Sheet tabs used
- **JUNE 2026 Summary** — row 0 = title+date+timeGonePct (col 6), row 1 = header, data rows start row 2
- **Supervisor Summary** — row 0 = subheader, row 1 = real header, data rows 2–16 (manager col A carries forward), rows 20+ = KAM sections
- **Brandwise Performance** — row 4 = header, data rows from row 5 (col A=supplier, B=brand, C=ESF target, F=SV achievement MTD)

## JUNE 2026 Summary row types
- **Exec rows**: col A = supervisor, col B = "ID Name" or "Name", col C = zone (Z0XXX), col D = target, col F = MTD
- **Supervisor TOTAL rows**: col A = "FARES TOTAL" etc., no col B — only FARES, TEHSIN, NAUSHAD, LATHEEF, RICHARD, HADI have explicit TOTAL rows
- **Supervisor self-rows**: col A = col B (e.g. "IVICA"/"IVICA") — single-row summary for IVICA, REZA, SAJITH, HANI
- **Section labels** (skip, not real supervisors): "PRESELL & VANSALES SUPERVISORS", "PRESELL TEAM", "WHOLESALES", "OUT OF HOME", "VANSALES REPRESENTATIVES"
- **Grand total row**: starts with "ESF RETAIL" — stop parsing here

## Manager groupings (from Supervisor Summary col A)
- Richard: ATEIA/ASHLEY, Hadi
- Jihad: Naushad, Fares, Tehsin, Reza ← NOTE: Reza also appears under Dario (sheet duplication)
- Dario: Latheef, Ivica, Reza, Sajith, Affan, Hani, Pharma/Out of Home
- Sarah M.: E-COMMERCE
- Manager totals from JUNE 2026 Summary TOTAL rows override the derived values (RICHARD = 16,434,085 is authoritative)

**Why:** Manager data is built from supervisorBrandTargetSplit; RICHARD/HADI TOTAL rows from JUNE 2026 Summary override since they are the sheet's own totals.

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
- Percentages stored as "63%" strings — strip % and parse

## Richard's supervisor target
Richard's per-exec rows in JUNE 2026 Summary all have target=0. Authoritative target = 16,434,085 from RICHARD TOTAL row. `salesExecData` for Richard execs still have target=0 (no per-exec breakdown in sheet).
