---
name: Dashboard table column clustering
description: How dashboard tables avoid wide inter-column gaps and keep columns tight
---

# Dashboard table column clustering

The user wants table columns clustered tightly together, not spread evenly across the card width.

## Correct approach (verified working)

**Tables WITH a Progress bar** (Supervisor Performance Summary, Brandwise Performance Detail):
- `table-fixed w-full` + `<colgroup>` with **pixel widths** on every data column
- The **Progress column has no colgroup width** (just `<col />`) so it absorbs the remaining space
- Progress bar is `w-full h-2.5` (fills the flex column) — no fixed `w-24`
- Supervisor table: 160/140/140/140/110/120/flex
- Brand table: 175/140/130/130/110/flex

**Tables WITHOUT a Progress bar** (Account Executive, Brand Target Breakdown by Supervisor):
- Drop `w-full` entirely → `className="text-sm"` only (auto layout)
- Auto layout sizes each column to its content → columns sit tight with no gaps
- No colgroup needed; browser handles widths naturally

**Why:**
- With `table-fixed` + percentage colgroups (the original) or `w-full` + auto layout, columns spread evenly and short content floats in oversized cells.
- Making ONE column absorb ALL slack (width:99% approach) clusters everything to one side, leaving a giant single column — looks terrible.
- Pixel-width colgroup + flex Progress is the correct pattern: each data col is exactly as wide as it needs to be; the visual Progress bar fills the remaining space intentionally.
- For non-progress tables, auto layout without `w-full` is simplest: browser sizes to content, no gaps.

**How to apply:** When adding/editing a table, check if it has a Progress column. If yes, use table-fixed + pixel-width colgroup (all data cols) + flex last col + `w-full` bar. If no, just use `className="text-sm"` (no `w-full`).
