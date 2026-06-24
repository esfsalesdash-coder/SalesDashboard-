---
name: Dashboard table column clustering
description: How dashboard tables avoid wide inter-column gaps and keep columns tight
---

# Dashboard table column clustering

The user wants table columns clustered tightly together, not spread evenly across the card width.

**Rule:** In `artifacts/data-app/src/pages/Dashboard.tsx`, tables use **auto layout** (NOT `table-fixed`, NOT percentage colgroups) so each data column sizes to its content and they bunch together. The table stays `w-full` for full-card width by giving ONE column a `style={{ width: "99%" }}` so it absorbs all the slack.

- Tables with a Progress bar (Supervisor Performance Summary, Brandwise Performance Detail): the **Progress column** is the slack absorber; its bar is `w-full min-w-[120px]` so it fills the wide column.
- Tables without a visual column (Account Executive, Brand Target Breakdown): a **trailing empty spacer column** is the absorber. Spacer `<th>`/`<td>` must be `aria-hidden="true"` so screen readers don't announce a blank column.

**Why:** `table-fixed` + even/percentage colgroups forced every column to a fixed fraction of full width, so short content (brand names, numbers) floated with large gaps. Reducing cell padding alone did NOT fix it — the layout model was the root cause.

**How to apply:** When adding/editing a table here, keep auto layout + a single 99%-width absorber column, and keep colgroup/thead/tbody/tfoot column counts (and footer colSpans) balanced.
