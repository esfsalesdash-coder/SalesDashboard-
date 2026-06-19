import jsPDF from "jspdf";
import autoTable from "jspdf-autotable";
import type { ParsedData } from "./parseExcel";

// ── helpers ────────────────────────────────────────────────────────────────
const fmt = (n: number) =>
  new Intl.NumberFormat("en-US", { maximumFractionDigits: 0 }).format(n);

const fmtK = (n: number) =>
  n >= 1_000_000 ? `${(n / 1_000_000).toFixed(2)}M` :
  n >= 1_000     ? `${(n / 1_000).toFixed(0)}K` :
  n.toFixed(0);

function pctRgb(pct: number): [number, number, number] {
  if (pct >= 70) return [16, 140, 72];   // green
  if (pct >= 50) return [37, 99, 235];   // blue
  if (pct >= 35) return [217, 119, 6];   // amber
  return [220, 38, 38];                  // red
}

const BRAND_BLUE: [number, number, number] = [30, 100, 200];
const LIGHT_GRAY: [number, number, number] = [245, 247, 250];
const MID_GRAY:   [number, number, number] = [100, 116, 139];
const DARK:       [number, number, number] = [15, 23, 42];

// ── page header ────────────────────────────────────────────────────────────
function drawPageHeader(pdf: jsPDF, title: string, reportDate: string, fileName: string | null) {
  const W = pdf.internal.pageSize.getWidth();
  pdf.setFillColor(...BRAND_BLUE);
  pdf.rect(0, 0, W, 14, "F");

  pdf.setFontSize(10);
  pdf.setTextColor(255, 255, 255);
  pdf.setFont("helvetica", "bold");
  pdf.text("Sales vs. Target Dashboard", 10, 9);

  pdf.setFont("helvetica", "normal");
  pdf.setFontSize(8);
  pdf.text(reportDate, W - 10, 9, { align: "right" });

  // sub-bar
  pdf.setFillColor(220, 230, 245);
  pdf.rect(0, 14, W, 7, "F");
  pdf.setFontSize(8);
  pdf.setTextColor(...DARK);
  pdf.setFont("helvetica", "bold");
  pdf.text(title, 10, 19);
  if (fileName) {
    pdf.setFont("helvetica", "normal");
    pdf.setTextColor(...MID_GRAY);
    pdf.text(`Source: ${fileName}`, W - 10, 19, { align: "right" });
  }
}

// ── footer ─────────────────────────────────────────────────────────────────
function addFooters(pdf: jsPDF) {
  const total = (pdf.internal as any).getNumberOfPages();
  const W = pdf.internal.pageSize.getWidth();
  const H = pdf.internal.pageSize.getHeight();
  for (let i = 1; i <= total; i++) {
    pdf.setPage(i);
    pdf.setFontSize(7);
    pdf.setTextColor(...MID_GRAY);
    pdf.text(`Page ${i} of ${total}`, W / 2, H - 5, { align: "center" });
    pdf.text("CONFIDENTIAL — Sales vs. Target Dashboard", 10, H - 5);
  }
}

// ── KPI card strip ─────────────────────────────────────────────────────────
function drawKpiStrip(
  pdf: jsPDF,
  y: number,
  cards: Array<{ label: string; value: string; sub: string }>,
) {
  const W = pdf.internal.pageSize.getWidth();
  const margin = 10;
  const gap = 4;
  const n = cards.length;
  const cardW = (W - margin * 2 - gap * (n - 1)) / n;
  const cardH = 18;

  cards.forEach((card, i) => {
    const x = margin + i * (cardW + gap);
    pdf.setFillColor(...LIGHT_GRAY);
    pdf.roundedRect(x, y, cardW, cardH, 2, 2, "F");
    pdf.setFontSize(6.5);
    pdf.setTextColor(...MID_GRAY);
    pdf.setFont("helvetica", "normal");
    pdf.text(card.label.toUpperCase(), x + 4, y + 5);
    pdf.setFontSize(10);
    pdf.setTextColor(...DARK);
    pdf.setFont("helvetica", "bold");
    pdf.text(card.value, x + 4, y + 12);
    pdf.setFontSize(6.5);
    pdf.setTextColor(...MID_GRAY);
    pdf.setFont("helvetica", "normal");
    pdf.text(card.sub, x + 4, y + 16.5);
  });

  return y + cardH + 6;
}

// ── section title ──────────────────────────────────────────────────────────
function sectionTitle(pdf: jsPDF, text: string, y: number) {
  const W = pdf.internal.pageSize.getWidth();
  pdf.setFillColor(...BRAND_BLUE);
  pdf.rect(10, y, W - 20, 0.5, "F");
  pdf.setFontSize(9);
  pdf.setTextColor(...BRAND_BLUE);
  pdf.setFont("helvetica", "bold");
  pdf.text(text, 10, y - 1);
  return y + 4;
}

// ══════════════════════════════════════════════════════════════════════════
// Main export function — accepts data directly, no html2canvas needed
// ══════════════════════════════════════════════════════════════════════════
export async function exportToPDF(
  data: ParsedData,
  fileName: string | null,
  activeTab: string,
): Promise<void> {
  const {
    reportDate, timeGonePct, daysGone, daysTotal,
    overallKPIs, supervisorData, keyAccountsData, brandData,
  } = data;

  const daysRemaining = daysTotal - daysGone;
  const overallDailyActual  = daysGone > 0 ? overallKPIs.totalMTD / daysGone : 0;
  const overallProjected    = overallDailyActual * daysTotal;
  const overallProjectedPct = overallKPIs.totalTarget > 0 ? (overallProjected / overallKPIs.totalTarget) * 100 : 0;
  const overallRequiredDaily = daysRemaining > 0 ? (overallKPIs.totalTarget - overallKPIs.totalMTD) / daysRemaining : 0;

  const pdf = new jsPDF({ orientation: "portrait", unit: "mm", format: "a4" });
  const W = pdf.internal.pageSize.getWidth();
  const MARGIN = 10;

  // ── Page 1: Overview ────────────────────────────────────────────────────
  drawPageHeader(pdf, "Overview", reportDate, fileName);
  let y = 26;

  y = drawKpiStrip(pdf, y, [
    { label: "Total Target",  value: `AED ${fmtK(overallKPIs.totalTarget)}`,               sub: "June 2026" },
    { label: "MTD Sales",     value: `AED ${fmtK(overallKPIs.totalMTD)}`,                  sub: `as of ${reportDate}` },
    { label: "% Achieved",    value: `${overallKPIs.achievementPct.toFixed(1)}%`,           sub: `vs ${timeGonePct}% time gone` },
    { label: "Balance to Go", value: `AED ${fmtK(overallKPIs.totalTarget - overallKPIs.totalMTD)}`, sub: `${daysRemaining} days remaining` },
  ]);

  y = sectionTitle(pdf, "Supervisor Performance", y);

  autoTable(pdf, {
    startY: y,
    margin: { left: MARGIN, right: MARGIN },
    head: [["Supervisor", "Target (AED)", "MTD Sales (AED)", "Balance (AED)", "% Achieved"]],
    body: [...supervisorData].sort((a, b) => b.pct - a.pct).map(sv => [
      sv.name,
      fmt(sv.target),
      fmt(sv.mtd),
      fmt(sv.target - sv.mtd),
      `${sv.pct.toFixed(1)}%`,
    ]),
    foot: [[
      "TOTAL",
      fmt(supervisorData.reduce((s, d) => s + d.target, 0)),
      fmt(supervisorData.reduce((s, d) => s + d.mtd, 0)),
      fmt(supervisorData.reduce((s, d) => s + (d.target - d.mtd), 0)),
      `${overallKPIs.achievementPct.toFixed(1)}%`,
    ]],
    headStyles: { fillColor: BRAND_BLUE, textColor: [255, 255, 255], fontSize: 8, fontStyle: "bold" },
    footStyles: { fillColor: [220, 230, 245], textColor: DARK, fontSize: 8, fontStyle: "bold" },
    bodyStyles: { fontSize: 8, textColor: DARK },
    alternateRowStyles: { fillColor: LIGHT_GRAY },
    columnStyles: {
      0: { fontStyle: "bold" },
      1: { halign: "right" },
      2: { halign: "right" },
      3: { halign: "right", textColor: [217, 119, 6] },
      4: { halign: "right", fontStyle: "bold" },
    },
    didParseCell: (data) => {
      if (data.section === "body" && data.column.index === 4) {
        const pct = parseFloat(String(data.cell.text[0]));
        if (!isNaN(pct)) data.cell.styles.textColor = pctRgb(pct);
      }
    },
  });

  y = (pdf as any).lastAutoTable.finalY + 8;

  // ── Key Accounts ──────────────────────────────────────────────────────────
  if (y > 230) { pdf.addPage(); drawPageHeader(pdf, "Key Accounts", reportDate, fileName); y = 26; }

  y = sectionTitle(pdf, "Key Accounts", y);

  autoTable(pdf, {
    startY: y,
    margin: { left: MARGIN, right: MARGIN },
    head: [["Manager", "Customer Group", "Target (AED)", "MTD Sales (AED)", "Balance (AED)", "% Achieved"]],
    body: [...keyAccountsData].sort((a, b) => b.pct - a.pct).map(ka => [
      ka.manager, ka.group, fmt(ka.target), fmt(ka.mtd), fmt(ka.target - ka.mtd), `${ka.pct.toFixed(1)}%`,
    ]),
    foot: [[
      "TOTAL", "",
      fmt(keyAccountsData.reduce((s, d) => s + d.target, 0)),
      fmt(keyAccountsData.reduce((s, d) => s + d.mtd, 0)),
      fmt(keyAccountsData.reduce((s, d) => s + (d.target - d.mtd), 0)),
      `${(keyAccountsData.reduce((s, d) => s + d.mtd, 0) / keyAccountsData.reduce((s, d) => s + d.target, 0) * 100).toFixed(1)}%`,
    ]],
    headStyles: { fillColor: BRAND_BLUE, textColor: [255, 255, 255], fontSize: 8, fontStyle: "bold" },
    footStyles: { fillColor: [220, 230, 245], textColor: DARK, fontSize: 8, fontStyle: "bold" },
    bodyStyles: { fontSize: 8, textColor: DARK },
    alternateRowStyles: { fillColor: LIGHT_GRAY },
    columnStyles: {
      2: { halign: "right" }, 3: { halign: "right" },
      4: { halign: "right", textColor: [217, 119, 6] },
      5: { halign: "right", fontStyle: "bold" },
    },
    didParseCell: (data) => {
      if (data.section === "body" && data.column.index === 5) {
        const pct = parseFloat(String(data.cell.text[0]));
        if (!isNaN(pct)) data.cell.styles.textColor = pctRgb(pct);
      }
    },
  });

  // ── Page 2: Daily Run Rate ───────────────────────────────────────────────
  pdf.addPage();
  drawPageHeader(pdf, "Daily Run Rate", reportDate, fileName);
  y = 26;

  y = drawKpiStrip(pdf, y, [
    { label: "Actual Daily Rate",   value: `AED ${fmtK(overallDailyActual)}`,    sub: `avg over ${daysGone} days` },
    { label: "Required Daily Rate", value: `AED ${fmtK(overallRequiredDaily)}`,  sub: `to hit target in ${daysRemaining} days` },
    { label: "Projected Month-End", value: `AED ${fmtK(overallProjected)}`,      sub: `${overallProjectedPct.toFixed(1)}% of target` },
    { label: "Run Rate Gap",        value: `${overallDailyActual >= overallRequiredDaily ? "+" : ""}AED ${fmtK(overallDailyActual - overallRequiredDaily)}/day`, sub: overallDailyActual >= overallRequiredDaily ? "Ahead of required pace" : "Need to accelerate" },
  ]);

  y = sectionTitle(pdf, "Daily Run Rate by Supervisor", y);

  const drrRows = [...supervisorData].map(sv => {
    const dailyActual   = daysGone > 0 ? sv.mtd / daysGone : 0;
    const projected     = dailyActual * daysTotal;
    const projectedPct  = sv.target > 0 ? (projected / sv.target) * 100 : 0;
    const requiredDaily = daysRemaining > 0 ? (sv.target - sv.mtd) / daysRemaining : 0;
    const gap           = dailyActual - requiredDaily;
    const status        = projectedPct >= 100 ? "Ahead" : projectedPct >= 85 ? "On Track" : projectedPct >= 65 ? "Behind" : "Critical";
    return { ...sv, dailyActual, projected, projectedPct, requiredDaily, gap, status };
  }).sort((a, b) => b.projectedPct - a.projectedPct);

  autoTable(pdf, {
    startY: y,
    margin: { left: MARGIN, right: MARGIN },
    head: [["Supervisor", "MTD Sales", "Actual/Day", "Required/Day", "Gap/Day", "Proj. EOM", "Proj. %", "Status"]],
    body: drrRows.map(r => [
      r.name,
      fmt(r.mtd),
      fmt(Math.round(r.dailyActual)),
      fmt(Math.round(r.requiredDaily)),
      `${r.gap >= 0 ? "+" : ""}${fmt(Math.round(r.gap))}`,
      fmt(Math.round(r.projected)),
      `${r.projectedPct.toFixed(1)}%`,
      r.status,
    ]),
    foot: [[
      "TOTAL",
      fmt(overallKPIs.totalMTD),
      fmt(Math.round(overallDailyActual)),
      fmt(Math.round(overallRequiredDaily)),
      `${overallDailyActual >= overallRequiredDaily ? "+" : ""}${fmt(Math.round(overallDailyActual - overallRequiredDaily))}`,
      fmt(Math.round(overallProjected)),
      `${overallProjectedPct.toFixed(1)}%`,
      overallProjectedPct >= 100 ? "Ahead" : overallProjectedPct >= 85 ? "On Track" : overallProjectedPct >= 65 ? "Behind" : "Critical",
    ]],
    headStyles: { fillColor: BRAND_BLUE, textColor: [255, 255, 255], fontSize: 7.5, fontStyle: "bold" },
    footStyles: { fillColor: [220, 230, 245], textColor: DARK, fontSize: 7.5, fontStyle: "bold" },
    bodyStyles: { fontSize: 7.5, textColor: DARK },
    alternateRowStyles: { fillColor: LIGHT_GRAY },
    columnStyles: {
      0: { fontStyle: "bold" },
      1: { halign: "right" }, 2: { halign: "right" }, 3: { halign: "right" },
      4: { halign: "right" }, 5: { halign: "right" },
      6: { halign: "right", fontStyle: "bold" },
      7: { halign: "center" },
    },
    didParseCell: (data) => {
      if (data.section === "body") {
        if (data.column.index === 6) {
          const pct = parseFloat(String(data.cell.text[0]));
          if (!isNaN(pct)) data.cell.styles.textColor = pctRgb(pct);
        }
        if (data.column.index === 7) {
          const s = String(data.cell.text[0]);
          data.cell.styles.textColor =
            s === "Ahead" ? [16, 140, 72] :
            s === "On Track" ? [37, 99, 235] :
            s === "Behind" ? [217, 119, 6] : [220, 38, 38];
        }
        if (data.column.index === 4) {
          const v = parseFloat(String(data.cell.text[0]).replace("+", ""));
          if (!isNaN(v)) data.cell.styles.textColor = v >= 0 ? [16, 140, 72] : [220, 38, 38];
        }
      }
    },
  });

  // ── Page 3: Brand Performance ────────────────────────────────────────────
  pdf.addPage();
  drawPageHeader(pdf, "Brand Performance", reportDate, fileName);
  y = 26;

  const topBrands = [...brandData]
    .filter(b => b.target > 0)
    .sort((a, b) => b.mtd - a.mtd)
    .slice(0, 50);

  const brandsWithTarget = brandData.filter(b => b.target > 0);
  const brandsOnTrack    = brandsWithTarget.filter(b => b.pct !== null && b.pct >= 70).length;
  const brandsBehind     = brandsWithTarget.filter(b => b.pct !== null && b.pct < 50).length;
  const brandsOver100    = brandsWithTarget.filter(b => b.pct !== null && b.pct > 100).length;

  y = drawKpiStrip(pdf, y, [
    { label: "Total Brands",      value: `${brandData.length}`,          sub: "all suppliers" },
    { label: "With Target",       value: `${brandsWithTarget.length}`,   sub: "have monthly targets" },
    { label: "On Track (≥70%)",   value: `${brandsOnTrack}`,             sub: `of ${brandsWithTarget.length}` },
    { label: "Over Target (>100%)", value: `${brandsOver100}`,           sub: `${brandsBehind} behind <50%` },
  ]);

  y = sectionTitle(pdf, `Top ${topBrands.length} Brands by MTD Sales`, y);

  autoTable(pdf, {
    startY: y,
    margin: { left: MARGIN, right: MARGIN },
    head: [["Brand", "Supplier", "Target (AED)", "MTD Sales (AED)", "% Achieved"]],
    body: topBrands.map(b => [
      b.brand, b.supplier, fmt(b.target), fmt(b.mtd),
      b.pct !== null && b.target > 0 ? `${b.pct.toFixed(1)}%` : "—",
    ]),
    headStyles: { fillColor: BRAND_BLUE, textColor: [255, 255, 255], fontSize: 7.5, fontStyle: "bold" },
    bodyStyles: { fontSize: 7.5, textColor: DARK },
    alternateRowStyles: { fillColor: LIGHT_GRAY },
    columnStyles: {
      0: { fontStyle: "bold" },
      2: { halign: "right" }, 3: { halign: "right" },
      4: { halign: "right", fontStyle: "bold" },
    },
    didParseCell: (data) => {
      if (data.section === "body" && data.column.index === 4) {
        const pct = parseFloat(String(data.cell.text[0]));
        if (!isNaN(pct)) data.cell.styles.textColor = pctRgb(pct);
      }
    },
  });

  // ── Footers on all pages ───────────────────────────────────────────────
  addFooters(pdf);

  // ── Save ────────────────────────────────────────────────────────────────
  const dateSlug = reportDate.replace(/[^a-z0-9]/gi, "-");
  pdf.save(`sales-dashboard-${dateSlug}.pdf`);
}
