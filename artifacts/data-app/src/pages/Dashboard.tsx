import React, { useState, useEffect, useRef } from "react";
import {
  BarChart, Bar, XAxis, YAxis, CartesianGrid, Tooltip, Legend,
  ResponsiveContainer, Cell,
  ComposedChart, Line, PieChart, Pie, ReferenceLine
} from "recharts";
import { useExcelData, getDataDate } from "@/hooks/useExcelData";
import type { KeyAccountRow, KamRow } from "@/hooks/useSalesData";

const COLORS = {
  blue:   "hsl(211 100% 47%)",
  purple: "hsl(250 100% 68%)",
  green:  "hsl(130 100% 28%)",
  red:    "hsl(0 91% 34%)",
  amber:  "hsl(38 92% 50%)",
  teal:   "hsl(174 72% 40%)",
  indigo: "hsl(235 89% 60%)",
  slate:  "hsl(215 16% 47%)",
};

const fmt = (n: number) =>
  n >= 1_000_000 ? `${(n / 1_000_000).toFixed(1)}M` :
  n >= 1_000     ? `${(n / 1_000).toFixed(0)}K` :
  n.toFixed(0);

const fmtFull = (n: number) =>
  new Intl.NumberFormat("en-US", { maximumFractionDigits: 0 }).format(n);

// Colour helpers — all keyed against the current time-gone pace, not fixed thresholds.
// pct >= tgp  → on/ahead of pace → green
// pct >= tgp*0.5 → behind but within half-pace → amber
// pct <  tgp*0.5 → critical → red
function paceColor(pct: number, tgp: number) {
  if (pct >= tgp)       return "text-emerald-600 dark:text-emerald-400";
  if (pct >= tgp * 0.5) return "text-amber-600 dark:text-amber-400";
  return "text-red-600 dark:text-red-400";
}

function paceBg(pct: number, tgp: number) {
  if (pct >= tgp)       return "bg-emerald-500";
  if (pct >= tgp * 0.5) return "bg-amber-500";
  return "bg-red-500";
}

// Keep old names as thin wrappers so any print-only or misc reference still compiles.
const pctColor = (pct: number) => paceColor(pct, 70);
const pctBg    = (pct: number) => paceBg(pct, 70);

const bal = (target: number, mtd: number) => Math.max(0, target - mtd);

/* ── Glass bar custom shape ───────────────────────────────────────────── */
interface GlassBarProps {
  x?: number; y?: number; width?: number; height?: number; fill?: string;
}
const GlassBar = ({ x = 0, y = 0, width = 0, height = 0, fill = "#6366f1" }: GlassBarProps) => {
  const absW = Math.abs(width);
  const drawX = width < 0 ? x + width : x;
  if (!height || height <= 0 || absW < 1) return null;
  const id = `gb${fill.replace(/[^a-z0-9]/gi, "")}`;
  const r  = Math.min(4, absW / 2, height / 2);
  const sheenH = Math.min(height * 0.45, 28);
  return (
    <g>
      <defs>
        <linearGradient id={id} x1="0" y1="0" x2="0" y2="1">
          <stop offset="0%"   stopColor="#ffffff" stopOpacity={0.28} />
          <stop offset="18%"  stopColor={fill}    stopOpacity={1}    />
          <stop offset="100%" stopColor={fill}    stopOpacity={0.72} />
        </linearGradient>
        <linearGradient id={`${id}s`} x1="0" y1="0" x2="0" y2="1">
          <stop offset="0%"   stopColor="#ffffff" stopOpacity={0.42} />
          <stop offset="100%" stopColor="#ffffff" stopOpacity={0}    />
        </linearGradient>
      </defs>
      {/* body */}
      <rect x={drawX} y={y} width={absW} height={height} fill={`url(#${id})`} rx={r} ry={r} />
      {/* top sheen */}
      <rect x={drawX + 1} y={y + 1} width={Math.max(0, absW - 2)} height={sheenH} fill={`url(#${id}s)`} rx={r - 1} ry={r - 1} />
      {/* left edge highlight */}
      <rect x={drawX + 1} y={y + r} width={Math.min(2, Math.max(0, absW - 2))} height={height - r * 2} fill="white" fillOpacity={0.18} />
    </g>
  );
};

const HatchBar = (props: any) => {
  const { x, y, width, height, fill } = props;
  if (!width || !height || height <= 0) return null;
  const pid = `hatch-${Math.round(x)}-${Math.round(y)}`;
  const r = Math.min(4, width / 2, height / 2);
  return (
    <g>
      <defs>
        <pattern id={pid} patternUnits="userSpaceOnUse" width="5" height="5" patternTransform="rotate(45)">
          <line x1="0" y1="0" x2="0" y2="5" stroke={fill} strokeWidth="2.5" strokeOpacity="0.55" />
        </pattern>
      </defs>
      <rect x={x} y={y} width={width} height={height} fill={`url(#${pid})`} rx={r} ry={r} />
      <rect x={x} y={y} width={width} height={height} fill="none" stroke={fill} strokeWidth={1.5} rx={r} ry={r} strokeOpacity={0.75} />
    </g>
  );
};

interface TooltipProps {
  active?: boolean;
  payload?: Array<{ name: string; value: number; color: string }>;
  label?: string;
}

function CustomTooltip({ active, payload, label }: TooltipProps) {
  if (!active || !payload?.length) return null;
  return (
    <div className="bg-card border border-border rounded-lg px-3 py-2 text-sm">
      <p className="font-semibold text-foreground mb-1">{label}</p>
      {payload.map((p, i) => (
        <p key={i} style={{ color: p.color }}>
          {p.name}: {fmt(p.value)}
        </p>
      ))}
    </div>
  );
}

const KPI_GRAD: Record<string, string> = {
  indigo:  "from-amber-500 to-orange-700",
  blue:    "from-blue-500 to-blue-700",
  emerald: "from-emerald-500 to-emerald-700",
  slate:   "from-slate-500 to-slate-700",
  amber:   "from-amber-400 to-orange-600",
  violet:  "from-orange-500 to-red-700",
  rose:    "from-rose-500 to-rose-700",
};

function KpiCard({
  label, value, sub, accent, icon, color = "indigo",
}: {
  label: string; value: string; sub?: string; accent?: string;
  icon?: React.ReactNode;
  color?: keyof typeof KPI_GRAD;
}) {
  const grad = KPI_GRAD[color] ?? KPI_GRAD.indigo;
  return (
    <div className="bg-card border border-border rounded-xl overflow-hidden">
      <div className={`h-[3px] bg-gradient-to-r ${grad}`} />
      <div className="px-4 py-3 sm:px-5 sm:py-4 flex items-start justify-between gap-2 sm:gap-3">
        <div className="flex-1 min-w-0">
          <span className="text-[10px] sm:text-[11px] font-semibold text-muted-foreground uppercase tracking-[0.08em]">{label}</span>
          <p className={`text-xl sm:text-2xl font-extrabold mt-1 sm:mt-1.5 tabular-nums leading-tight ${accent ?? "text-foreground"}`}>{value}</p>
          {sub && <p className="text-[11px] sm:text-xs text-muted-foreground mt-1 sm:mt-1.5">{sub}</p>}
        </div>
        {icon && (
          <div className={`h-9 w-9 sm:h-11 sm:w-11 rounded-xl bg-gradient-to-br ${grad} shadow-md flex items-center justify-center flex-shrink-0`}>
            {icon}
          </div>
        )}
      </div>
    </div>
  );
}

type Tab = "overview" | "managerkpi" | "supervisors" | "brands" | "accounts";



export default function Dashboard() {
  const { data, loading, error, fileName, loadFile } = useExcelData();
  const dataDate = data ? getDataDate(data) : null;
  const [staleAlertDismissed, setStaleAlertDismissed] = useState(false);
  const fileInputRef = useRef<HTMLInputElement>(null);
  const [activeTab, setActiveTab] = useState<Tab>("overview");
  const [execFilter, setExecFilter] = useState<string>("All");
  const [execIndividual, setExecIndividual] = useState<string>("All");
  const [execPctSort, setExecPctSort] = useState<"desc" | "asc">("desc");
  const [brandSearch, setBrandSearch] = useState<string>("");
  const [brandAchievement, setBrandAchievement] = useState<string>("All");
  const [brandSortCol, setBrandSortCol] = useState<"brand" | "target" | "mtd" | "pct">("brand");
  const [brandSortDir, setBrandSortDir] = useState<"asc" | "desc">("asc");

  // ── Upload-first landing screen ──────────────────────────────────────────────
  if (!data && !loading) {
    return (
      <div className="min-h-screen flex flex-col items-center justify-center gap-6 px-6"
        style={{ background: "linear-gradient(135deg,#5c1414 0%,#a83018 50%,#d4700a 100%)" }}>
        <input ref={fileInputRef} type="file" accept=".xlsx,.xls" className="hidden"
          onChange={e => { const f = e.target.files?.[0]; if (f) void loadFile(f); e.target.value = ""; }} />

        {/* Logo */}
        <div className="h-16 w-16 rounded-2xl flex items-center justify-center"
          style={{ background: "linear-gradient(135deg,#f0a000,#c04020)", boxShadow: "0 0 28px 4px rgba(240,160,0,0.5)" }}>
          <svg xmlns="http://www.w3.org/2000/svg" className="h-8 w-8 text-white" viewBox="0 0 24 24" fill="none" stroke="currentColor" strokeWidth="2.2" strokeLinecap="round" strokeLinejoin="round">
            <polyline points="22 12 18 12 15 21 9 3 6 12 2 12"/>
          </svg>
        </div>

        <div className="text-center">
          <h1 className="text-3xl font-extrabold text-white tracking-tight" style={{ fontFamily:"'Space Grotesk',sans-serif" }}>
            Sales vs. Target Dashboard
          </h1>
          <p className="text-amber-200 text-sm mt-2">Upload your Excel file to get started</p>
        </div>

        {/* Error from bad file */}
        {error && (
          <div className="bg-red-950/60 border border-red-500/40 rounded-xl px-5 py-4 max-w-md w-full text-center">
            <p className="text-red-300 text-sm leading-relaxed">{error}</p>
          </div>
        )}

        {/* Drop zone / upload button */}
        <div
          onClick={() => fileInputRef.current?.click()}
          className="cursor-pointer border-2 border-dashed border-white/25 hover:border-amber-400/60 rounded-2xl p-10 max-w-md w-full flex flex-col items-center gap-4 transition-colors group"
          style={{ background: "rgba(255,255,255,0.04)" }}
          onDragOver={e => e.preventDefault()}
          onDrop={e => { e.preventDefault(); const f = e.dataTransfer.files[0]; if (f) void loadFile(f); }}
        >
          <div className="h-12 w-12 rounded-xl bg-amber-500/20 flex items-center justify-center group-hover:bg-amber-500/30 transition-colors">
            <svg xmlns="http://www.w3.org/2000/svg" className="h-6 w-6 text-amber-300" viewBox="0 0 24 24" fill="none" stroke="currentColor" strokeWidth="2" strokeLinecap="round" strokeLinejoin="round">
              <path d="M21 15v4a2 2 0 0 1-2 2H5a2 2 0 0 1-2-2v-4"/>
              <polyline points="17 8 12 3 7 8"/>
              <line x1="12" y1="3" x2="12" y2="15"/>
            </svg>
          </div>
          <div className="text-center">
            <p className="text-white font-semibold text-sm">Click to upload or drag &amp; drop</p>
            <p className="text-orange-200/70 text-xs mt-1">Excel files only (.xlsx, .xls)</p>
          </div>
          <div className="px-5 py-2 rounded-lg bg-amber-700 hover:bg-amber-600 text-white text-sm font-semibold transition-colors">
            Choose File
          </div>
        </div>

        <p className="text-orange-200/50 text-xs">File is read locally — nothing is uploaded to a server</p>
      </div>
    );
  }

  if (loading) {
    return (
      <div className="min-h-screen flex items-center justify-center"
        style={{ background: "linear-gradient(135deg,#5c1414 0%,#a83018 50%,#d4700a 100%)" }}>
        <div className="text-center space-y-3">
          <div className="w-8 h-8 border-2 border-amber-400 border-t-transparent rounded-full animate-spin mx-auto" />
          <p className="text-sm text-amber-200">Reading your file…</p>
        </div>
      </div>
    );
  }

  const {
    supervisorData,
    supervisorBrandSplit,
    supervisorBrandTargetSplit,
    managerData,
    keyAccountsData,
    kamData,
    brandData,
    salesExecData,
    overallKPIs,
    reportDate,
    timeGonePct,
    daysGone,
    daysTotal,
  } = data!;

  const supervisorByManager = supervisorBrandTargetSplit.map(bs => {
    const sv = supervisorData.find(s => s.name === bs.name);
    return { name: bs.name, manager: bs.manager, pct: sv?.pct ?? 0, mtd: sv?.mtd ?? 0, target: bs.total };
  });

  // Join MTD brand split (supervisorBrandSplit) with TARGET brand split, in manager order
  const brandPerfData = supervisorBrandTargetSplit
    .map(bs => {
      const splitName = bs.name;
      const ms = supervisorBrandSplit.find(s => s.name === splitName);
      if (!ms) return null;
      const indomie_pct = bs.indomie > 0 ? +(ms.indomie / bs.indomie * 100).toFixed(1) : 0;
      const other_pct   = bs.other   > 0 ? +(ms.other   / bs.other   * 100).toFixed(1) : 0;
      return { name: bs.name, manager: bs.manager, indomie_pct, other_pct, indomie_mtd: ms.indomie, other_mtd: ms.other, indomie_target: bs.indomie, other_target: bs.other };
    })
    .filter((d): d is NonNullable<typeof d> => d !== null);

  const supervisors = [...new Set(salesExecData.map(d => d.supervisor))];
  const filteredExecs = execFilter === "All"
    ? salesExecData
    : salesExecData.filter(d => d.supervisor === execFilter);
  const groupExecs = execFilter === "All"
    ? filteredExecs
    : filteredExecs.filter(d => execIndividual === "All" || d.name === execIndividual);
  const individuals = execFilter === "All"
    ? []
    : [...new Set(salesExecData.filter(d => d.supervisor === execFilter).map(d => d.name))];

  const tabs: { id: Tab; label: string }[] = [
    { id: "overview",   label: "Overview" },
    { id: "managerkpi", label: "Managers KPI" },
    { id: "supervisors",label: "Supervisors KPI" },
    { id: "accounts",   label: "Key Account Managers KPI" },
    { id: "brands",     label: "Brand Performance" },
  ];
  const tabIcons: Record<Tab, React.ReactNode> = {
    overview:    <svg xmlns="http://www.w3.org/2000/svg" className="h-3.5 w-3.5" viewBox="0 0 24 24" fill="none" stroke="currentColor" strokeWidth="2" strokeLinecap="round" strokeLinejoin="round"><rect x="3" y="3" width="7" height="7"/><rect x="14" y="3" width="7" height="7"/><rect x="14" y="14" width="7" height="7"/><rect x="3" y="14" width="7" height="7"/></svg>,
    managerkpi:  <svg xmlns="http://www.w3.org/2000/svg" className="h-3.5 w-3.5" viewBox="0 0 24 24" fill="none" stroke="currentColor" strokeWidth="2" strokeLinecap="round" strokeLinejoin="round"><path d="M17 21v-2a4 4 0 0 0-4-4H5a4 4 0 0 0-4 4v2"/><circle cx="9" cy="7" r="4"/><path d="M23 21v-2a4 4 0 0 0-3-3.87"/><path d="M16 3.13a4 4 0 0 1 0 7.75"/></svg>,
    supervisors: <svg xmlns="http://www.w3.org/2000/svg" className="h-3.5 w-3.5" viewBox="0 0 24 24" fill="none" stroke="currentColor" strokeWidth="2" strokeLinecap="round" strokeLinejoin="round"><path d="M3 9l9-7 9 7v11a2 2 0 0 1-2 2H5a2 2 0 0 1-2-2z"/><polyline points="9 22 9 12 15 12 15 22"/></svg>,
    accounts:    <svg xmlns="http://www.w3.org/2000/svg" className="h-3.5 w-3.5" viewBox="0 0 24 24" fill="none" stroke="currentColor" strokeWidth="2" strokeLinecap="round" strokeLinejoin="round"><path d="M21 16V8a2 2 0 0 0-1-1.73l-7-4a2 2 0 0 0-2 0l-7 4A2 2 0 0 0 3 8v8a2 2 0 0 0 1 1.73l7 4a2 2 0 0 0 2 0l7-4A2 2 0 0 0 21 16z"/></svg>,
    brands:      <svg xmlns="http://www.w3.org/2000/svg" className="h-3.5 w-3.5" viewBox="0 0 24 24" fill="none" stroke="currentColor" strokeWidth="2" strokeLinecap="round" strokeLinejoin="round"><path d="M20.59 13.41l-7.17 7.17a2 2 0 0 1-2.83 0L2 12V2h10l8.59 8.59a2 2 0 0 1 0 2.82z"/><line x1="7" y1="7" x2="7.01" y2="7"/></svg>,
  };

  const achievedMTD   = overallKPIs.totalMTD;
  const balancePct    = 100 - overallKPIs.achievementPct;
  const daysRemaining = daysTotal - daysGone;
  const actualDaily   = daysGone > 0 ? achievedMTD / daysGone : 0;
  const projectedSales = actualDaily * daysTotal;
  const projectedPct   = overallKPIs.totalTarget > 0
    ? (projectedSales / overallKPIs.totalTarget) * 100
    : 0;
  const requiredDaily  = daysRemaining > 0
    ? Math.max(0, overallKPIs.totalTarget - achievedMTD) / daysRemaining
    : 0;
  const runRateGap     = requiredDaily - actualDaily; // positive = need to accelerate

  // Pre-computed key account totals (used in both live table and print section)
  const kaTotalTarget: number = keyAccountsData.reduce((s, d) => s + d.target, 0);
  const kaTotalMTD:    number = keyAccountsData.reduce((s, d) => s + d.mtd, 0);
  const kaTotalBal:    number = keyAccountsData.reduce((s, d) => s + bal(d.target, d.mtd), 0);
  const kaTotalPct:    number = kaTotalTarget > 0 ? kaTotalMTD / kaTotalTarget * 100 : 0;

  // Per-supervisor month-end projection
  const supervisorWithProj = supervisorData.map(sv => ({
    ...sv,
    proj: daysGone > 0 && sv.target > 0
      ? +((sv.mtd / daysGone) * daysTotal / sv.target * 100).toFixed(1)
      : 0,
  }));
  const pieData = [
    { name: "Achieved", value: overallKPIs.achievementPct },
    { name: "Balance",  value: balancePct < 0 ? 0 : balancePct },
  ];

  const brandFiltered = brandData.filter(b => b.target > 0 || b.mtd > 0);
  const top10BrandsByTarget = [...brandFiltered]
    .sort((a, b) => b.target - a.target)   // descending → data[0] = largest → renders at top
    .slice(0, 10)
    .map(b => ({ brand: b.brand, pct: b.pct ?? 0, target: b.target, mtd: b.mtd }));

  return (
    <>
    <div className="screen-only min-h-screen bg-background">
      {/* Header */}
      <header className="header-animated px-3 sm:px-6 py-3 sm:py-5">
        <div className="max-w-[1400px] mx-auto flex items-center justify-between gap-2">
          <div className="flex items-center gap-2 sm:gap-3 min-w-0">
            {/* Icon mark */}
            <div className="h-8 w-8 sm:h-10 sm:w-10 rounded-xl flex items-center justify-center flex-shrink-0"
              style={{ background: "linear-gradient(135deg,#f0a000,#c04020)", boxShadow: "0 0 14px 2px rgba(240,160,0,0.45)" }}>
              <svg xmlns="http://www.w3.org/2000/svg" className="h-4 w-4 sm:h-5 sm:w-5 text-white" viewBox="0 0 24 24" fill="none" stroke="currentColor" strokeWidth="2.2" strokeLinecap="round" strokeLinejoin="round">
                <polyline points="22 12 18 12 15 21 9 3 6 12 2 12"/>
              </svg>
            </div>
            <div className="min-w-0">
              <h1 className="text-base sm:text-2xl font-extrabold tracking-tight leading-tight truncate"
                style={{ fontFamily: "'Space Grotesk', sans-serif", background: "linear-gradient(90deg,#fff 0%,#fcd9a0 100%)", WebkitBackgroundClip: "text", WebkitTextFillColor: "transparent" }}>
                Sales vs. Target
              </h1>
              <div className="hidden sm:flex items-center gap-2 mt-0.5">
                <span className="text-[10px] font-semibold uppercase tracking-widest text-amber-200 bg-white/10 px-2 py-0.5 rounded-full">Retail Performance</span>
                <span className="text-xs text-amber-200">{reportDate}</span>
              </div>
              <span className="sm:hidden text-[10px] text-amber-200 leading-none">{reportDate}</span>
            </div>
          </div>
          <div className="flex items-center gap-1.5 sm:gap-3 flex-shrink-0">
            {/* Hidden file input */}
            <input ref={fileInputRef} type="file" accept=".xlsx,.xls" className="hidden"
              onChange={e => { const f = e.target.files?.[0]; if (f) void loadFile(f); e.target.value = ""; }} />

            {/* Upload new file */}
            <button
              onClick={() => fileInputRef.current?.click()}
              title="Upload Excel file"
              className="h-8 px-2 sm:px-3 rounded-lg bg-white/10 border border-white/20 flex items-center gap-1 sm:gap-1.5 hover:bg-white/20 transition-colors text-xs font-medium text-white"
            >
              <svg xmlns="http://www.w3.org/2000/svg" className="h-3.5 w-3.5 flex-shrink-0" viewBox="0 0 24 24" fill="none" stroke="currentColor" strokeWidth="2" strokeLinecap="round" strokeLinejoin="round">
                <path d="M21 15v4a2 2 0 0 1-2 2H5a2 2 0 0 1-2-2v-4"/>
                <polyline points="17 8 12 3 7 8"/>
                <line x1="12" y1="3" x2="12" y2="15"/>
              </svg>
              <span className="hidden sm:inline">Upload Excel</span>
            </button>

            {/* PDF download */}
            <button
              onClick={() => window.print()}
              title="Download PDF report"
              className="h-8 px-2 sm:px-3 rounded-lg bg-white/10 border border-white/20 flex items-center gap-1 sm:gap-1.5 hover:bg-white/20 transition-colors text-xs font-medium text-white"
            >
              <svg xmlns="http://www.w3.org/2000/svg" className="h-3.5 w-3.5 flex-shrink-0" viewBox="0 0 24 24" fill="none" stroke="currentColor" strokeWidth="2" strokeLinecap="round" strokeLinejoin="round">
                <path d="M14 2H6a2 2 0 0 0-2 2v16a2 2 0 0 0 2 2h12a2 2 0 0 0 2-2V8z"/><polyline points="14 2 14 8 20 8"/>
                <line x1="12" y1="18" x2="12" y2="12"/><polyline points="9 15 12 18 15 15"/>
              </svg>
              <span className="hidden sm:inline">PDF</span>
            </button>
            {/* Time Gone — compact badge on mobile, full ring on sm+ */}
            <div className="sm:hidden flex items-center gap-1 bg-white/10 border border-white/25 rounded-lg px-2 py-1.5">
              <p className="text-sm font-extrabold text-white leading-none">{timeGonePct}%</p>
              <p className="text-[9px] text-amber-200 leading-none">gone</p>
            </div>
            <div className="hidden sm:flex items-center gap-3 bg-white/10 border border-white/25 rounded-2xl px-4 py-2.5"
              style={{ boxShadow: "0 0 18px 2px rgba(240,160,0,0.25), inset 0 1px 0 rgba(255,255,255,0.12)" }}>
              <div className="text-right">
                <p className="text-[10px] font-semibold uppercase tracking-widest text-amber-200">Time Gone</p>
                <p className="text-xl font-extrabold text-white leading-tight">{timeGonePct}%</p>
                <p className="text-[10px] text-amber-200 leading-tight">{daysGone} of {daysTotal} days</p>
              </div>
              {/* Circular progress ring */}
              <div className="relative h-12 w-12 flex-shrink-0">
                <svg viewBox="0 0 44 44" className="h-12 w-12 -rotate-90">
                  <circle cx="22" cy="22" r="18" fill="none" stroke="rgba(255,255,255,0.12)" strokeWidth="4" />
                  <circle cx="22" cy="22" r="18" fill="none"
                    stroke="url(#timeRing)" strokeWidth="4"
                    strokeLinecap="round"
                    strokeDasharray={`${2 * Math.PI * 18}`}
                    strokeDashoffset={`${2 * Math.PI * 18 * (1 - timeGonePct / 100)}`}
                    style={{ transition: "stroke-dashoffset 1s ease" }}
                  />
                  <defs>
                    <linearGradient id="timeRing" x1="0%" y1="0%" x2="100%" y2="0%">
                      <stop offset="0%" stopColor="#f0a000" />
                      <stop offset="100%" stopColor="#c04020" />
                    </linearGradient>
                  </defs>
                </svg>
                <div className="absolute inset-0 flex items-center justify-center">
                  <span className="text-[10px] font-bold text-white">{daysGone}/{daysTotal}</span>
                </div>
              </div>
            </div>
          </div>
        </div>
      </header>

      {/* ─── STALE DATA BANNER ─── */}
      {(() => {
        if (!dataDate || staleAlertDismissed) return null;
        const today = new Date();
        const todayDay  = new Date(today.getFullYear(), today.getMonth(), today.getDate());
        const dataDay   = new Date(dataDate.getFullYear(), dataDate.getMonth(), dataDate.getDate());
        const daysOld   = Math.floor((todayDay.getTime() - dataDay.getTime()) / 86_400_000);
        if (daysOld <= 1) return null;

        const monthLabel = dataDate.toLocaleString("en-US", { month: "long", year: "numeric" });
        const dateLabel  = dataDate.toLocaleString("en-US", { day: "numeric", month: "long", year: "numeric" });
        const ageLabel   = daysOld < 30 ? `${daysOld} days` : daysOld < 60 ? "1 month" : `${Math.floor(daysOld / 30)} months`;

        // Closed month = data is from a previous calendar month
        const isClosedMonth =
          dataDate.getFullYear() < today.getFullYear() ||
          (dataDate.getFullYear() === today.getFullYear() && dataDate.getMonth() < today.getMonth());

        if (isClosedMonth) {
          const ach        = overallKPIs.achievementPct;
          const achieved   = ach >= 100;
          const nearMiss   = ach >= 95 && ach < 100;
          const gapAed     = fmt(Math.abs(overallKPIs.totalTarget - overallKPIs.totalMTD));

          // Was this file uploaded on (or after) the last day of the month?
          const reportDay          = dataDate.getDate();
          const daysRemainingAtReport = daysTotal - reportDay;
          const isFullMonthData    = daysRemainingAtReport <= 1;

          const bannerBg   = isFullMonthData
            ? (achieved ? "bg-emerald-50 border-emerald-200" : nearMiss ? "bg-amber-50 border-amber-200" : "bg-red-50 border-red-200")
            : "bg-slate-50 border-slate-200";
          const iconRing   = isFullMonthData
            ? (achieved ? "bg-emerald-100 border-emerald-300" : nearMiss ? "bg-amber-100 border-amber-300" : "bg-red-100 border-red-300")
            : "bg-slate-100 border-slate-300";
          const iconColor  = isFullMonthData
            ? (achieved ? "text-emerald-600" : nearMiss ? "text-amber-600" : "text-red-600")
            : "text-slate-500";
          const titleColor = isFullMonthData
            ? (achieved ? "text-emerald-800" : nearMiss ? "text-amber-800" : "text-red-800")
            : "text-slate-700";
          const bodyColor  = isFullMonthData
            ? (achieved ? "text-emerald-700" : nearMiss ? "text-amber-700" : "text-red-700")
            : "text-slate-600";
          const dismissColor = isFullMonthData
            ? (achieved ? "text-emerald-400 hover:text-emerald-600" : nearMiss ? "text-amber-400 hover:text-amber-600" : "text-red-400 hover:text-red-600")
            : "text-slate-400 hover:text-slate-600";

          const title = isFullMonthData
            ? (achieved
                ? `${monthLabel} — Month Closed · Target Achieved ✓`
                : nearMiss
                ? `${monthLabel} — Month Closed · Target Narrowly Missed`
                : `${monthLabel} — Month Closed · Below Target`)
            : `${monthLabel} — Month Closed · Partial data (day ${reportDay} of ${daysTotal})`;

          const body = isFullMonthData
            ? (achieved
                ? `Final result: ${ach.toFixed(1)}% achieved — AED ${fmt(overallKPIs.totalMTD)} delivered against AED ${fmt(overallKPIs.totalTarget)} target. Strong month for the team.`
                : nearMiss
                ? `Final result: ${ach.toFixed(1)}% achieved — AED ${gapAed} short of the AED ${fmt(overallKPIs.totalTarget)} target. Close, but a gap to close next month.`
                : `Final result: ${ach.toFixed(1)}% achieved — AED ${gapAed} gap against AED ${fmt(overallKPIs.totalTarget)} target. This month is now closed; focus on recovery in the current period.`)
            : `Data as of ${dateLabel} (${daysRemainingAtReport} day${daysRemainingAtReport !== 1 ? 's' : ''} were still remaining). ${ach.toFixed(1)}% achieved at that point — the month has since closed. Upload the final month-end file for definitive results.`;

          const icon = achieved
            ? <svg xmlns="http://www.w3.org/2000/svg" className={`h-4 w-4 ${iconColor}`} viewBox="0 0 24 24" fill="none" stroke="currentColor" strokeWidth="2.5" strokeLinecap="round" strokeLinejoin="round"><polyline points="20 6 9 17 4 12"/></svg>
            : <svg xmlns="http://www.w3.org/2000/svg" className={`h-4 w-4 ${iconColor}`} viewBox="0 0 24 24" fill="none" stroke="currentColor" strokeWidth="2" strokeLinecap="round" strokeLinejoin="round"><circle cx="12" cy="12" r="10"/><line x1="12" y1="8" x2="12" y2="12"/><line x1="12" y1="16" x2="12.01" y2="16"/></svg>;

          return (
            <div className={`${bannerBg} border-b`}>
              <div className="max-w-[1400px] mx-auto px-4 sm:px-6 py-3 flex items-start gap-3">
                <div className="flex-shrink-0 mt-0.5">
                  <div className={`h-8 w-8 rounded-full ${iconRing} border flex items-center justify-center`}>{icon}</div>
                </div>
                <div className="flex-1 min-w-0">
                  <p className={`text-sm font-semibold ${titleColor}`}>{title}</p>
                  <p className={`text-xs ${bodyColor} mt-0.5 leading-snug`}>{body}</p>
                </div>
                <button onClick={() => setStaleAlertDismissed(true)} className={`flex-shrink-0 ${dismissColor} transition-colors mt-0.5`} aria-label="Dismiss">
                  <svg xmlns="http://www.w3.org/2000/svg" className="h-4 w-4" viewBox="0 0 24 24" fill="none" stroke="currentColor" strokeWidth="2.5" strokeLinecap="round" strokeLinejoin="round"><line x1="18" y1="6" x2="6" y2="18"/><line x1="6" y1="6" x2="18" y2="18"/></svg>
                </button>
              </div>
            </div>
          );
        }

        // Current month but stale — original warning
        return (
          <div className="bg-amber-50 border-b border-amber-200">
            <div className="max-w-[1400px] mx-auto px-4 sm:px-6 py-3 flex items-start gap-3">
              <div className="flex-shrink-0 mt-0.5">
                <div className="h-8 w-8 rounded-full bg-amber-100 border border-amber-300 flex items-center justify-center">
                  <svg xmlns="http://www.w3.org/2000/svg" className="h-4 w-4 text-amber-600" viewBox="0 0 24 24" fill="none" stroke="currentColor" strokeWidth="2" strokeLinecap="round" strokeLinejoin="round">
                    <circle cx="12" cy="12" r="10"/><line x1="12" y1="8" x2="12" y2="12"/><line x1="12" y1="16" x2="12.01" y2="16"/>
                  </svg>
                </div>
              </div>
              <div className="flex-1 min-w-0">
                <p className="text-sm font-semibold text-amber-800">You are viewing data from {dateLabel}</p>
                <p className="text-xs text-amber-700 mt-0.5 leading-snug">
                  This report is <strong>{ageLabel} old</strong>. Targets accumulate over time, so achievement percentages and gap-vs-target figures will appear worse than actual performance at that date. Upload the latest file for accurate insights.
                </p>
              </div>
              <button onClick={() => setStaleAlertDismissed(true)} className="flex-shrink-0 text-amber-500 hover:text-amber-700 transition-colors mt-0.5" aria-label="Dismiss">
                <svg xmlns="http://www.w3.org/2000/svg" className="h-4 w-4" viewBox="0 0 24 24" fill="none" stroke="currentColor" strokeWidth="2.5" strokeLinecap="round" strokeLinejoin="round"><line x1="18" y1="6" x2="6" y2="18"/><line x1="6" y1="6" x2="18" y2="18"/></svg>
              </button>
            </div>
          </div>
        );
      })()}

      {/* ─── EXECUTIVE ALERT STRIP ─── (desktop only) */}
      <div className="hidden sm:block">
      {(() => {
        const atRiskSupervisors = supervisorData.filter(s => s.pct < timeGonePct - 10);
        const topPerformer      = [...supervisorData].sort((a,b) => b.pct - a.pct)[0];
        const bottomPerformer   = [...supervisorData].sort((a,b) => a.pct - b.pct)[0];
        const overallBehind     = overallKPIs.achievementPct < timeGonePct;
        const gapPts            = Math.abs(overallKPIs.achievementPct - timeGonePct).toFixed(1);
        const alerts: { type: "danger"|"warn"|"good"; text: string }[] = [];
        if (overallBehind) alerts.push({ type: "danger", text: `Overall behind pace by ${gapPts}% — needs AED ${fmt(requiredDaily)}/day to recover` });
        else               alerts.push({ type: "good",   text: `Overall on track — ${gapPts}% ahead of ${timeGonePct}% pace` });
        if (atRiskSupervisors.length) {
          const names = atRiskSupervisors.map(s => s.name);
          const shown = names.slice(0, 3).join(", ") + (names.length > 3 ? ` +${names.length - 3} more` : "");
          alerts.push({ type: "warn", text: `${atRiskSupervisors.length} supervisor${atRiskSupervisors.length > 1 ? "s" : ""} behind: ${shown}` });
        }
        if (topPerformer)
          alerts.push({ type: "good", text: `Top performer: ${topPerformer.name} at ${topPerformer.pct.toFixed(1)}%` });
        if (bottomPerformer && bottomPerformer.name !== topPerformer?.name)
          alerts.push({ type: "danger", text: `Most at risk: ${bottomPerformer.name} at ${bottomPerformer.pct.toFixed(1)}% (${(timeGonePct - bottomPerformer.pct).toFixed(1)}% below pace)` });
        const iconMap = {
          danger: <svg xmlns="http://www.w3.org/2000/svg" className="h-3.5 w-3.5 shrink-0" viewBox="0 0 24 24" fill="none" stroke="currentColor" strokeWidth="2.5" strokeLinecap="round" strokeLinejoin="round"><path d="M10.29 3.86L1.82 18a2 2 0 0 0 1.71 3h16.94a2 2 0 0 0 1.71-3L13.71 3.86a2 2 0 0 0-3.42 0z"/><line x1="12" y1="9" x2="12" y2="13"/><line x1="12" y1="17" x2="12.01" y2="17"/></svg>,
          warn:   <svg xmlns="http://www.w3.org/2000/svg" className="h-3.5 w-3.5 shrink-0" viewBox="0 0 24 24" fill="none" stroke="currentColor" strokeWidth="2.5" strokeLinecap="round" strokeLinejoin="round"><circle cx="12" cy="12" r="10"/><line x1="12" y1="8" x2="12" y2="12"/><line x1="12" y1="16" x2="12.01" y2="16"/></svg>,
          good:   <svg xmlns="http://www.w3.org/2000/svg" className="h-3.5 w-3.5 shrink-0" viewBox="0 0 24 24" fill="none" stroke="currentColor" strokeWidth="2.5" strokeLinecap="round" strokeLinejoin="round"><polyline points="20 6 9 17 4 12"/></svg>,
        };
        const colorMap = {
          danger: "bg-red-50 border-red-200 text-red-700 dark:bg-red-950/40 dark:border-red-900 dark:text-red-400",
          warn:   "bg-amber-50 border-amber-200 text-amber-700 dark:bg-amber-950/40 dark:border-amber-900 dark:text-amber-400",
          good:   "bg-emerald-50 border-emerald-200 text-emerald-700 dark:bg-emerald-950/40 dark:border-emerald-900 dark:text-emerald-400",
        };
        return (
          <div className="border-b border-border bg-slate-50 dark:bg-slate-900/60">
            <div className="max-w-[1400px] mx-auto px-6 py-3 flex items-start gap-4">
              {/* Label */}
              <div className="flex items-center gap-2.5 shrink-0 pt-2">
                <div className="flex flex-col items-center gap-0.5">
                  <svg xmlns="http://www.w3.org/2000/svg" className="h-3.5 w-3.5 text-yellow-400 bell-ring" viewBox="0 0 24 24" fill="none" stroke="currentColor" strokeWidth="2" strokeLinecap="round" strokeLinejoin="round"><path d="M18 8A6 6 0 0 0 6 8c0 7-3 9-3 9h18s-3-2-3-9"/><path d="M13.73 21a2 2 0 0 1-3.46 0"/></svg>
                </div>
                <span className="text-[10px] font-extrabold tracking-[0.12em] uppercase text-slate-500 whitespace-nowrap">Executive<br/>Alerts</span>
                <div className="w-px self-stretch bg-slate-200 dark:bg-slate-700 mx-1" />
              </div>
              {/* Alert cards grid — equal-width columns, sorted good → warn → danger */}
              <div className="flex-1 grid grid-cols-2 gap-2">
                {[...alerts].sort((a, b) => ({good:0,warn:1,danger:2}[a.type] - {good:0,warn:1,danger:2}[b.type])).map((a, i) => (
                  <div key={i} className={`flex items-start gap-2 px-3 py-2 rounded-lg border text-xs font-medium leading-snug ${colorMap[a.type]}`}>
                    <span className="mt-0.5 shrink-0">{iconMap[a.type]}</span>
                    <span>{a.text}</span>
                  </div>
                ))}
              </div>
            </div>
          </div>
        );
      })()}
      </div>

      {/* ─── MOBILE TAB GRID (xs only) ─── */}
      <div className="sm:hidden border-b border-border bg-white px-3 pt-3 pb-2">
        <div className="grid grid-cols-2 gap-2">
          {[
            { id: "overview"   as Tab, label: "Overview",     short: "Overview" },
            { id: "managerkpi" as Tab, label: "Managers KPI", short: "Managers KPI" },
            { id: "supervisors"as Tab, label: "Supervisors",  short: "Supervisors KPI" },
            { id: "accounts"   as Tab, label: "KA Managers",  short: "KA Managers KPI" },
            { id: "brands"     as Tab, label: "Brands",       short: "Brands" },
          ].map(t => (
            <button
              key={t.id}
              onClick={() => setActiveTab(t.id)}
              className={`flex items-center gap-2 px-3 py-2.5 rounded-xl text-xs font-semibold transition-all ${
                activeTab === t.id
                  ? "text-white shadow-sm"
                  : "bg-muted text-muted-foreground hover:text-foreground"
              }`}
              style={activeTab === t.id ? { background: "linear-gradient(135deg,#8b2020,#c04020 50%,#e89010)" } : undefined}
            >
              <span className="flex-shrink-0">{tabIcons[t.id]}</span>
              <span className="truncate">{t.short}</span>
            </button>
          ))}
        </div>
      </div>

      {/* ─── DESKTOP TAB STRIP (sm+) ─── */}
      <div className="hidden sm:block border-b border-slate-200 bg-slate-50 sticky top-0 z-30 shadow-sm">
        <div className="max-w-[1400px] mx-auto px-6 flex">
          {tabs.map(t => (
            <button
              key={t.id}
              onClick={() => setActiveTab(t.id)}
              className={`px-5 py-3.5 text-sm font-medium border-b-2 transition-colors flex items-center gap-1.5 whitespace-nowrap ${
                activeTab === t.id
                  ? "border-transparent text-amber-700 bg-white"
                  : "border-transparent text-slate-500 hover:text-slate-800 hover:bg-white/70"
              }`}
              style={activeTab === t.id ? { borderBottomColor: "#c04020", borderBottomWidth: "2px" } : undefined}
            >
              {tabIcons[t.id]}
              {t.label}
            </button>
          ))}
        </div>
      </div>

      <main className="max-w-[1400px] mx-auto px-3 sm:px-6 py-4 sm:py-6 space-y-4 sm:space-y-6">

        {/* ─── OVERVIEW TAB ─── */}
        {activeTab === "overview" && (
          <>
            {/* KPI Cards */}
            <div className="grid grid-cols-2 sm:grid-cols-4 gap-4">
              {/* Total Target */}
              <div className="bg-card border border-border rounded-xl p-3 sm:p-5 flex flex-col gap-1.5 sm:gap-2 border-l-4 border-l-slate-400 relative overflow-hidden">
                <div className="absolute top-2 right-2 sm:top-3 sm:right-3 h-7 w-7 sm:h-8 sm:w-8 rounded-lg bg-slate-100 flex items-center justify-center">
                  <svg xmlns="http://www.w3.org/2000/svg" className="h-3.5 w-3.5 sm:h-4 sm:w-4 text-slate-500" viewBox="0 0 24 24" fill="none" stroke="currentColor" strokeWidth="2" strokeLinecap="round" strokeLinejoin="round"><circle cx="12" cy="12" r="10"/><circle cx="12" cy="12" r="6"/><circle cx="12" cy="12" r="2"/></svg>
                </div>
                <span className="text-[10px] font-semibold uppercase tracking-widest text-muted-foreground">Total Target</span>
                <span className="text-lg sm:text-2xl font-bold text-foreground leading-tight">AED {fmt(overallKPIs.totalTarget)}</span>
                <span className="text-xs text-muted-foreground">June 2026</span>
              </div>
              {/* MTD Sales */}
              <div className="bg-card border border-border rounded-xl p-3 sm:p-5 flex flex-col gap-1.5 sm:gap-2 border-l-4 border-l-blue-500 relative overflow-hidden">
                <div className="absolute top-2 right-2 sm:top-3 sm:right-3 h-7 w-7 sm:h-8 sm:w-8 rounded-lg bg-blue-50 flex items-center justify-center">
                  <svg xmlns="http://www.w3.org/2000/svg" className="h-3.5 w-3.5 sm:h-4 sm:w-4 text-blue-500" viewBox="0 0 24 24" fill="none" stroke="currentColor" strokeWidth="2" strokeLinecap="round" strokeLinejoin="round"><polyline points="23 6 13.5 15.5 8.5 10.5 1 18"/><polyline points="17 6 23 6 23 12"/></svg>
                </div>
                <span className="text-[10px] font-semibold uppercase tracking-widest text-muted-foreground">MTD Sales</span>
                <span className="text-lg sm:text-2xl font-bold text-blue-600 leading-tight">AED {fmt(achievedMTD)}</span>
                <span className="text-xs text-muted-foreground">as of {reportDate}</span>
              </div>
              {/* % Achieved */}
              <div className="bg-card border border-border rounded-xl p-3 sm:p-5 flex flex-col gap-1.5 sm:gap-2 border-l-4 relative overflow-hidden"
                style={{ borderLeftColor: overallKPIs.achievementPct >= timeGonePct ? "#10b981" : overallKPIs.achievementPct >= timeGonePct * 0.5 ? "#f59e0b" : "#ef4444" }}>
                <div className="absolute top-2 right-2 sm:top-3 sm:right-3 h-7 w-7 sm:h-8 sm:w-8 rounded-lg bg-amber-50 flex items-center justify-center">
                  <svg xmlns="http://www.w3.org/2000/svg" className="h-3.5 w-3.5 sm:h-4 sm:w-4 text-amber-600" viewBox="0 0 24 24" fill="none" stroke="currentColor" strokeWidth="2" strokeLinecap="round" strokeLinejoin="round"><line x1="18" y1="20" x2="18" y2="10"/><line x1="12" y1="20" x2="12" y2="4"/><line x1="6" y1="20" x2="6" y2="14"/></svg>
                </div>
                <span className="text-[10px] font-semibold uppercase tracking-widest text-muted-foreground">% Achieved</span>
                <span className={`text-lg sm:text-2xl font-bold leading-tight ${paceColor(overallKPIs.achievementPct, timeGonePct)}`}>{overallKPIs.achievementPct.toFixed(1)}%</span>
                <span className="text-xs text-muted-foreground">vs. {timeGonePct}% time gone</span>
                <div className="h-1 rounded-full bg-muted overflow-hidden mt-1">
                  <div className={`h-full rounded-full ${paceBg(overallKPIs.achievementPct, timeGonePct)}`} style={{ width: `${Math.min(overallKPIs.achievementPct, 100)}%` }} />
                </div>
              </div>
              {/* Balance to Go */}
              <div className="bg-card border border-border rounded-xl p-3 sm:p-5 flex flex-col gap-1.5 sm:gap-2 border-l-4 border-l-amber-500 relative overflow-hidden">
                <div className="absolute top-2 right-2 sm:top-3 sm:right-3 h-7 w-7 sm:h-8 sm:w-8 rounded-lg bg-amber-50 flex items-center justify-center">
                  <svg xmlns="http://www.w3.org/2000/svg" className="h-3.5 w-3.5 sm:h-4 sm:w-4 text-amber-500" viewBox="0 0 24 24" fill="none" stroke="currentColor" strokeWidth="2" strokeLinecap="round" strokeLinejoin="round"><path d="M12 22V12"/><path d="m17 7-5-5-5 5"/><path d="M5 22h14"/></svg>
                </div>
                <span className="text-[10px] font-semibold uppercase tracking-widest text-muted-foreground">Balance to Go</span>
                <span className="text-lg sm:text-2xl font-bold text-amber-600 leading-tight">AED {fmt(bal(overallKPIs.totalTarget, achievedMTD))}</span>
                <span className="text-xs text-muted-foreground">in {daysTotal - daysGone} days remaining</span>
              </div>
            </div>

            {/* Month-End Projection */}
            <div className="bg-card border border-border rounded-xl overflow-hidden">
              {/* Section header */}
              <div className="flex items-center justify-between px-5 py-3.5 border-b border-border"
                style={{ background: "linear-gradient(90deg, #fffbf5 0%, #fff3e0 100%)" }}>
                <div className="flex items-center gap-2">
                  <div className="h-6 w-6 rounded-md shadow-sm flex items-center justify-center" style={{ background: "linear-gradient(135deg,#f0a000,#c04020)" }}>
                    <svg xmlns="http://www.w3.org/2000/svg" className="h-3.5 w-3.5 text-white" viewBox="0 0 24 24" fill="none" stroke="currentColor" strokeWidth="2.5" strokeLinecap="round" strokeLinejoin="round"><polyline points="22 12 18 12 15 21 9 3 6 12 2 12"/></svg>
                  </div>
                  <h2 className="text-sm font-semibold text-foreground">Month-End Projection</h2>
                </div>
                <span className="text-xs text-muted-foreground">Based on {daysGone}-day average · {daysRemaining} days remaining</span>
              </div>
              <div className="grid grid-cols-2 lg:grid-cols-4">
                {/* Projected sales */}
                <div className="p-4 sm:p-5 border-r border-b lg:border-b-0 border-border">
                  <div className="flex items-center gap-1.5 mb-2">
                    <div className={`h-1.5 w-1.5 rounded-full ${projectedPct >= 100 ? "bg-emerald-500" : projectedPct >= 80 ? "bg-amber-500" : "bg-red-500"}`} />
                    <p className="text-[10px] font-semibold uppercase tracking-widest text-muted-foreground">Projected Month-End</p>
                  </div>
                  <p className={`text-2xl font-bold ${projectedPct >= 100 ? "text-emerald-600" : projectedPct >= 80 ? "text-amber-600" : "text-red-600"}`}>
                    {projectedPct.toFixed(1)}%
                  </p>
                  <p className="text-sm font-medium text-foreground mt-0.5">AED {fmt(projectedSales)}</p>
                  <p className="text-xs text-muted-foreground mt-1.5">
                    {projectedPct >= 100
                      ? `▲ On track to exceed by AED ${fmt(projectedSales - overallKPIs.totalTarget)}`
                      : `▼ Short by AED ${fmt(overallKPIs.totalTarget - projectedSales)}`}
                  </p>
                </div>
                {/* Required daily */}
                <div className="p-4 sm:p-5 border-b lg:border-b-0 lg:border-r border-border">
                  <div className="flex items-center gap-1.5 mb-2">
                    <div className="h-1.5 w-1.5 rounded-full bg-slate-400" />
                    <p className="text-[10px] font-semibold uppercase tracking-widest text-muted-foreground">Required Daily Rate</p>
                  </div>
                  <p className="text-2xl font-bold text-foreground">AED {fmt(requiredDaily)}</p>
                  <p className="text-xs text-muted-foreground mt-1.5">to hit 100% in {daysRemaining} days</p>
                </div>
                {/* Actual daily */}
                <div className="p-4 sm:p-5 border-r border-border">
                  <div className="flex items-center gap-1.5 mb-2">
                    <div className="h-1.5 w-1.5 rounded-full bg-blue-500" />
                    <p className="text-[10px] font-semibold uppercase tracking-widest text-muted-foreground">Actual Daily Average</p>
                  </div>
                  <p className="text-2xl font-bold text-blue-600">AED {fmt(actualDaily)}</p>
                  <p className="text-xs text-muted-foreground mt-1.5">over {daysGone} days so far</p>
                </div>
                {/* Gap */}
                <div className="p-4 sm:p-5">
                  <div className="flex items-center gap-1.5 mb-2">
                    <div className={`h-1.5 w-1.5 rounded-full ${runRateGap <= 0 ? "bg-emerald-500" : "bg-red-500"}`} />
                    <p className="text-[10px] font-semibold uppercase tracking-widest text-muted-foreground">Daily Gap</p>
                  </div>
                  <p className={`text-2xl font-bold ${runRateGap <= 0 ? "text-emerald-600" : "text-red-600"}`}>
                    {runRateGap <= 0 ? "▲" : "▼"} AED {fmt(Math.abs(runRateGap))}
                  </p>
                  <p className="text-xs text-muted-foreground mt-1.5">
                    {runRateGap <= 0 ? "above required pace" : "extra per day needed"}
                  </p>
                </div>
              </div>
            </div>

            {/* Achievement Gauge + Supervisor Bar */}
            <div className="grid grid-cols-1 lg:grid-cols-3 gap-4">
              {/* Donut */}
              <div className="relative bg-card border border-border rounded-xl p-4 flex flex-col items-center justify-center overflow-hidden">
                <div className="flex items-center gap-2 mb-2 self-start z-10">
                  <div className="h-7 w-7 rounded-lg shadow-md flex items-center justify-center flex-shrink-0" style={{ background: "linear-gradient(135deg,#f0a000,#c04020)" }}>
                    <svg xmlns="http://www.w3.org/2000/svg" className="h-3.5 w-3.5 text-white" viewBox="0 0 24 24" fill="none" stroke="currentColor" strokeWidth="2" strokeLinecap="round" strokeLinejoin="round"><path d="M12 2l3.09 6.26L22 9.27l-5 4.87 1.18 6.88L12 17.77l-6.18 3.25L7 14.14 2 9.27l6.91-1.01L12 2z"/></svg>
                  </div>
                  <h2 className="text-sm font-semibold text-muted-foreground">Overall Achievement</h2>
                </div>
                <div className="relative flex items-center justify-center z-10" style={{ height: 190, width: "100%" }}>
                  <svg width="190" height="190" viewBox="0 0 190 190" className="absolute">
                    <defs>
                      <linearGradient id="arcGrad" x1="0%" y1="0%" x2="100%" y2="100%">
                        <stop offset="0%"   stopColor="#f0a000" />
                        <stop offset="50%"  stopColor="#c04020" />
                        <stop offset="100%" stopColor="#8b2020" />
                      </linearGradient>
                      <linearGradient id="sheenGrad" x1="0%" y1="0%" x2="100%" y2="0%">
                        <stop offset="0%"   stopColor="white" stopOpacity="0" />
                        <stop offset="50%"  stopColor="white" stopOpacity="0.55" />
                        <stop offset="100%" stopColor="white" stopOpacity="0" />
                      </linearGradient>
                      <filter id="arcGlow">
                        <feGaussianBlur stdDeviation="3" result="blur"/>
                        <feMerge><feMergeNode in="blur"/><feMergeNode in="SourceGraphic"/></feMerge>
                      </filter>
                    </defs>
                    {/* track */}
                    <circle cx="95" cy="95" r="74" fill="none" stroke="hsl(214 32% 88%)" strokeWidth="16" />
                    {/* progress */}
                    <circle
                      cx="95" cy="95" r="74"
                      fill="none"
                      stroke="url(#arcGrad)"
                      strokeWidth="16"
                      strokeDasharray={`${2 * Math.PI * 74 * Math.min(overallKPIs.achievementPct, 100) / 100} ${2 * Math.PI * 74}`}
                      strokeLinecap="round"
                      transform="rotate(-90 95 95)"
                      filter="url(#arcGlow)"
                    />
                    {/* shimmer — small bright segment travelling the full arc */}
                    <circle
                      cx="95" cy="95" r="74"
                      fill="none"
                      stroke="url(#sheenGrad)"
                      strokeWidth="18"
                      strokeLinecap="round"
                      strokeDasharray="52 413"
                      className="arc-shimmer"
                    />
                  </svg>
                  <div className="flex flex-col items-center justify-center z-10">
                    <span className="text-4xl font-extrabold text-foreground tracking-tight">{overallKPIs.achievementPct.toFixed(1)}%</span>
                    <span className="text-xs font-medium text-muted-foreground mt-0.5 tracking-widest uppercase">achieved</span>
                  </div>
                </div>
                <div className="grid grid-cols-2 gap-3 w-full mt-2 z-10">
                  <div className="bg-muted rounded-lg p-2 text-center">
                    <p className="text-xs text-muted-foreground">MTD Sales</p>
                    <p className="text-sm font-bold text-foreground">AED {fmt(achievedMTD)}</p>
                  </div>
                  <div className="bg-muted rounded-lg p-2 text-center">
                    <p className="text-xs text-muted-foreground">Balance</p>
                    <p className="text-sm font-bold text-amber-600">AED {fmt(bal(overallKPIs.totalTarget, achievedMTD))}</p>
                  </div>
                </div>
              </div>

              {/* Supervisor Target vs MTD */}
              <div className="lg:col-span-2 bg-card border border-border rounded-xl overflow-hidden">
                <div className="px-4 py-3.5 border-b border-border bg-gradient-to-r from-amber-50 to-orange-50/40 flex items-center gap-2.5">
                  <div className="h-7 w-7 rounded-lg shadow-sm flex items-center justify-center flex-shrink-0" style={{ background: "linear-gradient(135deg,#f0a000,#c04020)" }}>
                    <svg xmlns="http://www.w3.org/2000/svg" className="h-3.5 w-3.5 text-white" viewBox="0 0 24 24" fill="none" stroke="currentColor" strokeWidth="2" strokeLinecap="round" strokeLinejoin="round"><path d="M17 21v-2a4 4 0 0 0-4-4H5a4 4 0 0 0-4 4v2"/><circle cx="9" cy="7" r="4"/><path d="M23 21v-2a4 4 0 0 0-3-3.87"/><path d="M16 3.13a4 4 0 0 1 0 7.75"/></svg>
                  </div>
                  <h2 className="text-sm font-semibold text-foreground tracking-tight">Manager: Target vs MTD Sales</h2>
                </div>
                <div className="p-4">
                <ResponsiveContainer width="100%" height={180}>
                  <BarChart data={[...managerData].sort((a, b) => b.target - a.target)} barSize={28} barGap={4}>
                    <CartesianGrid strokeDasharray="3 3" stroke="hsl(214 32% 88%)" vertical={false} />
                    <XAxis dataKey="name" tick={{ fontSize: 12 }} tickLine={false} axisLine={false} />
                    <YAxis tickFormatter={fmt} tick={{ fontSize: 11 }} tickLine={false} axisLine={false} width={48} />
                    <Tooltip content={<CustomTooltip />} />
                    <Legend wrapperStyle={{ fontSize: 12 }} />
                    <Bar dataKey="target" name="Target" fill={COLORS.slate} shape={<GlassBar />} />
                    <Bar dataKey="mtd"    name="MTD Sales" fill={COLORS.blue}  shape={<GlassBar />} />
                  </BarChart>
                </ResponsiveContainer>
                </div>
              </div>
            </div>

            {/* Achievement % Ranking */}
            <div className="bg-card border border-border rounded-xl overflow-hidden">
              <div className="px-5 py-3.5 border-b border-border bg-gradient-to-r from-amber-50 to-orange-50/40 flex items-center gap-2.5">
                <div className="h-7 w-7 rounded-lg shadow-sm flex items-center justify-center flex-shrink-0" style={{ background: "linear-gradient(135deg,#f0a000,#c04020)" }}>
                  <svg xmlns="http://www.w3.org/2000/svg" className="h-3.5 w-3.5 text-white" viewBox="0 0 24 24" fill="none" stroke="currentColor" strokeWidth="2" strokeLinecap="round" strokeLinejoin="round"><line x1="18" y1="20" x2="18" y2="10"/><line x1="12" y1="20" x2="12" y2="4"/><line x1="6" y1="20" x2="6" y2="14"/></svg>
                </div>
                <h2 className="text-sm font-semibold text-foreground tracking-tight">Achievement % by Supervisor</h2>
              </div>
              <div className="p-5">
              <div className="grid grid-cols-1 sm:grid-cols-2 lg:grid-cols-3 gap-3">
                {[...supervisorData]
                  .sort((a, b) => b.pct - a.pct)
                  .map(sv => (
                  <div key={sv.name} className="flex flex-col gap-1">
                    <div className="flex items-center justify-between">
                      <span className="text-sm font-medium text-foreground">{sv.name}</span>
                      <span className={`text-sm font-bold ${paceColor(sv.pct, timeGonePct)}`}>{sv.pct.toFixed(1)}%</span>
                    </div>
                    <div className="h-2 bg-muted rounded-full overflow-hidden">
                      <div
                        className={`h-full rounded-full transition-all ${paceBg(sv.pct, timeGonePct)}`}
                        style={{ width: `${Math.min(sv.pct, 100)}%` }}
                      />
                    </div>
                    <div className="flex justify-between text-xs text-muted-foreground">
                      <span>MTD: AED {fmt(sv.mtd)}</span>
                      <span>Tgt: AED {fmt(sv.target)}</span>
                    </div>
                  </div>
                ))}
              </div>
              </div>
            </div>

            {/* Key Accounts summary */}
            <div className="bg-card border border-border rounded-xl overflow-hidden">
              {/* Card header */}
              <div className="px-5 py-3.5 border-b border-border bg-gradient-to-r from-emerald-50 to-teal-50/40 flex items-center justify-between">
                <div className="flex items-center gap-2.5">
                  <div className="h-7 w-7 rounded-lg bg-gradient-to-br from-emerald-500 to-emerald-700 shadow-sm flex items-center justify-center flex-shrink-0">
                    <svg xmlns="http://www.w3.org/2000/svg" className="h-3.5 w-3.5 text-white" viewBox="0 0 24 24" fill="none" stroke="currentColor" strokeWidth="2" strokeLinecap="round" strokeLinejoin="round"><path d="M21 16V8a2 2 0 0 0-1-1.73l-7-4a2 2 0 0 0-2 0l-7 4A2 2 0 0 0 3 8v8a2 2 0 0 0 1 1.73l7 4a2 2 0 0 0 2 0l7-4A2 2 0 0 0 21 16z"/></svg>
                  </div>
                  <h2 className="text-sm font-semibold text-foreground tracking-tight">Key Account Managers: Target vs MTD Sales</h2>
                </div>
                <div className="flex items-center gap-1.5 bg-slate-100 dark:bg-slate-800 rounded-full px-3 py-1">
                  <svg xmlns="http://www.w3.org/2000/svg" className="h-3 w-3 text-slate-500" viewBox="0 0 24 24" fill="none" stroke="currentColor" strokeWidth="2" strokeLinecap="round" strokeLinejoin="round"><circle cx="12" cy="12" r="10"/><polyline points="12 6 12 12 16 14"/></svg>
                  <span className="text-[11px] font-semibold text-slate-600 dark:text-slate-300">Pace: {timeGonePct}%</span>
                  <span className="text-[10px] text-slate-400">{daysGone}/{daysTotal} days</span>
                </div>
              </div>

              <div className="p-4 sm:p-5 space-y-4 sm:space-y-5">
                {/* KAM summary chips */}
                <div className="grid grid-cols-1 sm:grid-cols-2 gap-3 sm:gap-4">
                  {kamData.map((kam, idx) => {
                    const isOnPace = kam.pct >= timeGonePct;
                    const avatarGrads = ["from-amber-500 to-orange-700", "from-orange-500 to-red-700"];
                    const accentGrad = isOnPace
                      ? "from-emerald-400 to-teal-500"
                      : kam.pct >= timeGonePct * 0.5 ? "from-amber-400 to-orange-500" : "from-red-400 to-red-600";
                    return (
                      <div key={kam.name} className="border border-border rounded-xl overflow-hidden bg-gradient-to-br from-slate-50/60 to-white dark:from-slate-900/40 dark:to-card">
                        <div className={`h-[3px] bg-gradient-to-r ${accentGrad}`} />
                        <div className="p-4">
                          <div className="flex items-center gap-3 mb-3">
                            <div className={`h-9 w-9 rounded-xl bg-gradient-to-br ${avatarGrads[idx]} shadow-sm flex items-center justify-center flex-shrink-0`}>
                              <span className="text-white font-bold">{kam.name.charAt(0)}</span>
                            </div>
                            <div className="flex-1 min-w-0">
                              <p className="text-[11px] font-bold text-muted-foreground uppercase tracking-wider leading-none">{kam.name}</p>
                              <p className="text-[10px] text-muted-foreground mt-0.5">Key Account Manager</p>
                            </div>
                            <span className={`text-[10px] font-bold px-2 py-0.5 rounded-full shrink-0 ${
                              isOnPace
                                ? "bg-emerald-100 text-emerald-700 dark:bg-emerald-950 dark:text-emerald-400"
                                : "bg-amber-100 text-amber-700 dark:bg-amber-950 dark:text-amber-400"
                            }`}>
                              {isOnPace ? "✓ On Pace" : "↓ Behind"}
                            </span>
                          </div>
                          <div className="flex items-end justify-between gap-2">
                            <div>
                              <p className="text-[11px] text-muted-foreground font-medium">MTD Sales</p>
                              <p className="text-xl font-extrabold text-foreground tabular-nums leading-tight">AED {fmt(kam.mtd)}</p>
                              <p className="text-[11px] text-muted-foreground mt-0.5">Tgt: AED {fmt(kam.target)}</p>
                            </div>
                            <div className="text-right">
                              <p className={`text-2xl font-extrabold tabular-nums leading-none ${paceColor(kam.pct, timeGonePct)}`}>{kam.pct.toFixed(1)}%</p>
                              <p className="text-[11px] text-muted-foreground mt-1">AED {fmt(bal(kam.target, kam.mtd))} left</p>
                            </div>
                          </div>
                          <div className="mt-3 h-1.5 rounded-full bg-muted overflow-hidden">
                            <div
                              className={`h-full rounded-full bg-gradient-to-r ${accentGrad} transition-all`}
                              style={{ width: `${Math.min(kam.pct, 100)}%` }}
                            />
                          </div>
                        </div>
                      </div>
                    );
                  })}
                </div>

              </div>
            </div>

            {/* ─── SMART INSIGHTS ─── */}
            {(() => {
              const sortedSv    = [...supervisorData].sort((a,b) => b.pct - a.pct);
              const topSv       = sortedSv[0];
              const bottomSv    = sortedSv[sortedSv.length - 1];
              const onPaceSv    = supervisorData.filter(s => s.pct >= timeGonePct);
              const behindSv    = supervisorData.filter(s => s.pct < timeGonePct);
              const topKAE      = [...keyAccountsData].sort((a,b) => (b.pct ?? 0) - (a.pct ?? 0))[0];
              const bottomKAE   = [...keyAccountsData].sort((a,b) => (a.pct ?? 0) - (b.pct ?? 0))[0];
              const kaBalance   = keyAccountsData.reduce((s,d) => s + bal(d.target, d.mtd), 0);
              const topBrand    = brandData.filter(b => b.target > 0).sort((a,b) => (b.pct ?? 0) - (a.pct ?? 0))[0];
              const worstBrand  = brandData.filter(b => b.target > 0).sort((a,b) => (a.pct ?? 0) - (b.pct ?? 0))[0];
              const svGapPts    = topSv && bottomSv ? (topSv.pct - bottomSv.pct).toFixed(1) : "0";

              type Insight = { kind: "positive"|"negative"|"neutral"; headline: string; detail: string };
              const insights: Insight[] = [];

              // Overall pace
              if (overallKPIs.achievementPct < timeGonePct) {
                insights.push({
                  kind: "negative",
                  headline: `${(timeGonePct - overallKPIs.achievementPct).toFixed(1)}% behind monthly pace`,
                  detail: `At current daily run-rate of AED ${fmt(actualDaily)}, the team will close at ~${projectedPct.toFixed(0)}% of target (AED ${fmt(projectedSales)}). Need AED ${fmt(requiredDaily - actualDaily)} extra per day to hit 100%.`,
                });
              } else {
                insights.push({
                  kind: "positive",
                  headline: `${(overallKPIs.achievementPct - timeGonePct).toFixed(1)}% ahead of monthly pace`,
                  detail: `At current daily run-rate of AED ${fmt(actualDaily)}, projected month-end is ~${projectedPct.toFixed(0)}% of target. Keep the pace.`,
                });
              }

              // Top supervisor
              if (topSv) insights.push({
                kind: "positive",
                headline: `${topSv.name} is the top supervisor at ${topSv.pct.toFixed(1)}%`,
                detail: `${(topSv.pct - timeGonePct).toFixed(1)}% ahead of pace — AED ${fmt(topSv.mtd)} sold of AED ${fmt(topSv.target)} target.`,
              });

              // Bottom / at-risk supervisor
              if (bottomSv && bottomSv.pct < timeGonePct - 5) insights.push({
                kind: "negative",
                headline: `${bottomSv.name} most at risk — ${bottomSv.pct.toFixed(1)}% achieved`,
                detail: `${(timeGonePct - bottomSv.pct).toFixed(1)}% below pace. Immediate action needed to avoid significant shortfall by month-end.`,
              });

              // Spread
              if (topSv && bottomSv && topSv.name !== bottomSv.name) insights.push({
                kind: "neutral",
                headline: `${svGapPts}% performance spread across supervisors`,
                detail: `${onPaceSv.length} supervisor${onPaceSv.length !== 1 ? "s" : ""} on or above pace, ${behindSv.length} below. Narrowing the gap could recover significant revenue.`,
              });

              // KA channel
              insights.push({
                kind: kaBalance > overallKPIs.totalTarget * 0.1 ? "negative" : "neutral",
                headline: `KA channel has AED ${fmt(kaBalance)} balance remaining`,
                detail: topKAE && bottomKAE
                  ? `Best KAE: ${topKAE.manager} at ${(topKAE.pct ?? 0).toFixed(1)}%. Most at risk: ${bottomKAE.manager} at ${(bottomKAE.pct ?? 0).toFixed(1)}% — needs urgent focus.`
                  : "Review individual KAE performance in the KAM tab.",
              });

              // Brand spotlight
              if (topBrand) insights.push({
                kind: "positive",
                headline: `${topBrand.brand} is the highest-achieving brand at ${(topBrand.pct ?? 0).toFixed(1)}%`,
                detail: `AED ${fmt(topBrand.mtd)} of AED ${fmt(topBrand.target)} target achieved.`,
              });
              if (worstBrand && worstBrand.brand !== topBrand?.brand) insights.push({
                kind: "negative",
                headline: `${worstBrand.brand} needs attention — only ${(worstBrand.pct ?? 0).toFixed(1)}% achieved`,
                detail: `AED ${fmt(bal(worstBrand.target, worstBrand.mtd))} balance remaining. See Brand Performance tab for full breakdown.`,
              });

              type KindCfg = {
                border: string; iconBg: string; iconColor: string;
                glowBg: string; labelBg: string; labelText: string; label: string;
                icon: React.ReactNode;
              };
              const kindCfg: Record<Insight["kind"], KindCfg> = {
                positive: {
                  border:    "border-l-emerald-500",
                  glowBg:    "bg-emerald-50",
                  iconBg:    "bg-emerald-100",
                  iconColor: "text-emerald-600",
                  labelBg:   "bg-emerald-100",
                  labelText: "text-emerald-700",
                  label:     "POSITIVE",
                  icon: <svg xmlns="http://www.w3.org/2000/svg" className="h-4 w-4" viewBox="0 0 24 24" fill="none" stroke="currentColor" strokeWidth="2.5" strokeLinecap="round" strokeLinejoin="round"><polyline points="23 6 13.5 15.5 8.5 10.5 1 18"/><polyline points="17 6 23 6 23 12"/></svg>,
                },
                negative: {
                  border:    "border-l-red-500",
                  glowBg:    "bg-red-50",
                  iconBg:    "bg-red-100",
                  iconColor: "text-red-600",
                  labelBg:   "bg-red-100",
                  labelText: "text-red-700",
                  label:     "RISK",
                  icon: <svg xmlns="http://www.w3.org/2000/svg" className="h-4 w-4" viewBox="0 0 24 24" fill="none" stroke="currentColor" strokeWidth="2.5" strokeLinecap="round" strokeLinejoin="round"><path d="M10.29 3.86L1.82 18a2 2 0 0 0 1.71 3h16.94a2 2 0 0 0 1.71-3L13.71 3.86a2 2 0 0 0-3.42 0z"/><line x1="12" y1="9" x2="12" y2="13"/><line x1="12" y1="17" x2="12.01" y2="17"/></svg>,
                },
                neutral: {
                  border:    "border-l-sky-500",
                  glowBg:    "bg-sky-50",
                  iconBg:    "bg-sky-100",
                  iconColor: "text-sky-600",
                  labelBg:   "bg-sky-100",
                  labelText: "text-sky-700",
                  label:     "INFO",
                  icon: <svg xmlns="http://www.w3.org/2000/svg" className="h-4 w-4" viewBox="0 0 24 24" fill="none" stroke="currentColor" strokeWidth="2.5" strokeLinecap="round" strokeLinejoin="round"><circle cx="12" cy="12" r="10"/><line x1="12" y1="8" x2="12" y2="12"/><line x1="12" y1="16" x2="12.01" y2="16"/></svg>,
                },
              };

              return (
                <div className="rounded-xl overflow-hidden shadow-sm border border-slate-200 bg-white">
                  {/* Light header */}
                  <div className="px-6 py-4 flex items-center justify-between border-b border-slate-100 bg-slate-50">
                    <div className="flex items-center gap-3">
                      <div className="h-9 w-9 rounded-xl flex items-center justify-center flex-shrink-0"
                        style={{ background: "linear-gradient(135deg,#6366f1,#8b5cf6)" }}>
                        <svg xmlns="http://www.w3.org/2000/svg" className="text-white" style={{ width: 18, height: 18 }} viewBox="0 0 24 24" fill="none" stroke="currentColor" strokeWidth="2" strokeLinecap="round" strokeLinejoin="round">
                          <polygon points="13 2 3 14 12 14 11 22 21 10 12 10 13 2"/>
                        </svg>
                      </div>
                      <div>
                        <h2 className="text-sm font-bold text-slate-800 tracking-tight">Smart Insights</h2>
                        <p className="text-[11px] text-slate-500 mt-0.5">Auto-generated from live data · {reportDate}</p>
                      </div>
                    </div>
                    <div className="flex items-center gap-2">
                      <div className="h-1.5 w-1.5 rounded-full bg-emerald-500 animate-pulse" />
                      <span className="text-[10px] font-bold uppercase tracking-[0.12em] text-slate-500 border border-slate-200 bg-white px-3 py-1 rounded-full">
                        {insights.length} signals
                      </span>
                    </div>
                  </div>

                  {/* Insight cards */}
                  <div className="p-5 grid grid-cols-1 sm:grid-cols-2 lg:grid-cols-3 gap-3">
                    {insights.map((ins, i) => {
                      const c = kindCfg[ins.kind];
                      return (
                        <div
                          key={i}
                          className={`border-l-4 ${c.border} ${c.glowBg} rounded-r-xl rounded-tl-sm rounded-bl-sm p-4 hover:brightness-95 transition-all cursor-default`}
                        >
                          {/* Top row: icon + signal badge */}
                          <div className="flex items-center justify-between gap-2 mb-3">
                            <div className={`h-8 w-8 rounded-lg ${c.iconBg} ${c.iconColor} flex items-center justify-center flex-shrink-0`}>
                              {c.icon}
                            </div>
                            <span className={`text-[9px] font-black uppercase tracking-[0.1em] px-2 py-0.5 rounded-full ${c.labelBg} ${c.labelText}`}>
                              {c.label}
                            </span>
                          </div>
                          {/* Headline */}
                          <p className="text-[13px] font-bold text-slate-800 leading-snug mb-2">{ins.headline}</p>
                          {/* Detail */}
                          <p className="text-[11px] text-slate-500 leading-relaxed">{ins.detail}</p>
                        </div>
                      );
                    })}
                  </div>
                </div>
              );
            })()}
          </>
        )}

        {/* ─── SUPERVISOR DETAIL TAB ─── */}
        {activeTab === "supervisors" && (
          <>
            {/* Achievement % vs Time Gone + Projected EOM chart */}
            {(() => {
              const showProjection = timeGonePct >= 50;
              const sortedSvProj = [...supervisorWithProj].sort((a, b) => b.pct - a.pct);
              return (
            <div className="bg-card border border-border rounded-xl overflow-hidden">
              <div className="px-5 py-3.5 border-b border-border bg-gradient-to-r from-amber-50 to-yellow-50/40 flex items-center justify-between">
                <div className="flex items-center gap-2.5">
                  <div className="h-7 w-7 rounded-lg bg-gradient-to-br from-amber-400 to-amber-600 shadow-sm flex items-center justify-center flex-shrink-0">
                    <svg xmlns="http://www.w3.org/2000/svg" className="h-3.5 w-3.5 text-white" viewBox="0 0 24 24" fill="none" stroke="currentColor" strokeWidth="2" strokeLinecap="round" strokeLinejoin="round"><circle cx="12" cy="12" r="10"/><polyline points="12 6 12 12 16 14"/></svg>
                  </div>
                  <h2 className="text-sm font-semibold text-foreground tracking-tight">Achievement % vs Time Gone ({timeGonePct}%)</h2>
                </div>
                {showProjection && (
                  <span className="text-xs text-muted-foreground">Striped = Projected EOM at current pace</span>
                )}
              </div>
              <div className="p-5">
              <ResponsiveContainer width="100%" height={300}>
                <BarChart
                  data={sortedSvProj}
                  barSize={showProjection ? 18 : 24}
                  barGap={2}
                  margin={{ top: 16, right: 16, left: 8, bottom: 8 }}
                >
                  <CartesianGrid strokeDasharray="3 3" stroke="hsl(214 32% 88%)" vertical={false} />
                  <XAxis dataKey="name" tick={{ fontSize: 11 }} tickLine={false} axisLine={false} />
                  <YAxis
                    domain={[0, (dataMax: number) => Math.ceil(Math.max(dataMax, showProjection ? 100 : timeGonePct) * 1.3 / 5) * 5]}
                    unit="%"
                    tick={{ fontSize: 11 }}
                    tickLine={false}
                    axisLine={false}
                    width={52}
                  />
                  <Tooltip
                    formatter={(v: number, name: string) => [`${v.toFixed(1)}%`, name]}
                    cursor={{ fill: "hsl(214 32% 94%)" }}
                  />
                  <Legend
                    wrapperStyle={{ fontSize: 12 }}
                    content={() => (
                      <div className="flex items-center justify-center gap-5 pt-1">
                        {/* MTD — solid swatches */}
                        <div className="flex items-center gap-1.5">
                          <div className="flex gap-0.5">
                            {([COLORS.green, COLORS.amber, COLORS.red] as string[]).map(c => (
                              <svg key={c} width="12" height="16" viewBox="0 0 12 16">
                                <rect x="0" y="0" width="12" height="16" rx="2" fill={c} fillOpacity={0.85} />
                                <rect x="1" y="1" width="10" height="5" rx="1" fill="white" fillOpacity={0.3} />
                              </svg>
                            ))}
                          </div>
                          <span className="text-xs text-muted-foreground">MTD %</span>
                        </div>
                        {/* Projected EOM — only shown when ≥ 50% time gone */}
                        {showProjection && (
                          <div className="flex items-center gap-1.5">
                            <div className="flex gap-0.5">
                              {([COLORS.green, COLORS.amber, COLORS.red] as string[]).map(c => (
                                <svg key={c} width="12" height="16" viewBox="0 0 12 16" style={{ overflow: "hidden" }}>
                                  <rect x="0" y="0" width="12" height="16" rx="2" fill={c} fillOpacity={0.08} />
                                  {[-6,-1,4,9,14].map(offset => (
                                    <line key={offset}
                                      x1={offset} y1="0" x2={offset + 12} y2="16"
                                      stroke={c} strokeWidth="2.2" strokeOpacity="0.65"
                                    />
                                  ))}
                                  <rect x="0" y="0" width="12" height="16" rx="2" fill="none" stroke={c} strokeWidth="1.5" strokeOpacity={0.85} />
                                </svg>
                              ))}
                            </div>
                            <span className="text-xs text-muted-foreground">Projected EOM %</span>
                          </div>
                        )}
                        {/* Time Gone — dashed line */}
                        <div className="flex items-center gap-1.5">
                          <svg width="20" height="16" viewBox="0 0 20 16">
                            <line x1="0" y1="8" x2="20" y2="8" stroke="#2563eb" strokeWidth="2" strokeDasharray="5 3" />
                          </svg>
                          <span className="text-xs text-muted-foreground">Time Gone %</span>
                        </div>
                      </div>
                    )}
                  />
                  <ReferenceLine
                    y={timeGonePct}
                    stroke="#2563eb"
                    strokeDasharray="6 3"
                    strokeWidth={2}
                    label={{ value: `${timeGonePct}%`, position: "insideTopRight", fontSize: 10, fill: "#2563eb" }}
                  />
                  <Bar dataKey="pct" name="MTD %" shape={<GlassBar />}>
                    {sortedSvProj.map(entry => (
                      <Cell
                        key={entry.name}
                        fill={entry.pct >= timeGonePct ? COLORS.green : entry.pct >= 50 ? COLORS.amber : COLORS.red}
                      />
                    ))}
                  </Bar>
                  {showProjection && (
                    <Bar dataKey="proj" name="Projected EOM %" shape={<HatchBar />}>
                      {sortedSvProj.map(entry => (
                        <Cell
                          key={entry.name}
                          fill={entry.proj >= 100 ? COLORS.green : entry.proj >= 80 ? COLORS.amber : COLORS.red}
                        />
                      ))}
                    </Bar>
                  )}
                </BarChart>
              </ResponsiveContainer>
              <p className="text-xs text-muted-foreground mt-1">
                {showProjection
                  ? "Color = Projected EOM outcome · Green ≥ 100% · Amber ≥ 80% · Red < 80% · Solid = MTD · Striped = Projected EOM"
                  : "Color = MTD pace · Green ≥ time gone % · Amber ≥ 50% · Red < 50% · Projection shown after 50% of month elapsed"}
              </p>
              </div>
            </div>
              );
            })()}

            {/* Supervisor table */}
            <div className="bg-card border border-border rounded-xl overflow-hidden">
              <div className="px-5 py-4 border-b border-border">
                <div className="flex items-center gap-2">
                  <div className="h-7 w-7 rounded-lg shadow-sm flex items-center justify-center flex-shrink-0" style={{ background: "linear-gradient(135deg,#f0a000,#c04020)" }}>
                    <svg xmlns="http://www.w3.org/2000/svg" className="h-3.5 w-3.5 text-white" viewBox="0 0 24 24" fill="none" stroke="currentColor" strokeWidth="2" strokeLinecap="round" strokeLinejoin="round"><path d="M3 9l9-7 9 7v11a2 2 0 0 1-2 2H5a2 2 0 0 1-2-2z"/><polyline points="9 22 9 12 15 12 15 22"/></svg>
                  </div>
                  <h2 className="text-sm font-semibold text-foreground">Supervisor Performance Summary</h2>
                </div>
              </div>
              <div className="table-scroll-wrap">
                <table className="w-full text-sm">
                  <thead>
                    <tr className="bg-gradient-to-r from-slate-800 to-slate-700">
                      <th className="text-left px-5 py-2.5 text-[11px] font-bold uppercase tracking-[0.07em] text-slate-200">Supervisor</th>
                      <th className="text-right px-5 py-2.5 text-[11px] font-bold uppercase tracking-[0.07em] text-slate-200">Target (AED)</th>
                      <th className="text-right px-5 py-2.5 text-[11px] font-bold uppercase tracking-[0.07em] text-slate-200">MTD Sales (AED)</th>
                      <th className="text-right px-5 py-2.5 text-[11px] font-bold uppercase tracking-[0.07em] text-slate-200">Balance (AED)</th>
                      <th className="text-center px-5 py-2.5 text-[11px] font-bold uppercase tracking-[0.07em] text-slate-200">% Achieved</th>
                      <th className="text-right px-5 py-2.5 text-[11px] font-bold uppercase tracking-[0.07em] text-slate-200">Projected EOM</th>
                      <th className="text-center px-5 py-2.5 text-[11px] font-bold uppercase tracking-[0.07em] text-slate-200">Progress</th>
                    </tr>
                  </thead>
                  <tbody className="divide-y divide-border/40">
                    {[...supervisorWithProj].sort((a, b) => b.pct - a.pct).map((sv, i) => (
                      <tr key={sv.name} className={i % 2 === 0 ? "bg-card hover:bg-blue-50/40 transition-colors" : "bg-muted/40 hover:bg-blue-50/60 transition-colors"}>
                        <td className="px-5 py-3 font-medium text-foreground">{sv.name}</td>
                        <td className="px-5 py-3 text-right text-foreground">{fmtFull(sv.target)}</td>
                        <td className="px-5 py-3 text-right text-foreground">{fmtFull(sv.mtd)}</td>
                        <td className="px-5 py-3 text-right text-amber-600">{fmtFull(bal(sv.target, sv.mtd))}</td>
                        <td className={`px-5 py-3 text-center font-bold ${paceColor(sv.pct, timeGonePct)}`}>{sv.pct.toFixed(1)}%</td>
                        <td className={`px-5 py-3 text-right font-semibold ${sv.proj >= 100 ? "text-emerald-600" : sv.proj >= 80 ? "text-amber-600" : "text-red-600"}`}>
                          {sv.proj.toFixed(1)}%
                        </td>
                        <td className="px-5 py-3">
                          <div className="flex justify-center">
                            <div className="h-2 bg-muted rounded-full overflow-hidden w-24">
                              <div className={`h-full rounded-full ${paceBg(sv.pct, timeGonePct)}`} style={{ width: `${Math.min(sv.pct, 100)}%` }} />
                            </div>
                          </div>
                        </td>
                      </tr>
                    ))}
                  </tbody>
                  <tfoot className="border-t border-border">
                    <tr className="bg-muted/50 font-semibold">
                      <td className="px-5 py-3 text-foreground">Total</td>
                      <td className="px-5 py-3 text-right text-foreground">{fmtFull(overallKPIs.totalTarget)}</td>
                      <td className="px-5 py-3 text-right text-blue-600">{fmtFull(overallKPIs.totalMTD)}</td>
                      <td className="px-5 py-3 text-right text-amber-600">
                        {fmtFull(bal(overallKPIs.totalTarget, overallKPIs.totalMTD))}
                      </td>
                      <td className={`px-5 py-3 text-center font-bold ${paceColor(overallKPIs.achievementPct, timeGonePct)}`}>
                        {overallKPIs.achievementPct.toFixed(1)}%
                      </td>
                      <td className={`px-5 py-3 text-right font-bold ${projectedPct >= 100 ? "text-emerald-600" : projectedPct >= 80 ? "text-amber-600" : "text-red-600"}`}>
                        {projectedPct.toFixed(1)}%
                      </td>
                      <td />
                    </tr>
                  </tfoot>
                </table>
              </div>
            </div>

            {/* Account Executive drill-down */}
            <div className="bg-card border border-border rounded-xl overflow-hidden">
              <div className="px-4 py-4 border-b border-border space-y-4">
                {/* Header */}
                <div className="flex items-center gap-2">
                  <div className="h-7 w-7 rounded-lg shadow-sm flex items-center justify-center flex-shrink-0" style={{ background: "linear-gradient(135deg,#f0a000,#c04020)" }}>
                    <svg xmlns="http://www.w3.org/2000/svg" className="h-3.5 w-3.5 text-white" viewBox="0 0 24 24" fill="none" stroke="currentColor" strokeWidth="2" strokeLinecap="round" strokeLinejoin="round"><circle cx="11" cy="11" r="8"/><line x1="21" y1="21" x2="16.65" y2="16.65"/></svg>
                  </div>
                  <h2 className="text-sm font-semibold text-foreground">Account Executive Drill-Down</h2>
                </div>

                {/* Level 1 — filter by supervisor */}
                <div className="space-y-2">
                  <div className="flex items-center gap-2">
                    <span className="text-[11px] font-bold uppercase tracking-wider text-muted-foreground">Supervisors</span>
                    <div className="flex-1 h-px bg-border"/>
                    {execFilter !== "All" && (
                      <button
                        onClick={() => { setExecFilter("All"); setExecIndividual("All"); }}
                        className="text-[10px] text-primary hover:underline font-medium"
                      >
                        Clear
                      </button>
                    )}
                  </div>
                  <div className="flex flex-wrap gap-1.5">
                    {["All", ...supervisors].map(s => (
                      <button
                        key={s}
                        onClick={() => { setExecFilter(s); setExecIndividual("All"); }}
                        className={`px-2.5 py-1 rounded-full text-[11px] font-medium transition-all border ${
                          execFilter === s
                            ? "text-white border-transparent shadow-sm"
                            : "bg-muted/60 text-muted-foreground border-transparent hover:border-border hover:text-foreground"
                        }`}
                        style={execFilter === s ? { background: "linear-gradient(135deg,#f0a000,#c04020)" } : undefined}
                      >
                        {s}
                      </button>
                    ))}
                  </div>
                </div>

                {/* Level 2 — filter by account executive within chosen supervisor */}
                {execFilter !== "All" && (
                  <div className="space-y-2">
                    <div className="flex items-center gap-2">
                      <span className="text-[11px] font-bold uppercase tracking-wider text-muted-foreground">Account Executives</span>
                      <div className="flex-1 h-px bg-border"/>
                      {execIndividual !== "All" && (
                        <button
                          onClick={() => setExecIndividual("All")}
                          className="text-[10px] text-primary hover:underline font-medium"
                        >
                          Clear
                        </button>
                      )}
                    </div>
                    <div className="flex flex-wrap gap-1.5">
                      {["All", ...individuals].map(s => (
                        <button
                          key={s}
                          onClick={() => setExecIndividual(s)}
                          className={`px-2.5 py-1 rounded-full text-[11px] font-medium transition-all border max-w-[160px] text-left leading-tight ${
                            execIndividual === s
                              ? "text-white border-transparent shadow-sm"
                              : "bg-muted/60 text-muted-foreground border-transparent hover:border-border hover:text-foreground"
                          }`}
                          style={execIndividual === s ? { background: "linear-gradient(135deg,#f0a000,#c04020)" } : undefined}
                        >
                          {s}
                        </button>
                      ))}
                    </div>
                  </div>
                )}
              </div>

              {/* Chart — visualizes the current group/executive selection */}
              {execFilter !== "All" && groupExecs.length > 0 && (
                <div className="px-5 py-4 border-b border-border">
                  <ResponsiveContainer width="100%" height={Math.max(180, groupExecs.length * 38)}>
                    {(() => {
                      const execChartData = [...groupExecs]
                        .sort((a, b) => Math.abs(b.mtd) - Math.abs(a.mtd))
                        .map(e => ({
                          ...e,
                          expectedMTD: +(e.target * timeGonePct / 100).toFixed(0),
                          absMTD: Math.abs(e.mtd),
                          isNeg: e.mtd < 0,
                        }));
                      return (
                    <BarChart
                      data={execChartData}
                      layout="vertical"
                      margin={{ left: 20, right: 30 }}
                    >
                      <CartesianGrid strokeDasharray="3 3" stroke="hsl(214 32% 88%)" horizontal={false} />
                      <XAxis type="number" domain={[0, 'auto']} tick={{ fontSize: 11 }} tickLine={false} axisLine={false} tickFormatter={(v) => fmt(v)} />
                      <YAxis type="category" dataKey="name" width={140} tick={{ fontSize: 11 }} tickLine={false} axisLine={false} />
                      <Tooltip
                        formatter={(_value: number, name: string, props: { payload?: { mtd: number; expectedMTD: number; isNeg: boolean } }) => {
                          const d = props.payload;
                          if (!d) return ['', name];
                          if (name === 'MTD Sales') {
                            const label = d.isNeg ? `AED ${fmtFull(d.mtd)} (negative)` : `AED ${fmtFull(d.mtd)}`;
                            return [label, name];
                          }
                          return [`AED ${fmtFull(d.expectedMTD)}`, name];
                        }}
                        contentStyle={{ fontSize: 12, borderRadius: 8, border: "1px solid hsl(214 32% 88%)" }}
                      />
                      <Legend wrapperStyle={{ fontSize: 12 }} />
                      <Bar dataKey="expectedMTD" name={`Expected by now (${timeGonePct}% pace)`} fill={COLORS.slate} barSize={11} shape={<GlassBar />} />
                      <Bar dataKey="absMTD" name="MTD Sales" fill={COLORS.blue} barSize={11}
                        shape={(props: GlassBarProps & { payload?: { isNeg: boolean } }) => (
                          <GlassBar {...props} fill={props.payload?.isNeg ? COLORS.red : COLORS.blue} />
                        )}
                      />
                    </BarChart>
                      );
                    })()}
                  </ResponsiveContainer>
                  {groupExecs.some(e => e.mtd < 0) && (
                    <p className="mt-1 px-1 text-[11px] text-red-500 flex items-center gap-1">
                      <span className="inline-block w-2.5 h-2.5 rounded-sm flex-shrink-0" style={{ background: COLORS.red }} />
                      Red bar = negative MTD sales (returns / credits exceed sales)
                    </p>
                  )}
                </div>
              )}

              <div className="table-scroll-wrap">
                <table className="w-full text-sm">
                  <thead>
                    <tr className="bg-gradient-to-r from-slate-800 to-slate-700">
                      <th className="text-left px-5 py-2.5 text-[11px] font-bold uppercase tracking-[0.07em] text-slate-200 whitespace-nowrap">Account Executive</th>
                      {execFilter === "All" && <th className="text-left px-5 py-2.5 text-[11px] font-bold uppercase tracking-[0.07em] text-slate-200 whitespace-nowrap">Supervisor</th>}
                      <th className="text-left px-5 py-2.5 text-[11px] font-bold uppercase tracking-[0.07em] text-slate-200 whitespace-nowrap">Zone</th>
                      <th className="text-right px-5 py-2.5 text-[11px] font-bold uppercase tracking-[0.07em] text-slate-200 whitespace-nowrap">Target (AED)</th>
                      <th className="text-right px-5 py-2.5 text-[11px] font-bold uppercase tracking-[0.07em] text-slate-200 whitespace-nowrap">MTD Sales (AED)</th>
                      <th className="text-right px-5 py-2.5 text-[11px] font-bold uppercase tracking-[0.07em] text-slate-200">
                        {execFilter === "All" ? (
                          <button
                            onClick={() => setExecPctSort(d => d === "desc" ? "asc" : "desc")}
                            className="inline-flex items-center gap-1 hover:text-white/70 transition-colors whitespace-nowrap"
                          >
                            % Achieved
                            <svg xmlns="http://www.w3.org/2000/svg" className="h-3 w-3 shrink-0" viewBox="0 0 24 24" fill="none" stroke="currentColor" strokeWidth="2.5" strokeLinecap="round" strokeLinejoin="round">
                              {execPctSort === "desc"
                                ? <polyline points="6 9 12 15 18 9"/>
                                : <polyline points="18 15 12 9 6 15"/>}
                            </svg>
                          </button>
                        ) : "% Achieved"}
                      </th>
                    </tr>
                  </thead>
                  <tbody className="divide-y divide-border/40">
                    {[...groupExecs].sort((a, b) =>
                      execFilter === "All"
                        ? execPctSort === "desc"
                          ? (b.target > 0 ? b.pct : -1) - (a.target > 0 ? a.pct : -1)
                          : (a.target > 0 ? a.pct : -1) - (b.target > 0 ? b.pct : -1)
                        : (b.target > 0 ? b.pct : -1) - (a.target > 0 ? a.pct : -1)
                    ).map((ex, i) => (
                      <tr key={i} className={i % 2 === 0 ? "bg-card hover:bg-blue-50/40 transition-colors" : "bg-muted/40 hover:bg-blue-50/60 transition-colors"}>
                        <td className="px-5 py-3 font-medium text-foreground">{ex.name}</td>
                        {execFilter === "All" && <td className="px-5 py-3 text-muted-foreground">{ex.supervisor}</td>}
                        <td className="px-5 py-3 text-muted-foreground">{ex.zone}</td>
                        <td className="px-5 py-3 text-right text-foreground">{ex.target > 0 ? fmtFull(ex.target) : "—"}</td>
                        <td className={`px-5 py-3 text-right font-medium ${ex.mtd < 0 ? "text-red-600" : "text-foreground"}`}>
                          {fmtFull(ex.mtd)}
                        </td>
                        <td className={`px-5 py-3 text-right font-bold ${ex.target === 0 ? "text-muted-foreground" : paceColor(ex.pct, timeGonePct)}`}>
                          {ex.target === 0 ? "—" : `${ex.pct.toFixed(1)}%`}
                        </td>
                      </tr>
                    ))}
                  </tbody>
                  <tfoot className="border-t border-border">
                    <tr className="bg-muted/50 font-semibold">
                      <td className="px-5 py-3 text-foreground" colSpan={execFilter === "All" ? 3 : 2}>Total</td>
                      <td className="px-5 py-3 text-right text-foreground">{fmtFull(groupExecs.reduce((s, d) => s + d.target, 0))}</td>
                      <td className="px-5 py-3 text-right text-blue-600">{fmtFull(groupExecs.reduce((s, d) => s + d.mtd, 0))}</td>
                      <td className="px-5 py-3 text-right font-bold text-foreground">
                        {(() => {
                          const t = groupExecs.reduce((s, d) => s + d.target, 0);
                          const m = groupExecs.reduce((s, d) => s + d.mtd, 0);
                          return t > 0 ? `${(m / t * 100).toFixed(1)}%` : "—";
                        })()}
                      </td>
                    </tr>
                  </tfoot>
                </table>
              </div>
            </div>
          </>
        )}

        {/* ─── MANAGER KPI TAB ─── */}
        {activeTab === "managerkpi" && (
          <div className="space-y-6">
            {/* Manager summary cards */}
            <div className="grid grid-cols-2 lg:grid-cols-4 gap-4">
              {[...managerData].sort((a, b) => b.target - a.target).map(mg => (
                <div key={mg.name} className="bg-card border border-border rounded-xl overflow-hidden flex flex-col">
                  <div className={`h-1 ${paceBg(mg.pct, timeGonePct)}`} />
                  <div className="p-4 flex flex-col gap-3 flex-1">
                    <div className="flex items-start justify-between gap-2">
                      <div className="min-w-0">
                        <span className="text-[10px] font-semibold uppercase tracking-widest text-muted-foreground">Manager</span>
                        <p className="text-[17px] font-bold text-foreground mt-0.5 leading-tight truncate">{mg.name}</p>
                      </div>
                      <span className={`shrink-0 mt-0.5 text-sm font-bold tabular-nums px-2.5 py-1 rounded-lg ${
                        mg.pct >= timeGonePct       ? "bg-emerald-100 text-emerald-700" :
                        mg.pct >= timeGonePct * 0.5 ? "bg-amber-100 text-amber-700" :
                                                      "bg-red-100 text-red-600"
                      }`}>{mg.pct.toFixed(1)}%</span>
                    </div>

                    <div className="space-y-1.5">
                      <div className="flex justify-between items-baseline gap-2">
                        <span className="text-[11px] text-muted-foreground">Target</span>
                        <span className="text-[11px] font-semibold text-foreground tabular-nums">AED {fmt(mg.target)}</span>
                      </div>
                      <div className="flex justify-between items-baseline gap-2">
                        <span className="text-[11px] text-muted-foreground">MTD Sales</span>
                        <span className="text-[11px] font-semibold text-blue-600 tabular-nums">AED {fmt(mg.mtd)}</span>
                      </div>
                      <div className="flex justify-between items-baseline gap-2">
                        <span className="text-[11px] text-muted-foreground">Balance</span>
                        <span className="text-[11px] font-semibold text-amber-600 tabular-nums">AED {fmt(bal(mg.target, mg.mtd))}</span>
                      </div>
                    </div>

                    <div className="h-1.5 bg-muted rounded-full overflow-hidden mt-auto">
                      <div className={`h-full rounded-full transition-all ${paceBg(mg.pct, timeGonePct)}`} style={{ width: `${Math.min(mg.pct, 100)}%` }} />
                    </div>
                  </div>
                </div>
              ))}
            </div>

            {/* Indomie vs Other Brands TARGET stacked bar */}
            <div className="grid grid-cols-1 lg:grid-cols-2 gap-4">
              {/* Indomie Achievement % */}
              <div className="bg-card border border-border rounded-xl overflow-hidden">
                <div className="px-5 py-3.5 border-b border-border bg-gradient-to-r from-orange-50 to-amber-50/40 flex items-center gap-2.5">
                  <div className="h-7 w-7 rounded-lg bg-gradient-to-br from-orange-500 to-orange-700 shadow-sm flex items-center justify-center flex-shrink-0">
                    <svg xmlns="http://www.w3.org/2000/svg" className="h-3.5 w-3.5 text-white" viewBox="0 0 24 24" fill="none" stroke="currentColor" strokeWidth="2" strokeLinecap="round" strokeLinejoin="round"><path d="M20.59 13.41l-7.17 7.17a2 2 0 0 1-2.83 0L2 12V2h10l8.59 8.59a2 2 0 0 1 0 2.82z"/><line x1="7" y1="7" x2="7.01" y2="7"/></svg>
                  </div>
                  <div>
                    <h2 className="text-sm font-semibold text-foreground tracking-tight">Indomie — % Achievement vs Time Gone</h2>
                    <p className="text-[11px] text-muted-foreground mt-0.5">Indomie MTD ÷ Indomie Target · dashed = {timeGonePct}% pace</p>
                  </div>
                </div>
                <div className="p-5">
                <ResponsiveContainer width="100%" height={340}>
                  <BarChart data={brandPerfData} barSize={18} layout="vertical">
                    <CartesianGrid strokeDasharray="3 3" stroke="hsl(214 32% 88%)" horizontal={false} />
                    <XAxis type="number" domain={[0, (dataMax: number) => Math.ceil(Math.max(dataMax, timeGonePct) * 1.3 / 5) * 5]} unit="%" tick={{ fontSize: 10 }} tickLine={false} axisLine={false} />
                    <YAxis type="category" dataKey="name" tick={{ fontSize: 11 }} tickLine={false} axisLine={false} width={90} />
                    <Tooltip formatter={(v: number, _: string, p) => {
                      const d = p.payload as typeof brandPerfData[0];
                      return [`${v.toFixed(1)}% (AED ${fmtFull(d.indomie_mtd)} / ${fmtFull(d.indomie_target)})`, "Indomie"];
                    }} />
                    <ReferenceLine x={timeGonePct} stroke="#2563eb" strokeDasharray="5 3" strokeWidth={2}
                      label={{ value: `${timeGonePct}%`, position: "insideTopRight", fontSize: 9, fill: "#2563eb" }} />
                    <Bar dataKey="indomie_pct" name="Indomie %" shape={<GlassBar />}>
                      {brandPerfData.map(entry => (
                        <Cell key={entry.name}
                          fill={entry.indomie_pct >= timeGonePct ? COLORS.green : entry.indomie_pct >= timeGonePct * 0.5 ? COLORS.amber : COLORS.red} />
                      ))}
                    </Bar>
                  </BarChart>
                </ResponsiveContainer>
                </div>
              </div>

              {/* Other Brands Achievement % */}
              <div className="bg-card border border-border rounded-xl overflow-hidden">
                <div className="px-5 py-3.5 border-b border-border bg-gradient-to-r from-amber-50 to-orange-50/40 flex items-center gap-2.5">
                  <div className="h-7 w-7 rounded-lg bg-gradient-to-br from-amber-500 to-orange-700 shadow-sm flex items-center justify-center flex-shrink-0">
                    <svg xmlns="http://www.w3.org/2000/svg" className="h-3.5 w-3.5 text-white" viewBox="0 0 24 24" fill="none" stroke="currentColor" strokeWidth="2" strokeLinecap="round" strokeLinejoin="round"><circle cx="12" cy="12" r="10"/><path d="M8.56 2.75c4.37 6.03 6.02 9.42 8.03 17.72m2.54-15.38c-3.72 4.35-8.94 5.66-16.88 5.85m19.5 1.9c-3.5-.93-6.63-.82-8.94 0-2.58.92-5.01 2.86-7.44 6.32"/></svg>
                  </div>
                  <div>
                    <h2 className="text-sm font-semibold text-foreground tracking-tight">Other Brands — % Achievement vs Time Gone</h2>
                    <p className="text-[11px] text-muted-foreground mt-0.5">Other Brands MTD ÷ Other Target · dashed = {timeGonePct}% pace</p>
                  </div>
                </div>
                <div className="p-5">
                <ResponsiveContainer width="100%" height={340}>
                  <BarChart data={brandPerfData} barSize={18} layout="vertical">
                    <CartesianGrid strokeDasharray="3 3" stroke="hsl(214 32% 88%)" horizontal={false} />
                    <XAxis type="number" domain={[0, (dataMax: number) => Math.ceil(Math.max(dataMax, timeGonePct) * 1.3 / 5) * 5]} unit="%" tick={{ fontSize: 10 }} tickLine={false} axisLine={false} />
                    <YAxis type="category" dataKey="name" tick={{ fontSize: 11 }} tickLine={false} axisLine={false} width={90} />
                    <Tooltip formatter={(v: number, _: string, p) => {
                      const d = p.payload as typeof brandPerfData[0];
                      return [`${v.toFixed(1)}% (AED ${fmtFull(d.other_mtd)} / ${fmtFull(d.other_target)})`, "Other Brands"];
                    }} />
                    <ReferenceLine x={timeGonePct} stroke="#2563eb" strokeDasharray="5 3" strokeWidth={2}
                      label={{ value: `${timeGonePct}%`, position: "insideTopRight", fontSize: 9, fill: "#2563eb" }} />
                    <Bar dataKey="other_pct" name="Other Brands %" shape={<GlassBar />}>
                      {brandPerfData.map(entry => (
                        <Cell key={entry.name}
                          fill={entry.other_pct >= timeGonePct ? COLORS.green : entry.other_pct >= timeGonePct * 0.5 ? COLORS.amber : COLORS.red} />
                      ))}
                    </Bar>
                  </BarChart>
                </ResponsiveContainer>
                </div>
              </div>
            </div>

            {/* Brand target breakdown table */}
            <div className="bg-card border border-border rounded-xl overflow-hidden">
              <div className="px-5 py-4 border-b border-border">
                <div className="flex items-center gap-2">
                  <div className="h-7 w-7 rounded-lg bg-gradient-to-br from-teal-500 to-teal-700 shadow-sm flex items-center justify-center flex-shrink-0">
                    <svg xmlns="http://www.w3.org/2000/svg" className="h-3.5 w-3.5 text-white" viewBox="0 0 24 24" fill="none" stroke="currentColor" strokeWidth="2" strokeLinecap="round" strokeLinejoin="round"><rect x="3" y="3" width="18" height="18" rx="2" ry="2"/><line x1="3" y1="9" x2="21" y2="9"/><line x1="3" y1="15" x2="21" y2="15"/><line x1="9" y1="3" x2="9" y2="21"/></svg>
                  </div>
                  <h2 className="text-sm font-semibold text-foreground">Brand Target Breakdown by Supervisor</h2>
                </div>
              </div>
              <div className="table-scroll-wrap">
                <table className="w-full text-sm min-w-[680px]">
                  <thead>
                    <tr className="bg-gradient-to-r from-slate-800 to-slate-700">
                      <th className="text-left px-4 py-2.5 text-[11px] font-bold uppercase tracking-[0.07em] text-slate-200 whitespace-nowrap">Manager</th>
                      <th className="text-left px-4 py-2.5 text-[11px] font-bold uppercase tracking-[0.07em] text-slate-200 whitespace-nowrap">Supervisor</th>
                      <th className="text-right px-4 py-2.5 text-[11px] font-bold uppercase tracking-[0.07em] text-slate-200 whitespace-nowrap">Indomie Target (AED)</th>
                      <th className="text-right px-4 py-2.5 text-[11px] font-bold uppercase tracking-[0.07em] text-slate-200 whitespace-nowrap">Other Brands Target (AED)</th>
                      <th className="text-right px-4 py-2.5 text-[11px] font-bold uppercase tracking-[0.07em] text-slate-200 whitespace-nowrap">Total Target (AED)</th>
                      <th className="text-center px-4 py-2.5 text-[11px] font-bold uppercase tracking-[0.07em] text-slate-200 whitespace-nowrap">Indomie %</th>
                    </tr>
                  </thead>
                  <tbody>
                    {(() => {
                      const groups: { manager: string; rows: typeof supervisorBrandTargetSplit }[] = [];
                      supervisorBrandTargetSplit.forEach(sv => {
                        const last = groups[groups.length - 1];
                        if (last && last.manager === sv.manager) last.rows.push(sv);
                        else groups.push({ manager: sv.manager, rows: [sv] });
                      });
                      return groups.map((group, gi) => (
                        <React.Fragment key={String(group.manager ?? gi)}>
                          <tr className={`${gi > 0 ? "border-t-2 border-slate-200" : ""} bg-slate-50`}>
                            <td colSpan={6} className="px-4 py-1.5 text-[10px] font-bold uppercase tracking-widest text-slate-500">
                              {group.manager || "—"}
                            </td>
                          </tr>
                          {group.rows.map((sv, i) => (
                            <tr key={sv.name} className={`divide-y divide-border/40 ${i % 2 === 0 ? "bg-card hover:bg-blue-50/40" : "bg-muted/40 hover:bg-blue-50/60"} transition-colors`}>
                              <td className="px-4 py-2.5 text-xs text-muted-foreground/40 whitespace-nowrap pl-6">↳</td>
                              <td className="px-4 py-2.5 font-medium text-foreground whitespace-nowrap">{sv.name}</td>
                              <td className="px-4 py-2.5 text-right text-blue-600 whitespace-nowrap">{fmtFull(sv.indomie)}</td>
                              <td className="px-4 py-2.5 text-right text-amber-700 whitespace-nowrap">{fmtFull(sv.other)}</td>
                              <td className="px-4 py-2.5 text-right font-medium text-foreground whitespace-nowrap">{fmtFull(sv.total)}</td>
                              <td className="px-4 py-2.5 text-center text-muted-foreground whitespace-nowrap">
                                {sv.total > 0 ? `${((sv.indomie / sv.total) * 100).toFixed(0)}%` : "—"}
                              </td>
                            </tr>
                          ))}
                        </React.Fragment>
                      ));
                    })()}
                  </tbody>
                  <tfoot className="border-t border-border">
                    <tr className="bg-muted/50 font-semibold">
                      <td className="px-4 py-3 text-foreground whitespace-nowrap" colSpan={2}>Total</td>
                      <td className="px-4 py-3 text-right text-blue-600 whitespace-nowrap">
                        {fmtFull(supervisorBrandTargetSplit.reduce((s, d) => s + d.indomie, 0))}
                      </td>
                      <td className="px-4 py-3 text-right text-amber-700 whitespace-nowrap">
                        {fmtFull(supervisorBrandTargetSplit.reduce((s, d) => s + d.other, 0))}
                      </td>
                      <td className="px-4 py-3 text-right text-foreground whitespace-nowrap">
                        {fmtFull(supervisorBrandTargetSplit.reduce((s, d) => s + d.total, 0))}
                      </td>
                      <td className="px-4 py-3 text-center text-muted-foreground whitespace-nowrap">
                        {(() => {
                          const ti = supervisorBrandTargetSplit.reduce((s, d) => s + d.indomie, 0);
                          const tt = supervisorBrandTargetSplit.reduce((s, d) => s + d.total, 0);
                          return `${((ti / tt) * 100).toFixed(0)}%`;
                        })()}
                      </td>
                    </tr>
                  </tfoot>
                </table>
              </div>
            </div>
          </div>
        )}

        {/* ─── BRAND PERFORMANCE TAB ─── */}
        {activeTab === "brands" && (
          <>
            {/* ── Top 10 Brands: Achievement % vs Time Gone ── */}
            <div className="bg-card border border-border rounded-xl overflow-hidden shadow-sm">
              <div className="bg-gradient-to-r from-amber-50 via-orange-50 to-red-50 border-b border-border px-5 py-3 flex items-center gap-2.5">
                <div className="h-6 w-6 rounded-md flex items-center justify-center flex-shrink-0 shadow-sm" style={{ background: "linear-gradient(135deg,#f0a000,#c04020)" }}>
                  <svg xmlns="http://www.w3.org/2000/svg" className="h-3.5 w-3.5 text-white" viewBox="0 0 24 24" fill="none" stroke="currentColor" strokeWidth="2.5" strokeLinecap="round" strokeLinejoin="round"><polyline points="22 12 18 12 15 21 9 3 6 12 2 12"/></svg>
                </div>
                <div>
                  <span className="text-xs font-bold uppercase tracking-widest text-amber-700">Top 10 Brands by Target — Achievement % vs Time Gone</span>
                  <span className="text-[11px] text-muted-foreground ml-3">Dashed line = {timeGonePct}% pace</span>
                </div>
              </div>
              <div className="px-5 py-4">
                <ResponsiveContainer width="100%" height={top10BrandsByTarget.length * 36 + 24}>
                  <BarChart data={top10BrandsByTarget} layout="vertical" barSize={18} margin={{ top: 0, right: 56, left: 8, bottom: 0 }}>
                    <CartesianGrid strokeDasharray="3 3" stroke="hsl(214 32% 91%)" horizontal={false} />
                    <XAxis
                      type="number"
                      domain={[0, (dataMax: number) => Math.ceil(Math.max(dataMax, timeGonePct) * 1.3 / 5) * 5]}
                      tickFormatter={v => `${v}%`}
                      tick={{ fontSize: 11 }}
                      tickLine={false}
                      axisLine={false}
                    />
                    <YAxis
                      type="category"
                      dataKey="brand"
                      width={110}
                      tick={{ fontSize: 11, fill: "hsl(215 20% 40%)" }}
                      tickLine={false}
                      axisLine={false}
                    />
                    <Tooltip
                      formatter={(value: number, _name: string, props: any) => {
                        const d = props.payload as typeof top10BrandsByTarget[0];
                        return [`${value.toFixed(1)}% (AED ${fmt(d.mtd)} / ${fmt(d.target)})`, "Achievement"];
                      }}
                      contentStyle={{ fontSize: 12, borderRadius: 8, border: "1px solid hsl(214 32% 88%)" }}
                    />
                    <ReferenceLine x={timeGonePct} stroke="#2563eb" strokeDasharray="5 3" strokeWidth={1.5} label={{ value: `${timeGonePct}%`, position: "insideTopRight", fontSize: 10, fill: "#2563eb", fontWeight: 700 }} />
                    <Bar dataKey="pct" name="Achievement %" radius={[0, 4, 4, 0]}>
                      {top10BrandsByTarget.map((entry, idx) => (
                        <Cell
                          key={idx}
                          fill={entry.pct >= timeGonePct ? COLORS.green : entry.pct >= timeGonePct * 0.5 ? COLORS.amber : COLORS.red}
                          fillOpacity={0.9}
                        />
                      ))}
                    </Bar>
                  </BarChart>
                </ResponsiveContainer>
                <div className="flex items-center gap-4 mt-2 justify-end">
                  <span className="flex items-center gap-1.5 text-[11px] text-muted-foreground"><span className="inline-block w-3 h-3 rounded-sm" style={{ background: COLORS.green }}/>On / ahead of pace (≥{timeGonePct}%)</span>
                  <span className="flex items-center gap-1.5 text-[11px] text-muted-foreground"><span className="inline-block w-3 h-3 rounded-sm" style={{ background: COLORS.amber }}/>Below pace ({Math.round(timeGonePct * 0.5)}–{timeGonePct}%)</span>
                  <span className="flex items-center gap-1.5 text-[11px] text-muted-foreground"><span className="inline-block w-3 h-3 rounded-sm" style={{ background: COLORS.red }}/>Critical (&lt;{Math.round(timeGonePct * 0.5)}%)</span>
                </div>
              </div>
            </div>

            {/* Filters row */}
            <div className="bg-card border border-border rounded-xl overflow-hidden shadow-sm">
              {/* Panel header */}
              <div className="bg-gradient-to-r from-amber-50 via-orange-50 to-red-50 border-b border-border px-5 py-3 flex items-center gap-2.5">
                <div className="h-6 w-6 rounded-md flex items-center justify-center flex-shrink-0 shadow-sm" style={{ background: "linear-gradient(135deg,#f0a000,#c04020)" }}>
                  <svg xmlns="http://www.w3.org/2000/svg" className="h-3.5 w-3.5 text-white" viewBox="0 0 24 24" fill="none" stroke="currentColor" strokeWidth="2.5" strokeLinecap="round" strokeLinejoin="round"><polygon points="22 3 2 3 10 12.46 10 19 14 21 14 12.46 22 3"/></svg>
                </div>
                <span className="text-xs font-bold uppercase tracking-widest text-amber-700">Filter &amp; Sort</span>
              </div>

              {/* Filter bar — stacks on mobile, side-by-side on sm+ */}
              <div className="flex flex-col sm:flex-row sm:items-stretch divide-y sm:divide-y-0 sm:divide-x divide-slate-100">

                {/* ① Brand search */}
                <div className="flex flex-col gap-1.5 px-5 py-4 sm:w-64 sm:shrink-0">
                  <span className="text-[10px] font-bold uppercase tracking-widest text-slate-400">Brand</span>
                  <div className="relative">
                    <svg xmlns="http://www.w3.org/2000/svg" className="absolute left-2.5 top-1/2 -translate-y-1/2 h-3.5 w-3.5 text-slate-400 pointer-events-none" viewBox="0 0 24 24" fill="none" stroke="currentColor" strokeWidth="2.5" strokeLinecap="round" strokeLinejoin="round"><circle cx="11" cy="11" r="8"/><line x1="21" y1="21" x2="16.65" y2="16.65"/></svg>
                    <input
                      type="text"
                      placeholder="Search brand…"
                      value={brandSearch}
                      onChange={e => setBrandSearch(e.target.value)}
                      className="w-full pl-8 pr-8 py-1.5 text-sm bg-slate-50 border border-slate-200 rounded-lg text-foreground placeholder:text-slate-400 focus:outline-none focus:ring-2 focus:ring-amber-300 focus:border-amber-400 transition-all"
                    />
                    {brandSearch && (
                      <button onClick={() => setBrandSearch("")} className="absolute right-2.5 top-1/2 -translate-y-1/2 text-slate-400 hover:text-slate-600 transition-colors">
                        <svg xmlns="http://www.w3.org/2000/svg" className="h-3.5 w-3.5" viewBox="0 0 24 24" fill="none" stroke="currentColor" strokeWidth="2.5" strokeLinecap="round" strokeLinejoin="round"><line x1="18" y1="6" x2="6" y2="18"/><line x1="6" y1="6" x2="18" y2="18"/></svg>
                      </button>
                    )}
                  </div>
                </div>

                {/* ② Sort by */}
                <div className="flex flex-col gap-1.5 px-5 py-4 flex-1">
                  <span className="text-[10px] font-bold uppercase tracking-widest text-slate-400">Sort by</span>
                  <div className="flex gap-1.5 flex-wrap">
                    {([
                      { label: "Brand",      value: "brand" },
                      { label: "Target",     value: "target" },
                      { label: "MTD Sales",  value: "mtd" },
                      { label: "% Achieved", value: "pct" },
                    ] as const).map(col => (
                      <button
                        key={col.value}
                        onClick={() => {
                          if (brandSortCol === col.value) {
                            setBrandSortDir(d => d === "asc" ? "desc" : "asc");
                          } else {
                            setBrandSortCol(col.value);
                            setBrandSortDir("asc");
                          }
                        }}
                        className={`px-3.5 py-1.5 rounded-full text-xs font-semibold transition-all flex items-center gap-1 border ${
                          brandSortCol === col.value
                            ? "text-white border-transparent shadow-sm"
                            : "bg-white text-slate-500 border-slate-200 hover:border-amber-300 hover:text-amber-700"
                        }`}
                        style={brandSortCol === col.value ? { background: "linear-gradient(135deg,#f0a000,#c04020)" } : undefined}
                      >
                        {col.label}
                        {brandSortCol === col.value && (
                          <span className="font-bold">{brandSortDir === "asc" ? "↑" : "↓"}</span>
                        )}
                      </button>
                    ))}
                  </div>
                </div>

                {/* ③ Achievement filter */}
                <div className="flex flex-col gap-1.5 px-5 py-4 flex-1">
                  <span className="text-[10px] font-bold uppercase tracking-widest text-slate-400">Achievement</span>
                  <div className="flex gap-1.5 flex-wrap">
                    {[
                      { label: "All",                                                          value: "All",    color: "from-slate-600 to-slate-700" },
                      { label: `On pace ≥${timeGonePct}%`,                                    value: "onpace", color: "from-emerald-500 to-green-600" },
                      { label: `Lagging ${Math.round(timeGonePct * 0.5)}–${timeGonePct}%`,    value: "mid",    color: "from-amber-500 to-orange-500" },
                      { label: `Critical <${Math.round(timeGonePct * 0.5)}%`,                 value: "low",    color: "from-red-500 to-rose-600" },
                      { label: "No target",                                                    value: "none",   color: "from-slate-400 to-slate-500" },
                    ].map(opt => (
                      <button
                        key={opt.value}
                        onClick={() => setBrandAchievement(opt.value)}
                        className={`px-3 py-1 rounded-full text-[11px] font-semibold whitespace-nowrap transition-all border ${
                          brandAchievement === opt.value
                            ? `bg-gradient-to-r ${opt.color} text-white border-transparent shadow-sm`
                            : "bg-white text-slate-500 border-slate-200 hover:border-slate-300 hover:text-slate-700"
                        }`}
                      >
                        {opt.label}
                      </button>
                    ))}
                  </div>
                </div>

              </div>
            </div>

            {/* Brand table */}
            {(() => {
              const filtered = brandData
                .filter(br => brandSearch === "" || br.brand.toLowerCase().includes(brandSearch.toLowerCase()))
                .filter(br => {
                  if (brandAchievement === "All")    return true;
                  if (brandAchievement === "none")   return br.target === 0;
                  if (brandAchievement === "onpace") return br.target > 0 && (br.pct ?? 0) >= timeGonePct;
                  if (brandAchievement === "mid")    return br.target > 0 && (br.pct ?? 0) >= timeGonePct * 0.5 && (br.pct ?? 0) < timeGonePct;
                  if (brandAchievement === "low")    return br.target > 0 && (br.pct ?? 0) < timeGonePct * 0.5;
                  return true;
                })
                .sort((a, b) => {
                  let cmp = 0;
                  if (brandSortCol === "brand")  cmp = a.brand.localeCompare(b.brand);
                  if (brandSortCol === "target") cmp = a.target - b.target;
                  if (brandSortCol === "mtd")    cmp = a.mtd - b.mtd;
                  if (brandSortCol === "pct")    cmp = (a.pct ?? 0) - (b.pct ?? 0);
                  return brandSortDir === "asc" ? cmp : -cmp;
                });
              return (
                <div className="bg-card border border-border rounded-xl overflow-hidden">
                  <div className="px-5 py-4 border-b border-border flex items-center justify-between">
                    <div className="flex items-center gap-2">
                      <div className="h-7 w-7 rounded-lg shadow-sm flex items-center justify-center flex-shrink-0" style={{ background: "linear-gradient(135deg,#f0a000,#c04020)" }}>
                        <svg xmlns="http://www.w3.org/2000/svg" className="h-3.5 w-3.5 text-white" viewBox="0 0 24 24" fill="none" stroke="currentColor" strokeWidth="2" strokeLinecap="round" strokeLinejoin="round"><polyline points="22 12 18 12 15 21 9 3 6 12 2 12"/></svg>
                      </div>
                      <h2 className="text-sm font-semibold text-foreground">Brandwise Performance Detail</h2>
                    </div>
                    <span className="text-xs text-muted-foreground">{filtered.length} brand{filtered.length !== 1 ? "s" : ""}</span>
                  </div>
                  <div className="table-scroll-wrap">
                    <table className="w-full text-sm" style={{ minWidth: "540px" }}>
                      <colgroup>
                        <col style={{ width: "22%" }} />
                        <col style={{ width: "16%" }} />
                        <col style={{ width: "15%" }} />
                        <col style={{ width: "15%" }} />
                        <col style={{ width: "14%" }} />
                        <col style={{ width: "18%" }} />
                      </colgroup>
                      <thead>
                        <tr className="bg-gradient-to-r from-slate-800 to-slate-700">
                          <th className="text-left px-5 py-2.5 text-[11px] font-bold uppercase tracking-[0.07em] text-slate-200">Brand</th>
                          <th className="text-left px-5 py-2.5 text-[11px] font-bold uppercase tracking-[0.07em] text-slate-200">Principal</th>
                          <th className="text-right px-5 py-2.5 text-[11px] font-bold uppercase tracking-[0.07em] text-slate-200">Target</th>
                          <th className="text-right px-5 py-2.5 text-[11px] font-bold uppercase tracking-[0.07em] text-slate-200">MTD Sales</th>
                          <th className="text-right px-5 py-2.5 text-[11px] font-bold uppercase tracking-[0.07em] text-slate-200">% Achieved</th>
                          <th className="text-center px-5 py-2.5 text-[11px] font-bold uppercase tracking-[0.07em] text-slate-200">Progress</th>
                        </tr>
                      </thead>
                      <tbody className="divide-y divide-border/40">
                        {filtered.length === 0 ? (
                          <tr>
                            <td colSpan={6} className="px-5 py-8 text-center text-muted-foreground text-sm">
                              No brands match the selected filters.
                            </td>
                          </tr>
                        ) : filtered.map((br, i) => (
                          <tr key={br.brand} className={i % 2 === 0 ? "bg-card hover:bg-blue-50/40 transition-colors" : "bg-muted/40 hover:bg-blue-50/60 transition-colors"}>
                            <td className="px-5 py-3 font-medium text-foreground">{br.brand}</td>
                            <td className="px-5 py-3 text-muted-foreground">{br.supplier}</td>
                            <td className="px-5 py-3 text-right text-foreground">
                              {br.target > 0 ? fmtFull(br.target) : "—"}
                            </td>
                            <td className={`px-5 py-3 text-right font-medium ${br.mtd < 0 ? "text-red-600" : "text-foreground"}`}>
                              {fmtFull(br.mtd)}
                            </td>
                            <td className={`px-5 py-3 text-right font-bold ${br.target > 0 ? paceColor(br.pct ?? 0, timeGonePct) : "text-muted-foreground"}`}>
                              {br.target > 0 ? `${(br.pct ?? 0).toFixed(1)}%` : "—"}
                            </td>
                            <td className="px-5 py-3">
                              <div className="flex justify-center">
                                {br.target > 0 && (br.pct ?? 0) >= 0 ? (
                                  <div className="h-2 bg-muted rounded-full overflow-hidden w-24">
                                    <div
                                      className={`h-full rounded-full ${paceBg(br.pct ?? 0, timeGonePct)}`}
                                      style={{ width: `${Math.min(br.pct ?? 0, 100)}%` }}
                                    />
                                  </div>
                                ) : (
                                  <div className="h-2 w-24" />
                                )}
                              </div>
                            </td>
                          </tr>
                        ))}
                      </tbody>
                    </table>
                  </div>
                </div>
              );
            })()}
          </>
        )}

        {/* ─── KEY ACCOUNTS TAB ─── */}
        {activeTab === "accounts" && (
          <>
            {/* KAM summary — totals row */}
            <div className="grid grid-cols-2 gap-4">
              <KpiCard
                label="Total KA Target"
                value={`AED ${fmt(keyAccountsData.reduce((s,d) => s+d.target,0))}`}
                sub="June 2026"
                color="slate"
                icon={
                  <svg xmlns="http://www.w3.org/2000/svg" className="h-5 w-5 text-white" viewBox="0 0 24 24" fill="none" stroke="currentColor" strokeWidth="2" strokeLinecap="round" strokeLinejoin="round">
                    <circle cx="12" cy="12" r="10"/><circle cx="12" cy="12" r="6"/><circle cx="12" cy="12" r="2"/>
                  </svg>
                }
              />
              <KpiCard
                label="Total KA MTD Sales"
                value={`AED ${fmt(keyAccountsData.reduce((s,d) => s+d.mtd,0))}`}
                sub={reportDate}
                accent="text-blue-600 dark:text-blue-400"
                color="blue"
                icon={
                  <svg xmlns="http://www.w3.org/2000/svg" className="h-5 w-5 text-white" viewBox="0 0 24 24" fill="none" stroke="currentColor" strokeWidth="2" strokeLinecap="round" strokeLinejoin="round">
                    <polyline points="23 6 13.5 15.5 8.5 10.5 1 18"/><polyline points="17 6 23 6 23 12"/>
                  </svg>
                }
              />
            </div>

            {/* KAM chart + individual KAM cards side by side */}
            <div className="grid grid-cols-1 lg:grid-cols-3 gap-4">
              {/* Bar chart — spans 2 columns */}
              <div className="bg-card border border-border rounded-xl overflow-hidden lg:col-span-2">
                <div className="px-5 py-3.5 border-b border-border bg-gradient-to-r from-amber-50 to-orange-50/40 flex items-center gap-2.5">
                  <div className="h-7 w-7 rounded-lg shadow-sm flex items-center justify-center flex-shrink-0" style={{ background: "linear-gradient(135deg,#f0a000,#c04020)" }}>
                    <svg xmlns="http://www.w3.org/2000/svg" className="h-3.5 w-3.5 text-white" viewBox="0 0 24 24" fill="none" stroke="currentColor" strokeWidth="2" strokeLinecap="round" strokeLinejoin="round"><path d="M21 16V8a2 2 0 0 0-1-1.73l-7-4a2 2 0 0 0-2 0l-7 4A2 2 0 0 0 3 8v8a2 2 0 0 0 1 1.73l7 4a2 2 0 0 0 2 0l7-4A2 2 0 0 0 21 16z"/></svg>
                  </div>
                  <h2 className="text-sm font-semibold text-foreground tracking-tight">KAM: Target vs MTD Sales</h2>
                </div>
                <div className="p-5">
                <ResponsiveContainer width="100%" height={220}>
                  <BarChart data={kamData} barSize={64} barGap={8}>
                    <CartesianGrid strokeDasharray="3 3" stroke="hsl(214 32% 88%)" vertical={false} />
                    <XAxis dataKey="name" tick={{ fontSize: 13 }} tickLine={false} axisLine={false} />
                    <YAxis tickFormatter={fmt} tick={{ fontSize: 11 }} tickLine={false} axisLine={false} width={58} />
                    <Tooltip content={<CustomTooltip />} />
                    <Legend wrapperStyle={{ fontSize: 12 }} />
                    <Bar dataKey="target" name="Target"    fill={COLORS.slate} shape={<GlassBar />} />
                    <Bar dataKey="mtd"    name="MTD Sales" fill={COLORS.blue}  shape={<GlassBar />} />
                  </BarChart>
                </ResponsiveContainer>
                </div>
              </div>

              {/* Individual KAM cards stacked */}
              <div className="flex flex-col gap-4">
                {kamData.map((kam, idx) => {
                  const isOnPace = kam.pct >= timeGonePct;
                  const avatarGrads = ["from-amber-500 to-orange-700", "from-orange-500 to-red-700"];
                  const barGrad = isOnPace
                    ? "from-emerald-400 to-teal-500"
                    : kam.pct >= timeGonePct * 0.5 ? "from-amber-400 to-orange-500" : "from-red-400 to-red-600";
                  const accentBar = isOnPace
                    ? "from-emerald-500 to-teal-500"
                    : kam.pct >= timeGonePct * 0.5 ? "from-amber-400 to-orange-500" : "from-red-500 to-red-600";
                  return (
                    <div key={kam.name} className="bg-card border border-border rounded-xl overflow-hidden flex-1 shadow-sm">
                      <div className={`h-[3px] bg-gradient-to-r ${accentBar}`} />
                      <div className="p-4">
                        {/* Header: avatar + name + status pill */}
                        <div className="flex items-center gap-3 mb-3">
                          <div className={`h-10 w-10 rounded-xl bg-gradient-to-br ${avatarGrads[idx % 2]} shadow-sm flex items-center justify-center flex-shrink-0`}>
                            <span className="text-white font-bold text-base">{kam.name.charAt(0)}</span>
                          </div>
                          <div className="flex-1 min-w-0">
                            <p className="text-sm font-bold text-foreground leading-tight">{kam.name}</p>
                            <p className="text-[10px] text-muted-foreground uppercase tracking-wide font-medium">Key Account Manager</p>
                          </div>
                          <span className={`text-[10px] font-bold px-2 py-0.5 rounded-full flex-shrink-0 ${
                            isOnPace ? "bg-emerald-100 text-emerald-700 dark:bg-emerald-950 dark:text-emerald-400"
                                     : "bg-amber-100 text-amber-700 dark:bg-amber-950 dark:text-amber-400"
                          }`}>
                            {isOnPace ? "✓ On Pace" : "↓ Behind"}
                          </span>
                        </div>
                        {/* MTD value + target */}
                        <p className="text-2xl font-extrabold text-foreground tabular-nums">AED {fmt(kam.mtd)}</p>
                        <p className="text-xs text-muted-foreground mt-0.5">Target: AED {fmt(kam.target)}</p>
                        {/* Achievement % */}
                        <p className={`text-sm font-bold mt-2 ${paceColor(kam.pct, timeGonePct)}`}>{kam.pct.toFixed(1)}% achieved</p>
                        {/* Gradient progress bar */}
                        <div className="mt-2 h-2 rounded-full bg-muted overflow-hidden">
                          <div
                            className={`h-full rounded-full bg-gradient-to-r ${barGrad} transition-all`}
                            style={{ width: `${Math.min(kam.pct, 100)}%` }}
                          />
                        </div>
                        {/* Pace tick */}
                        <div className="relative h-4 mt-0.5">
                          <div
                            className="absolute top-0 w-px h-2.5 bg-amber-400/70"
                            style={{ left: `${Math.min(timeGonePct, 100)}%` }}
                          />
                          <span
                            className="absolute text-[9px] text-amber-600/80 font-semibold"
                            style={{ left: `${Math.min(timeGonePct, 100)}%`, top: "10px", transform: "translateX(-50%)" }}
                          >
                            {timeGonePct}% pace
                          </span>
                        </div>
                      </div>
                    </div>
                  );
                })}
              </div>
            </div>

            {/* Indomie & Other Brands % achievement per KAE — dual horizontal bar charts */}
            <div className="grid grid-cols-1 lg:grid-cols-2 gap-4">
              {/* Indomie */}
              <div className="bg-card border border-border rounded-xl overflow-hidden">
                <div className="px-5 py-3.5 border-b border-border bg-gradient-to-r from-orange-50 to-amber-50/40 flex items-center gap-2.5">
                  <div className="h-7 w-7 rounded-lg bg-gradient-to-br from-orange-500 to-orange-700 shadow-sm flex items-center justify-center flex-shrink-0">
                    <svg xmlns="http://www.w3.org/2000/svg" className="h-3.5 w-3.5 text-white" viewBox="0 0 24 24" fill="none" stroke="currentColor" strokeWidth="2" strokeLinecap="round" strokeLinejoin="round"><path d="M20.59 13.41l-7.17 7.17a2 2 0 0 1-2.83 0L2 12V2h10l8.59 8.59a2 2 0 0 1 0 2.82z"/><line x1="7" y1="7" x2="7.01" y2="7"/></svg>
                  </div>
                  <div>
                    <h2 className="text-sm font-semibold text-foreground tracking-tight">Indomie — % Achievement vs Time Gone</h2>
                    <p className="text-[11px] text-muted-foreground mt-0.5">Indomie MTD ÷ Indomie Target · dashed = {timeGonePct}% pace</p>
                  </div>
                </div>
                <div className="p-5">
                <ResponsiveContainer width="100%" height={220}>
                  <BarChart data={keyAccountsData} barSize={18} layout="vertical">
                    <CartesianGrid strokeDasharray="3 3" stroke="hsl(214 32% 88%)" horizontal={false} />
                    <XAxis type="number" domain={[0, (dataMax: number) => Math.ceil(Math.max(dataMax, timeGonePct) * 1.3 / 5) * 5]} unit="%" tick={{ fontSize: 10 }} tickLine={false} axisLine={false} />
                    <YAxis type="category" dataKey="manager" tick={{ fontSize: 11 }} tickLine={false} axisLine={false} width={90} />
                    <Tooltip formatter={(v: number, _: string, p) => {
                      const d = p.payload as typeof keyAccountsData[0];
                      return [`${v.toFixed(1)}% (AED ${fmtFull(d.indomie_mtd)} / ${fmtFull(d.indomie_target)})`, "Indomie"];
                    }} />
                    <ReferenceLine x={timeGonePct} stroke="#2563eb" strokeDasharray="5 3" strokeWidth={2}
                      label={{ value: `${timeGonePct}%`, position: "insideTopRight", fontSize: 9, fill: "#2563eb" }} />
                    <Bar dataKey={(d) => d.indomie_target > 0 ? +(d.indomie_mtd / d.indomie_target * 100).toFixed(1) : 0}
                      name="Indomie %" shape={<GlassBar />}>
                      {keyAccountsData.map(entry => {
                        const p = entry.indomie_target > 0 ? entry.indomie_mtd / entry.indomie_target * 100 : 0;
                        return <Cell key={entry.manager} fill={p >= timeGonePct ? COLORS.green : p >= timeGonePct * 0.5 ? COLORS.amber : COLORS.red} />;
                      })}
                    </Bar>
                  </BarChart>
                </ResponsiveContainer>
                </div>
              </div>

              {/* Other Brands */}
              <div className="bg-card border border-border rounded-xl overflow-hidden">
                <div className="px-5 py-3.5 border-b border-border bg-gradient-to-r from-amber-50 to-orange-50/40 flex items-center gap-2.5">
                  <div className="h-7 w-7 rounded-lg bg-gradient-to-br from-amber-500 to-orange-700 shadow-sm flex items-center justify-center flex-shrink-0">
                    <svg xmlns="http://www.w3.org/2000/svg" className="h-3.5 w-3.5 text-white" viewBox="0 0 24 24" fill="none" stroke="currentColor" strokeWidth="2" strokeLinecap="round" strokeLinejoin="round"><circle cx="12" cy="12" r="10"/><path d="M8.56 2.75c4.37 6.03 6.02 9.42 8.03 17.72m2.54-15.38c-3.72 4.35-8.94 5.66-16.88 5.85m19.5 1.9c-3.5-.93-6.63-.82-8.94 0-2.58.92-5.01 2.86-7.44 6.32"/></svg>
                  </div>
                  <div>
                    <h2 className="text-sm font-semibold text-foreground tracking-tight">Other Brands — % Achievement vs Time Gone</h2>
                    <p className="text-[11px] text-muted-foreground mt-0.5">Other Brands MTD ÷ Other Target · dashed = {timeGonePct}% pace</p>
                  </div>
                </div>
                <div className="p-5">
                <ResponsiveContainer width="100%" height={220}>
                  <BarChart data={keyAccountsData} barSize={18} layout="vertical">
                    <CartesianGrid strokeDasharray="3 3" stroke="hsl(214 32% 88%)" horizontal={false} />
                    <XAxis type="number" domain={[0, (dataMax: number) => Math.ceil(Math.max(dataMax, timeGonePct) * 1.3 / 5) * 5]} unit="%" tick={{ fontSize: 10 }} tickLine={false} axisLine={false} />
                    <YAxis type="category" dataKey="manager" tick={{ fontSize: 11 }} tickLine={false} axisLine={false} width={90} />
                    <Tooltip formatter={(v: number, _: string, p) => {
                      const d = p.payload as typeof keyAccountsData[0];
                      return [`${v.toFixed(1)}% (AED ${fmtFull(d.other_mtd)} / ${fmtFull(d.other_target)})`, "Other Brands"];
                    }} />
                    <ReferenceLine x={timeGonePct} stroke="#2563eb" strokeDasharray="5 3" strokeWidth={2}
                      label={{ value: `${timeGonePct}%`, position: "insideTopRight", fontSize: 9, fill: "#2563eb" }} />
                    <Bar dataKey={(d) => d.other_target > 0 ? +(d.other_mtd / d.other_target * 100).toFixed(1) : 0}
                      name="Other Brands %" shape={<GlassBar />}>
                      {keyAccountsData.map((entry: KeyAccountRow) => {
                        const p = entry.other_target > 0 ? entry.other_mtd / entry.other_target * 100 : 0;
                        return <Cell key={entry.manager} fill={p >= timeGonePct ? COLORS.green : p >= timeGonePct * 0.5 ? COLORS.amber : COLORS.red} />;
                      })}
                    </Bar>
                  </BarChart>
                </ResponsiveContainer>
                </div>
              </div>
            </div>

            {/* KA detail table grouped by KAM */}
            <div className="bg-card border border-border rounded-xl overflow-hidden">
              <div className="px-5 py-4 border-b border-border">
                <div className="flex items-center gap-2">
                  <div className="h-7 w-7 rounded-lg bg-gradient-to-br from-emerald-500 to-emerald-700 shadow-sm flex items-center justify-center flex-shrink-0">
                    <svg xmlns="http://www.w3.org/2000/svg" className="h-3.5 w-3.5 text-white" viewBox="0 0 24 24" fill="none" stroke="currentColor" strokeWidth="2" strokeLinecap="round" strokeLinejoin="round"><line x1="8" y1="6" x2="21" y2="6"/><line x1="8" y1="12" x2="21" y2="12"/><line x1="8" y1="18" x2="21" y2="18"/><line x1="3" y1="6" x2="3.01" y2="6"/><line x1="3" y1="12" x2="3.01" y2="12"/><line x1="3" y1="18" x2="3.01" y2="18"/></svg>
                  </div>
                  <h2 className="text-sm font-semibold text-foreground">Key Accounts Detail by KAM</h2>
                </div>
              </div>
              <div className="table-scroll-wrap">
                <table className="w-full text-sm table-fixed min-w-[940px]">
                  <colgroup>
                    <col className="w-24" />
                    <col className="w-20" />
                    <col style={{ width: "240px" }} />
                    <col className="w-36" />
                    <col className="w-36" />
                    <col className="w-36" />
                    <col className="w-24" />
                  </colgroup>
                  <thead>
                    <tr className="bg-gradient-to-r from-slate-800 to-slate-700">
                      <th className="text-left px-4 py-2.5 text-[11px] font-bold uppercase tracking-[0.07em] text-slate-200">KAM</th>
                      <th className="text-left px-4 py-2.5 text-[11px] font-bold uppercase tracking-[0.07em] text-slate-200">KAE</th>
                      <th className="text-left px-4 py-2.5 text-[11px] font-bold uppercase tracking-[0.07em] text-slate-200">Customer Group</th>
                      <th className="text-right px-4 py-2.5 text-[11px] font-bold uppercase tracking-[0.07em] text-slate-200 whitespace-nowrap">Target (AED)</th>
                      <th className="text-right px-4 py-2.5 text-[11px] font-bold uppercase tracking-[0.07em] text-slate-200 whitespace-nowrap">MTD Sales (AED)</th>
                      <th className="text-right px-4 py-2.5 text-[11px] font-bold uppercase tracking-[0.07em] text-slate-200 whitespace-nowrap">Balance (AED)</th>
                      <th className="text-center px-4 py-2.5 text-[11px] font-bold uppercase tracking-[0.07em] text-slate-200">% Ach</th>
                    </tr>
                  </thead>
                  <tbody className="divide-y divide-border/40">
                    {["Deepshikha", "Rinu"].flatMap(kamName => {
                      const kaes = keyAccountsData.filter((d: KeyAccountRow) => d.kam === kamName);
                      const kamTotals = kamData.find((k: KamRow) => k.name === kamName)!;
                      return [
                        ...kaes.map((ka: KeyAccountRow, i: number) => (
                          <tr key={ka.manager} className={i % 2 === 0 ? "bg-card hover:bg-blue-50/40 transition-colors" : "bg-muted/40 hover:bg-blue-50/60 transition-colors"}>
                            <td className="px-4 py-3 text-xs text-muted-foreground">{i === 0 ? kamName : ""}</td>
                            <td className="px-4 py-3 font-medium text-foreground">{ka.manager}</td>
                            <td className="px-4 py-3 text-muted-foreground text-xs leading-relaxed">{ka.group}</td>
                            <td className="px-4 py-3 text-right text-foreground">{fmtFull(ka.target)}</td>
                            <td className="px-4 py-3 text-right text-foreground">{fmtFull(ka.mtd)}</td>
                            <td className="px-4 py-3 text-right text-amber-600">{fmtFull(bal(ka.target, ka.mtd))}</td>
                            <td className={`px-4 py-3 text-center font-bold ${paceColor(ka.pct, timeGonePct)}`}>{ka.pct.toFixed(1)}%</td>
                          </tr>
                        )),
                        <tr key={`${kamName}-total`} className="bg-blue-50 font-semibold border-t border-border">
                          <td className="px-4 py-2.5 text-foreground text-xs" colSpan={3}>{kamName} Total</td>
                          <td className="px-4 py-2.5 text-right text-foreground">{fmtFull(kamTotals.target)}</td>
                          <td className="px-4 py-2.5 text-right text-blue-600">{fmtFull(kamTotals.mtd)}</td>
                          <td className="px-4 py-2.5 text-right text-amber-600">{fmtFull(bal(kamTotals.target, kamTotals.mtd))}</td>
                          <td className={`px-4 py-2.5 text-center font-bold ${paceColor(kamTotals.pct, timeGonePct)}`}>{kamTotals.pct.toFixed(1)}%</td>
                        </tr>,
                      ];
                    })}
                  </tbody>
                  <tfoot className="border-t-2 border-border">
                    <tr className="bg-blue-100 font-semibold">
                      <td className="px-4 py-3 text-foreground" colSpan={3}>Grand Total</td>
                      <td className="px-4 py-3 text-right text-foreground">{fmtFull(kaTotalTarget)}</td>
                      <td className="px-4 py-3 text-right text-blue-600">{fmtFull(kaTotalMTD)}</td>
                      <td className="px-4 py-3 text-right text-amber-600">{fmtFull(kaTotalBal)}</td>
                      <td className={`px-4 py-3 text-center font-bold ${paceColor(kaTotalPct, timeGonePct)}`}>
                        {kaTotalPct.toFixed(1)}%
                      </td>
                    </tr>
                  </tfoot>
                </table>
              </div>
            </div>
          </>
        )}
      </main>

      <footer className="border-t border-border bg-card px-6 py-3 mt-8">
        <div className="max-w-[1400px] mx-auto text-xs text-muted-foreground">
          Data source: SALES_VS._TARGET — {reportDate} · Retail Channel · Time Gone: {timeGonePct}% ({daysGone}/{daysTotal} days)
        </div>
      </footer>
    </div>

    {/* ── PRINT REPORT ─────────────────────────────────────────────────── */}
    <div className="print-only" style={{ fontFamily: "system-ui,sans-serif", color: "#111", background: "#fff", padding: "0" }}>

      {/* Report header */}
      <div style={{ borderBottom: "2px solid #334155", paddingBottom: 10, marginBottom: 12 }}>
        <div style={{ fontSize: 18, fontWeight: 700 }}>Sales vs. Target — Executive Report</div>
        <div style={{ fontSize: 11, color: "#64748b", marginTop: 2 }}>
          Retail Channel · {reportDate} · Time Gone: {timeGonePct}% ({daysGone}/{daysTotal} days)
        </div>
      </div>

      {/* Executive Alerts */}
      {(() => {
        const overallBehind = overallKPIs.achievementPct < timeGonePct;
        const gapPts = Math.abs(overallKPIs.achievementPct - timeGonePct).toFixed(1);
        const atRisk = [...supervisorData].filter(s => s.pct < timeGonePct - 10);
        const top = [...supervisorData].sort((a,b) => b.pct - a.pct)[0];
        const bottom = [...supervisorData].sort((a,b) => a.pct - b.pct)[0];
        const pills: { cls: string; text: string }[] = [];
        if (overallBehind) pills.push({ cls: "pr-alert-danger", text: `⚠ Overall behind pace by ${gapPts}% — needs AED ${fmt(requiredDaily)}/day to recover` });
        else               pills.push({ cls: "pr-alert-good",   text: `✓ Overall on track — ${gapPts}% ahead of pace` });
        if (atRisk.length) {
          const names = atRisk.slice(0,3).map(s=>s.name).join(", ") + (atRisk.length > 3 ? ` +${atRisk.length-3} more` : "");
          pills.push({ cls: "pr-alert-warn", text: `⚠ ${atRisk.length} supervisor${atRisk.length>1?"s":""} behind: ${names}` });
        }
        if (top)    pills.push({ cls: "pr-alert-good",   text: `✓ Top performer: ${top.name} at ${top.pct.toFixed(1)}%` });
        if (bottom && bottom.name !== top?.name)
                    pills.push({ cls: "pr-alert-danger", text: `⚠ Most at risk: ${bottom.name} at ${bottom.pct.toFixed(1)}% (${(timeGonePct - bottom.pct).toFixed(1)}% below pace)` });
        return (
          <div className="pr-alert-strip">
            <span className="pr-alert-label">Executive Alerts</span>
            {pills.map((p,i) => <span key={i} className={`pr-alert-pill ${p.cls}`}>{p.text}</span>)}
          </div>
        );
      })()}

      {/* 1 — Overall KPIs */}
      <div className="pr-section">
        <h2>Overall KPIs</h2>
        <div className="pr-kpi-grid">
          <div className="pr-kpi">
            <div className="label">Total Target</div>
            <div className="value">AED {fmt(overallKPIs.totalTarget)}</div>
            <div className="sub">June 2026</div>
          </div>
          <div className="pr-kpi">
            <div className="label">MTD Sales</div>
            <div className="value pr-blue">AED {fmt(achievedMTD)}</div>
            <div className="sub">as of {reportDate}</div>
          </div>
          <div className="pr-kpi">
            <div className="label">% Achieved</div>
            <div className={`value ${overallKPIs.achievementPct >= timeGonePct ? "pr-green" : overallKPIs.achievementPct >= timeGonePct * 0.5 ? "pr-amber" : "pr-red"}`}>
              {overallKPIs.achievementPct.toFixed(1)}%
            </div>
            <div className="sub">vs. {timeGonePct}% time gone</div>
          </div>
          <div className="pr-kpi">
            <div className="label">Balance to Go</div>
            <div className="value pr-amber">AED {fmt(bal(overallKPIs.totalTarget, achievedMTD))}</div>
            <div className="sub">in {daysRemaining} days remaining</div>
          </div>
        </div>
        <div className="pr-kpi-grid">
          <div className="pr-kpi">
            <div className="label">Projected Month-End</div>
            <div className={`value ${projectedPct >= 100 ? "pr-green" : projectedPct >= 80 ? "pr-amber" : "pr-red"}`}>{projectedPct.toFixed(1)}%</div>
            <div className="sub">AED {fmt(projectedSales)}</div>
          </div>
          <div className="pr-kpi">
            <div className="label">Required Daily Rate</div>
            <div className="value">AED {fmt(requiredDaily)}</div>
            <div className="sub">to hit 100% in {daysRemaining} days</div>
          </div>
          <div className="pr-kpi">
            <div className="label">Actual Daily Average</div>
            <div className="value pr-blue">AED {fmt(actualDaily)}</div>
            <div className="sub">over {daysGone} days so far</div>
          </div>
          <div className="pr-kpi">
            <div className="label">Daily Gap</div>
            <div className={`value ${runRateGap <= 0 ? "pr-green" : "pr-red"}`}>
              {runRateGap <= 0 ? "▲" : "▼"} AED {fmt(Math.abs(runRateGap))}
            </div>
            <div className="sub">{runRateGap <= 0 ? "above required pace" : "extra per day needed"}</div>
          </div>
        </div>
      </div>

      {/* 2 — Manager Performance */}
      <div className="pr-section">
        <h2>Manager Performance</h2>
        <table className="pr-table">
          <thead>
            <tr>
              <th>Manager</th>
              <th className="r">Target (AED)</th>
              <th className="r">MTD Sales (AED)</th>
              <th className="r">Balance (AED)</th>
              <th className="r">% Achieved</th>
              <th className="r">Proj. EOM</th>
            </tr>
          </thead>
          <tbody className="divide-y divide-border/40">
            {[...managerData].sort((a,b) => b.pct - a.pct).map(mg => {
              const mgProj = daysGone > 0 && mg.target > 0 ? +((mg.mtd/daysGone)*daysTotal/mg.target*100).toFixed(1) : 0;
              return (
                <tr key={mg.name}>
                  <td style={{ fontWeight: 600 }}>{mg.name}</td>
                  <td className="r">{fmtFull(mg.target)}</td>
                  <td className="r pr-blue">{fmtFull(mg.mtd)}</td>
                  <td className="r pr-amber">{fmtFull(bal(mg.target, mg.mtd))}</td>
                  <td className={`r ${mg.pct >= timeGonePct ? "pr-green" : mg.pct >= timeGonePct * 0.5 ? "pr-amber" : "pr-red"}`} style={{ fontWeight:700 }}>{mg.pct.toFixed(1)}%</td>
                  <td className={`r ${mgProj >= 100 ? "pr-green" : mgProj >= 80 ? "pr-amber" : "pr-red"}`} style={{ fontWeight:600 }}>{mgProj.toFixed(1)}%</td>
                </tr>
              );
            })}
          </tbody>
          <tfoot>
            <tr>
              <td>Total</td>
              <td className="r">{fmtFull(overallKPIs.totalTarget)}</td>
              <td className="r pr-blue">{fmtFull(overallKPIs.totalMTD)}</td>
              <td className="r pr-amber">{fmtFull(bal(overallKPIs.totalTarget, overallKPIs.totalMTD))}</td>
              <td className="r" style={{ fontWeight:700 }}>{overallKPIs.achievementPct.toFixed(1)}%</td>
              <td className="r" style={{ fontWeight:700 }}>{projectedPct.toFixed(1)}%</td>
            </tr>
          </tfoot>
        </table>
      </div>

      {/* 3 — Supervisor Performance */}
      <div className="pr-section">
        <h2>Supervisor Performance</h2>
        <table className="pr-table">
          <thead>
            <tr>
              <th>Supervisor</th>
              <th className="r">Target (AED)</th>
              <th className="r">MTD Sales (AED)</th>
              <th className="r">Balance (AED)</th>
              <th className="r">% Achieved</th>
              <th className="r">Proj. EOM</th>
            </tr>
          </thead>
          <tbody className="divide-y divide-border/40">
            {[...supervisorWithProj].sort((a,b) => b.pct - a.pct).map(sv => (
              <tr key={sv.name}>
                <td style={{ fontWeight:600 }}>{sv.name}</td>
                <td className="r">{fmtFull(sv.target)}</td>
                <td className="r pr-blue">{fmtFull(sv.mtd)}</td>
                <td className="r pr-amber">{fmtFull(bal(sv.target, sv.mtd))}</td>
                <td className={`r ${sv.pct >= timeGonePct ? "pr-green" : sv.pct >= timeGonePct * 0.5 ? "pr-amber" : "pr-red"}`} style={{ fontWeight:700 }}>{sv.pct.toFixed(1)}%</td>
                <td className={`r ${sv.proj >= 100 ? "pr-green" : sv.proj >= 80 ? "pr-amber" : "pr-red"}`} style={{ fontWeight:600 }}>{sv.proj.toFixed(1)}%</td>
              </tr>
            ))}
          </tbody>
          <tfoot>
            <tr>
              <td>Total</td>
              <td className="r">{fmtFull(overallKPIs.totalTarget)}</td>
              <td className="r pr-blue">{fmtFull(overallKPIs.totalMTD)}</td>
              <td className="r pr-amber">{fmtFull(bal(overallKPIs.totalTarget, overallKPIs.totalMTD))}</td>
              <td className="r" style={{ fontWeight:700 }}>{overallKPIs.achievementPct.toFixed(1)}%</td>
              <td className="r" style={{ fontWeight:700 }}>{projectedPct.toFixed(1)}%</td>
            </tr>
          </tfoot>
        </table>
      </div>

      {/* 4 — Key Account Managers */}
      <div className="pr-section">
        <h2>Key Account Managers</h2>
        <table className="pr-table">
          <thead>
            <tr>
              <th>KAM</th>
              <th>Customer Group</th>
              <th className="r">Target (AED)</th>
              <th className="r">MTD Sales (AED)</th>
              <th className="r">Balance (AED)</th>
              <th className="r">% Achieved</th>
            </tr>
          </thead>
          <tbody className="divide-y divide-border/40">
            {keyAccountsData.map((ka: KeyAccountRow, i: number) => (
              <tr key={i}>
                <td style={{ fontWeight:600 }}>{ka.kam}</td>
                <td style={{ color:"#64748b", fontSize:9 }}>{ka.group}</td>
                <td className="r">{fmtFull(ka.target)}</td>
                <td className="r pr-blue">{fmtFull(ka.mtd)}</td>
                <td className="r pr-amber">{fmtFull(bal(ka.target, ka.mtd))}</td>
                <td className={`r ${ka.pct >= timeGonePct ? "pr-green" : ka.pct >= timeGonePct * 0.5 ? "pr-amber" : "pr-red"}`} style={{ fontWeight:700 }}>{ka.pct.toFixed(1)}%</td>
              </tr>
            ))}
          </tbody>
          <tfoot>
            <tr>
              <td colSpan={2}>Grand Total</td>
              <td className="r">{fmtFull(kaTotalTarget)}</td>
              <td className="r pr-blue">{fmtFull(kaTotalMTD)}</td>
              <td className="r pr-amber">{fmtFull(kaTotalBal)}</td>
              <td className="r" style={{ fontWeight:700 }}>{kaTotalPct.toFixed(1)}%</td>
            </tr>
          </tfoot>
        </table>
      </div>

      {/* 5 — Smart Insights */}
      {(() => {
        const svSorted = [...supervisorData].sort((a,b) => b.pct - a.pct);
        const top = svSorted[0];
        const bottom = svSorted[svSorted.length - 1];
        const atRisk = supervisorData.filter((s: typeof supervisorData[0]) => s.pct < timeGonePct - 10);
        const overallBehind = overallKPIs.achievementPct < timeGonePct;
        const gapPts = Math.abs(overallKPIs.achievementPct - timeGonePct).toFixed(1);
        const kaeTop = [...kamData].sort((a,b) => (b.pct??0) - (a.pct??0))[0];
        const kaeBottom = [...kamData].sort((a,b) => (a.pct??0) - (b.pct??0))[0];
        type Card = { kind: "positive"|"negative"|"neutral"; headline: string; detail: string };
        const cards: Card[] = [];
        if (overallBehind)
          cards.push({ kind:"negative", headline:`${gapPts}% behind monthly pace`, detail:`At current run-rate the team will close at ~${projectedPct.toFixed(0)}% (AED ${fmt(projectedSales)}). Need AED ${fmt(requiredDaily - actualDaily)} extra per day.` });
        else
          cards.push({ kind:"positive", headline:`${gapPts}% ahead of pace`, detail:`Run-rate projects ${projectedPct.toFixed(0)}% month-end close (AED ${fmt(projectedSales)}).` });
        if (top)   cards.push({ kind:"positive", headline:`Top supervisor: ${top.name} at ${top.pct.toFixed(1)}%`, detail:`${top.pct.toFixed(1)}% achieved vs ${timeGonePct}% time gone. AED ${fmt(top.mtd)} sold of AED ${fmt(top.target)} target.` });
        if (bottom && bottom.name !== top?.name)
                   cards.push({ kind:"negative", headline:`Most at risk: ${bottom.name} — ${bottom.pct.toFixed(1)}% achieved`, detail:`${(timeGonePct - bottom.pct).toFixed(1)}% below pace. Immediate action needed to avoid significant shortfall.` });
        if (atRisk.length)
          cards.push({ kind:"negative", headline:`${atRisk.length} supervisor${atRisk.length>1?"s":""} significantly behind`, detail:atRisk.map((s: typeof atRisk[0])=>`${s.name} (${s.pct.toFixed(1)}%)`).join(", ") });
        if (kaeTop) cards.push({ kind:"positive", headline:`Top KAE: ${kaeTop.name} at ${(kaeTop.pct??0).toFixed(1)}%`, detail:`Leading key account executive. MTD AED ${fmt(kaeTop.mtd)} vs AED ${fmt(kaeTop.target)} target.` });
        if (kaeBottom && kaeBottom.name !== kaeTop?.name)
          cards.push({ kind:"neutral", headline:`KAE to watch: ${kaeBottom.name} at ${(kaeBottom.pct??0).toFixed(1)}%`, detail:`MTD AED ${fmt(kaeBottom.mtd)} vs AED ${fmt(kaeBottom.target)} target.` });
        const brandsWithTarget = brandData.filter((b: typeof brandData[0]) => b.target > 0);
        const topBrand   = [...brandsWithTarget].sort((a,b) => (b.pct??0) - (a.pct??0))[0];
        const worstBrand = [...brandsWithTarget].sort((a,b) => (a.pct??0) - (b.pct??0))[0];
        if (topBrand)
          cards.push({ kind:"positive", headline:`Top brand: ${topBrand.brand} at ${(topBrand.pct??0).toFixed(1)}%`, detail:`Leading brand by achievement. MTD AED ${fmt(topBrand.mtd)} vs AED ${fmt(topBrand.target)} target.` });
        if (worstBrand && worstBrand.brand !== topBrand?.brand)
          cards.push({ kind: (worstBrand.pct??0) < timeGonePct - 15 ? "negative" : "neutral", headline:`Brand to watch: ${worstBrand.brand} at ${(worstBrand.pct??0).toFixed(1)}%`, detail:`${(timeGonePct - (worstBrand.pct??0)).toFixed(1)}% below pace. MTD AED ${fmt(worstBrand.mtd)} vs AED ${fmt(worstBrand.target)} target.` });
        const cardClass = { positive:"pr-insight-positive", negative:"pr-insight-negative", neutral:"pr-insight-neutral" };
        const badgeLabel = { positive:"POSITIVE", negative:"RISK", neutral:"INFO" };
        return (
          <div className="pr-section">
            <h2>Smart Insights</h2>
            <div className="pr-insights-grid">
              {cards.map((c,i) => (
                <div key={i} className={`pr-insight-card ${cardClass[c.kind]}`}>
                  <div className="pr-insight-badge">{badgeLabel[c.kind]}</div>
                  <div className="pr-insight-headline">{c.headline}</div>
                  <div className="pr-insight-detail">{c.detail}</div>
                </div>
              ))}
            </div>
          </div>
        );
      })()}

    </div>
    </>
  );
}
