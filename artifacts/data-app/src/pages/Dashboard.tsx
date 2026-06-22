import { useState, useEffect, useRef } from "react";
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

function pctColor(pct: number) {
  if (pct >= 70) return "text-emerald-600 dark:text-emerald-400";
  if (pct >= 50) return "text-blue-600 dark:text-blue-400";
  if (pct >= 35) return "text-amber-600 dark:text-amber-400";
  return "text-red-600 dark:text-red-400";
}

function pctBg(pct: number) {
  if (pct >= 70) return "bg-emerald-500";
  if (pct >= 50) return "bg-blue-500";
  if (pct >= 35) return "bg-amber-500";
  return "bg-red-500";
}

const bal = (target: number, mtd: number) => Math.max(0, target - mtd);

/* ── Glass bar custom shape ───────────────────────────────────────────── */
interface GlassBarProps {
  x?: number; y?: number; width?: number; height?: number; fill?: string;
}
const GlassBar = ({ x = 0, y = 0, width = 0, height = 0, fill = "#6366f1" }: GlassBarProps) => {
  if (!height || height <= 0 || !width || width <= 0) return null;
  const id = `gb${fill.replace(/[^a-z0-9]/gi, "")}`;
  const r  = Math.min(4, width / 2, height / 2);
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
      <rect x={x} y={y} width={width} height={height} fill={`url(#${id})`} rx={r} ry={r} />
      {/* top sheen */}
      <rect x={x + 1} y={y + 1} width={width - 2} height={sheenH} fill={`url(#${id}s)`} rx={r - 1} ry={r - 1} />
      {/* left edge highlight */}
      <rect x={x + 1} y={y + r} width={Math.min(2, width - 2)} height={height - r * 2} fill="white" fillOpacity={0.18} />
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
  indigo:  "from-indigo-500 to-indigo-700",
  blue:    "from-blue-500 to-blue-700",
  emerald: "from-emerald-500 to-emerald-700",
  slate:   "from-slate-500 to-slate-700",
  amber:   "from-amber-400 to-orange-600",
  violet:  "from-violet-500 to-violet-700",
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

type Tab = "overview" | "managerkpi" | "supervisors" | "brands" | "accounts" | "aeperf" | "executives";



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
  const [aeSortCol, setAeSortCol] = useState<"pct" | "mtd" | "target" | "balance" | "proj" | "reqDay">("pct");
  const [aeSortDir, setAeSortDir] = useState<"desc" | "asc">("desc");
  const [aeSvFilter, setAeSvFilter] = useState<string>("All");
  const [cpSupervisor, setCpSupervisor] = useState<string>("All");
  const [cpZone, setCpZone] = useState<string>("All");
  const [cpKam, setCpKam] = useState<string>("All");
  const [cpBrand, setCpBrand] = useState<string>("All");
  const [cpSortCol, setCpSortCol] = useState<"pct" | "mtd" | "target" | "balance">("pct");
  const [cpSortDir, setCpSortDir] = useState<"desc" | "asc">("desc");
  const [brandSortCol, setBrandSortCol] = useState<"brand" | "target" | "mtd" | "pct">("brand");
  const [brandSortDir, setBrandSortDir] = useState<"asc" | "desc">("asc");

  // ── Upload-first landing screen ──────────────────────────────────────────────
  if (!data && !loading) {
    return (
      <div className="min-h-screen flex flex-col items-center justify-center gap-6 px-6"
        style={{ background: "linear-gradient(135deg,#1e1b4b 0%,#1e3a5f 60%,#0f172a 100%)" }}>
        <input ref={fileInputRef} type="file" accept=".xlsx,.xls" className="hidden"
          onChange={e => { const f = e.target.files?.[0]; if (f) void loadFile(f); e.target.value = ""; }} />

        {/* Logo */}
        <div className="h-16 w-16 rounded-2xl flex items-center justify-center"
          style={{ background: "linear-gradient(135deg,#6366f1,#3b82f6)", boxShadow: "0 0 28px 4px rgba(99,102,241,0.5)" }}>
          <svg xmlns="http://www.w3.org/2000/svg" className="h-8 w-8 text-white" viewBox="0 0 24 24" fill="none" stroke="currentColor" strokeWidth="2.2" strokeLinecap="round" strokeLinejoin="round">
            <polyline points="22 12 18 12 15 21 9 3 6 12 2 12"/>
          </svg>
        </div>

        <div className="text-center">
          <h1 className="text-3xl font-extrabold text-white tracking-tight" style={{ fontFamily:"'Space Grotesk',sans-serif" }}>
            Sales vs. Target Dashboard
          </h1>
          <p className="text-blue-300 text-sm mt-2">Upload your Excel file to get started</p>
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
          className="cursor-pointer border-2 border-dashed border-white/25 hover:border-indigo-400/60 rounded-2xl p-10 max-w-md w-full flex flex-col items-center gap-4 transition-colors group"
          style={{ background: "rgba(255,255,255,0.04)" }}
          onDragOver={e => e.preventDefault()}
          onDrop={e => { e.preventDefault(); const f = e.dataTransfer.files[0]; if (f) void loadFile(f); }}
        >
          <div className="h-12 w-12 rounded-xl bg-indigo-500/20 flex items-center justify-center group-hover:bg-indigo-500/30 transition-colors">
            <svg xmlns="http://www.w3.org/2000/svg" className="h-6 w-6 text-indigo-300" viewBox="0 0 24 24" fill="none" stroke="currentColor" strokeWidth="2" strokeLinecap="round" strokeLinejoin="round">
              <path d="M21 15v4a2 2 0 0 1-2 2H5a2 2 0 0 1-2-2v-4"/>
              <polyline points="17 8 12 3 7 8"/>
              <line x1="12" y1="3" x2="12" y2="15"/>
            </svg>
          </div>
          <div className="text-center">
            <p className="text-white font-semibold text-sm">Click to upload or drag &amp; drop</p>
            <p className="text-slate-400 text-xs mt-1">Excel files only (.xlsx, .xls)</p>
          </div>
          <div className="px-5 py-2 rounded-lg bg-indigo-600 hover:bg-indigo-500 text-white text-sm font-semibold transition-colors">
            Choose File
          </div>
        </div>

        <p className="text-slate-500 text-xs">File is read locally — nothing is uploaded to a server</p>
      </div>
    );
  }

  if (loading) {
    return (
      <div className="min-h-screen flex items-center justify-center"
        style={{ background: "linear-gradient(135deg,#1e1b4b 0%,#1e3a5f 60%,#0f172a 100%)" }}>
        <div className="text-center space-y-3">
          <div className="w-8 h-8 border-2 border-indigo-400 border-t-transparent rounded-full animate-spin mx-auto" />
          <p className="text-sm text-blue-300">Reading your file…</p>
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
    { id: "overview",    label: "Overview" },
    { id: "managerkpi",  label: "Managers KPI" },
    { id: "supervisors", label: "Supervisors KPI" },
    { id: "accounts",    label: "KAM KPI" },
    { id: "aeperf",      label: "AEs Performance" },
    { id: "executives",  label: "Executives KPI" },
    { id: "brands",      label: "Brand Performance" },
  ];
  const tabIcons: Record<Tab, React.ReactNode> = {
    overview:    <svg xmlns="http://www.w3.org/2000/svg" className="h-3.5 w-3.5" viewBox="0 0 24 24" fill="none" stroke="currentColor" strokeWidth="2" strokeLinecap="round" strokeLinejoin="round"><rect x="3" y="3" width="7" height="7"/><rect x="14" y="3" width="7" height="7"/><rect x="14" y="14" width="7" height="7"/><rect x="3" y="14" width="7" height="7"/></svg>,
    managerkpi:  <svg xmlns="http://www.w3.org/2000/svg" className="h-3.5 w-3.5" viewBox="0 0 24 24" fill="none" stroke="currentColor" strokeWidth="2" strokeLinecap="round" strokeLinejoin="round"><path d="M17 21v-2a4 4 0 0 0-4-4H5a4 4 0 0 0-4 4v2"/><circle cx="9" cy="7" r="4"/><path d="M23 21v-2a4 4 0 0 0-3-3.87"/><path d="M16 3.13a4 4 0 0 1 0 7.75"/></svg>,
    supervisors: <svg xmlns="http://www.w3.org/2000/svg" className="h-3.5 w-3.5" viewBox="0 0 24 24" fill="none" stroke="currentColor" strokeWidth="2" strokeLinecap="round" strokeLinejoin="round"><path d="M3 9l9-7 9 7v11a2 2 0 0 1-2 2H5a2 2 0 0 1-2-2z"/><polyline points="9 22 9 12 15 12 15 22"/></svg>,
    accounts:    <svg xmlns="http://www.w3.org/2000/svg" className="h-3.5 w-3.5" viewBox="0 0 24 24" fill="none" stroke="currentColor" strokeWidth="2" strokeLinecap="round" strokeLinejoin="round"><path d="M21 16V8a2 2 0 0 0-1-1.73l-7-4a2 2 0 0 0-2 0l-7 4A2 2 0 0 0 3 8v8a2 2 0 0 0 1 1.73l7 4a2 2 0 0 0 2 0l7-4A2 2 0 0 0 21 16z"/></svg>,
    aeperf:      <svg xmlns="http://www.w3.org/2000/svg" className="h-3.5 w-3.5" viewBox="0 0 24 24" fill="none" stroke="currentColor" strokeWidth="2" strokeLinecap="round" strokeLinejoin="round"><path d="M3 3v18h18"/><path d="M7 16l4-4 4 4 4-8"/></svg>,
    executives:  <svg xmlns="http://www.w3.org/2000/svg" className="h-3.5 w-3.5" viewBox="0 0 24 24" fill="none" stroke="currentColor" strokeWidth="2" strokeLinecap="round" strokeLinejoin="round"><path d="M20 21v-2a4 4 0 0 0-4-4H8a4 4 0 0 0-4 4v2"/><circle cx="12" cy="7" r="4"/></svg>,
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

  return (
    <>
    <div className="screen-only min-h-screen bg-background">
      {/* Header */}
      <header className="header-animated px-3 sm:px-6 py-3 sm:py-5">
        <div className="max-w-[1400px] mx-auto flex items-center justify-between gap-2">
          <div className="flex items-center gap-2 sm:gap-3 min-w-0">
            {/* Icon mark */}
            <div className="h-8 w-8 sm:h-10 sm:w-10 rounded-xl flex items-center justify-center flex-shrink-0"
              style={{ background: "linear-gradient(135deg,#6366f1,#3b82f6)", boxShadow: "0 0 14px 2px rgba(99,102,241,0.45)" }}>
              <svg xmlns="http://www.w3.org/2000/svg" className="h-4 w-4 sm:h-5 sm:w-5 text-white" viewBox="0 0 24 24" fill="none" stroke="currentColor" strokeWidth="2.2" strokeLinecap="round" strokeLinejoin="round">
                <polyline points="22 12 18 12 15 21 9 3 6 12 2 12"/>
              </svg>
            </div>
            <div className="min-w-0">
              <h1 className="text-base sm:text-2xl font-extrabold tracking-tight leading-tight truncate"
                style={{ fontFamily: "'Space Grotesk', sans-serif", background: "linear-gradient(90deg,#fff 0%,#bfdbfe 100%)", WebkitBackgroundClip: "text", WebkitTextFillColor: "transparent" }}>
                Sales vs. Target
              </h1>
              <div className="hidden sm:flex items-center gap-2 mt-0.5">
                <span className="text-[10px] font-semibold uppercase tracking-widest text-indigo-300 bg-white/10 px-2 py-0.5 rounded-full">Retail Performance</span>
                <span className="text-xs text-blue-300">{reportDate}</span>
              </div>
              <span className="sm:hidden text-[10px] text-blue-300 leading-none">{reportDate}</span>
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
              <p className="text-[9px] text-blue-300 leading-none">gone</p>
            </div>
            <div className="hidden sm:flex items-center gap-3 bg-white/10 border border-white/25 rounded-2xl px-4 py-2.5"
              style={{ boxShadow: "0 0 18px 2px rgba(99,130,255,0.25), inset 0 1px 0 rgba(255,255,255,0.12)" }}>
              <div className="text-right">
                <p className="text-[10px] font-semibold uppercase tracking-widest text-blue-300">Time Gone</p>
                <p className="text-xl font-extrabold text-white leading-tight">{timeGonePct}%</p>
                <p className="text-[10px] text-blue-200 leading-tight">{daysGone} of {daysTotal} days</p>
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
                      <stop offset="0%" stopColor="#60a5fa" />
                      <stop offset="100%" stopColor="#a78bfa" />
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
        // Compare calendar days only (strip time)
        const todayDay  = new Date(today.getFullYear(), today.getMonth(), today.getDate());
        const dataDay   = new Date(dataDate.getFullYear(), dataDate.getMonth(), dataDate.getDate());
        const daysOld   = Math.floor((todayDay.getTime() - dataDay.getTime()) / 86_400_000);
        if (daysOld <= 1) return null; // same day or 1 day behind — no alert
        const dateLabel = dataDate.toLocaleString("en-US", { day: "numeric", month: "long", year: "numeric" });
        const ageLabel  = daysOld === 1 ? "1 day" : daysOld < 30 ? `${daysOld} days`
          : daysOld < 60 ? "1 month" : `${Math.floor(daysOld / 30)} months`;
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
              <button
                onClick={() => setStaleAlertDismissed(true)}
                className="flex-shrink-0 text-amber-500 hover:text-amber-700 transition-colors mt-0.5"
                aria-label="Dismiss"
              >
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
            { id: "overview"    as Tab, label: "Overview",       short: "Overview" },
            { id: "managerkpi"  as Tab, label: "Managers KPI",   short: "Managers KPI" },
            { id: "supervisors" as Tab, label: "Supervisors",    short: "Supervisors" },
            { id: "accounts"    as Tab, label: "KA Managers",    short: "KA Managers" },
            { id: "aeperf"      as Tab, label: "AEs Perf",       short: "AEs Perf" },
            { id: "executives"  as Tab, label: "Executives",     short: "Executives" },
            { id: "brands"      as Tab, label: "Brands",         short: "Brands" },
          ].map(t => (
            <button
              key={t.id}
              onClick={() => setActiveTab(t.id)}
              className={`flex items-center gap-2 px-3 py-2.5 rounded-xl text-xs font-semibold transition-all ${
                activeTab === t.id
                  ? "bg-primary text-primary-foreground shadow-sm"
                  : "bg-muted text-muted-foreground hover:text-foreground"
              }`}
            >
              <span className="flex-shrink-0">{tabIcons[t.id]}</span>
              <span className="truncate">{t.short}</span>
            </button>
          ))}
        </div>
      </div>

      {/* ─── DESKTOP TAB STRIP (sm+) ─── */}
      <div className="hidden sm:block border-b border-border bg-white shadow-sm">
        <div className="max-w-[1400px] mx-auto px-6 flex">
          {tabs.map(t => (
            <button
              key={t.id}
              onClick={() => setActiveTab(t.id)}
              className={`px-4 py-3 text-sm font-medium border-b-2 transition-colors flex items-center gap-1.5 whitespace-nowrap ${
                activeTab === t.id
                  ? "border-primary text-primary"
                  : "border-transparent text-muted-foreground hover:text-foreground"
              }`}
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
              <div className="bg-card border border-border rounded-xl p-3 sm:p-5 flex flex-col gap-1.5 sm:gap-2 border-l-4 border-l-indigo-500 relative overflow-hidden">
                <div className="absolute top-2 right-2 sm:top-3 sm:right-3 h-7 w-7 sm:h-8 sm:w-8 rounded-lg bg-indigo-50 flex items-center justify-center">
                  <svg xmlns="http://www.w3.org/2000/svg" className="h-3.5 w-3.5 sm:h-4 sm:w-4 text-indigo-500" viewBox="0 0 24 24" fill="none" stroke="currentColor" strokeWidth="2" strokeLinecap="round" strokeLinejoin="round"><line x1="18" y1="20" x2="18" y2="10"/><line x1="12" y1="20" x2="12" y2="4"/><line x1="6" y1="20" x2="6" y2="14"/></svg>
                </div>
                <span className="text-[10px] font-semibold uppercase tracking-widest text-muted-foreground">% Achieved</span>
                <span className={`text-lg sm:text-2xl font-bold leading-tight ${pctColor(overallKPIs.achievementPct)}`}>{overallKPIs.achievementPct.toFixed(1)}%</span>
                <span className="text-xs text-muted-foreground">vs. {timeGonePct}% time gone</span>
                <div className="h-1 rounded-full bg-muted overflow-hidden mt-1">
                  <div className="h-full rounded-full bg-indigo-500" style={{ width: `${Math.min(overallKPIs.achievementPct, 100)}%` }} />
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
                style={{ background: "linear-gradient(90deg, #f8faff 0%, #eef2ff 100%)" }}>
                <div className="flex items-center gap-2">
                  <div className="h-6 w-6 rounded-md bg-gradient-to-br from-indigo-500 to-indigo-700 shadow-sm flex items-center justify-center">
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
                  <div className="h-7 w-7 rounded-lg bg-gradient-to-br from-cyan-400 to-indigo-600 shadow-md flex items-center justify-center flex-shrink-0">
                    <svg xmlns="http://www.w3.org/2000/svg" className="h-3.5 w-3.5 text-white" viewBox="0 0 24 24" fill="none" stroke="currentColor" strokeWidth="2" strokeLinecap="round" strokeLinejoin="round"><path d="M12 2l3.09 6.26L22 9.27l-5 4.87 1.18 6.88L12 17.77l-6.18 3.25L7 14.14 2 9.27l6.91-1.01L12 2z"/></svg>
                  </div>
                  <h2 className="text-sm font-semibold text-muted-foreground">Overall Achievement</h2>
                </div>
                <div className="relative flex items-center justify-center z-10" style={{ height: 190, width: "100%" }}>
                  <svg width="190" height="190" viewBox="0 0 190 190" className="absolute">
                    <defs>
                      <linearGradient id="arcGrad" x1="0%" y1="0%" x2="100%" y2="100%">
                        <stop offset="0%"   stopColor="#22d3ee" />
                        <stop offset="50%"  stopColor="#6366f1" />
                        <stop offset="100%" stopColor="#a855f7" />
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
                <div className="px-4 py-3.5 border-b border-border bg-gradient-to-r from-indigo-50 to-blue-50/40 flex items-center gap-2.5">
                  <div className="h-7 w-7 rounded-lg bg-gradient-to-br from-indigo-500 to-indigo-700 shadow-sm flex items-center justify-center flex-shrink-0">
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
              <div className="px-5 py-3.5 border-b border-border bg-gradient-to-r from-violet-50 to-purple-50/40 flex items-center gap-2.5">
                <div className="h-7 w-7 rounded-lg bg-gradient-to-br from-violet-500 to-violet-700 shadow-sm flex items-center justify-center flex-shrink-0">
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
                      <span className={`text-sm font-bold ${pctColor(sv.pct)}`}>{sv.pct.toFixed(1)}%</span>
                    </div>
                    <div className="h-2 bg-muted rounded-full overflow-hidden">
                      <div
                        className={`h-full rounded-full transition-all ${pctBg(sv.pct)}`}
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
                    const avatarGrads = ["from-violet-500 to-purple-700", "from-rose-500 to-pink-700"];
                    const accentGrad = isOnPace
                      ? "from-emerald-400 to-teal-500"
                      : kam.pct >= 40 ? "from-amber-400 to-orange-500" : "from-red-400 to-red-600";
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
                              <p className={`text-2xl font-extrabold tabular-nums leading-none ${pctColor(kam.pct)}`}>{kam.pct.toFixed(1)}%</p>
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
            <div className="bg-card border border-border rounded-xl overflow-hidden">
              <div className="px-5 py-3.5 border-b border-border bg-gradient-to-r from-amber-50 to-yellow-50/40 flex items-center justify-between">
                <div className="flex items-center gap-2.5">
                  <div className="h-7 w-7 rounded-lg bg-gradient-to-br from-amber-400 to-amber-600 shadow-sm flex items-center justify-center flex-shrink-0">
                    <svg xmlns="http://www.w3.org/2000/svg" className="h-3.5 w-3.5 text-white" viewBox="0 0 24 24" fill="none" stroke="currentColor" strokeWidth="2" strokeLinecap="round" strokeLinejoin="round"><circle cx="12" cy="12" r="10"/><polyline points="12 6 12 12 16 14"/></svg>
                  </div>
                  <h2 className="text-sm font-semibold text-foreground tracking-tight">Achievement % vs Time Gone ({timeGonePct}%)</h2>
                </div>
                <span className="text-xs text-muted-foreground">Striped = Projected EOM at current pace</span>
              </div>
              <div className="p-5">
              <ResponsiveContainer width="100%" height={300}>
                <BarChart
                  data={[...supervisorWithProj].sort((a, b) => b.pct - a.pct)}
                  barSize={18}
                  barGap={2}
                  margin={{ top: 16, right: 16, left: 8, bottom: 8 }}
                >
                  <CartesianGrid strokeDasharray="3 3" stroke="hsl(214 32% 88%)" vertical={false} />
                  <XAxis dataKey="name" tick={{ fontSize: 11 }} tickLine={false} axisLine={false} />
                  <YAxis domain={[0, (dataMax: number) => Math.ceil(Math.max(dataMax, 100) / 10) * 10]} unit="%" tick={{ fontSize: 11 }} tickLine={false} axisLine={false} width={52} />
                  <Tooltip
                    formatter={(v: number, name: string) => [`${v.toFixed(1)}%`, name]}
                    cursor={{ fill: "hsl(214 32% 94%)" }}
                  />
                  <Legend
                    payload={[
                      { value: "MTD %", type: "square", color: COLORS.blue },
                      { value: "Projected EOM %", type: "square", color: COLORS.slate },
                      { value: "Time Gone %", type: "line", color: COLORS.red },
                    ]}
                    wrapperStyle={{ fontSize: 12 }}
                  />
                  <ReferenceLine
                    y={timeGonePct}
                    stroke={COLORS.red}
                    strokeDasharray="6 3"
                    strokeWidth={2}
                    label={{ value: `${timeGonePct}%`, position: "insideTopRight", fontSize: 10, fill: COLORS.red }}
                  />
                  <Bar dataKey="pct" name="MTD %" shape={<GlassBar />}>
                    {[...supervisorWithProj].sort((a, b) => b.pct - a.pct).map(entry => (
                      <Cell
                        key={entry.name}
                        fill={entry.pct >= timeGonePct ? COLORS.green : entry.pct >= 35 ? COLORS.amber : COLORS.red}
                      />
                    ))}
                  </Bar>
                  <Bar dataKey="proj" name="Projected EOM %" opacity={0.55} shape={<GlassBar />}>
                    {[...supervisorWithProj].sort((a, b) => b.pct - a.pct).map(entry => (
                      <Cell
                        key={entry.name}
                        fill={entry.proj >= 100 ? COLORS.green : entry.proj >= 80 ? COLORS.amber : COLORS.red}
                      />
                    ))}
                  </Bar>
                </BarChart>
              </ResponsiveContainer>
              <p className="text-xs text-muted-foreground mt-1">
                Color = MTD pace · Faded bar = Projected EOM · Green ≥ 100% · Amber ≥ 80% · Red &lt; 80%
              </p>
              </div>
            </div>

            {/* Supervisor table */}
            <div className="bg-card border border-border rounded-xl overflow-hidden">
              <div className="px-5 py-4 border-b border-border">
                <div className="flex items-center gap-2">
                  <div className="h-7 w-7 rounded-lg bg-gradient-to-br from-blue-500 to-blue-700 shadow-sm flex items-center justify-center flex-shrink-0">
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
                      <th className="text-right px-5 py-2.5 text-[11px] font-bold uppercase tracking-[0.07em] text-slate-200">% Achieved</th>
                      <th className="text-right px-5 py-2.5 text-[11px] font-bold uppercase tracking-[0.07em] text-slate-200">Projected EOM</th>
                      <th className="px-5 py-2.5 text-[11px] font-bold uppercase tracking-[0.07em] text-slate-200">Progress</th>
                    </tr>
                  </thead>
                  <tbody className="divide-y divide-border/40">
                    {[...supervisorWithProj].sort((a, b) => b.pct - a.pct).map((sv, i) => (
                      <tr key={sv.name} className={i % 2 === 0 ? "bg-card hover:bg-blue-50/40 transition-colors" : "bg-muted/40 hover:bg-blue-50/60 transition-colors"}>
                        <td className="px-5 py-3 font-medium text-foreground">{sv.name}</td>
                        <td className="px-5 py-3 text-right text-foreground">{fmtFull(sv.target)}</td>
                        <td className="px-5 py-3 text-right text-foreground">{fmtFull(sv.mtd)}</td>
                        <td className="px-5 py-3 text-right text-amber-600">{fmtFull(bal(sv.target, sv.mtd))}</td>
                        <td className={`px-5 py-3 text-right font-bold ${pctColor(sv.pct)}`}>{sv.pct.toFixed(1)}%</td>
                        <td className={`px-5 py-3 text-right font-semibold ${sv.proj >= 100 ? "text-emerald-600" : sv.proj >= 80 ? "text-amber-600" : "text-red-600"}`}>
                          {sv.proj.toFixed(1)}%
                        </td>
                        <td className="px-5 py-3">
                          <div className="h-2 bg-muted rounded-full overflow-hidden w-24">
                            <div className={`h-full rounded-full ${pctBg(sv.pct)}`} style={{ width: `${Math.min(sv.pct, 100)}%` }} />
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
                      <td className={`px-5 py-3 text-right font-bold ${pctColor(overallKPIs.achievementPct)}`}>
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
                  <div className="h-7 w-7 rounded-lg bg-gradient-to-br from-indigo-500 to-indigo-700 shadow-sm flex items-center justify-center flex-shrink-0">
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
                            ? "bg-primary text-primary-foreground border-primary shadow-sm"
                            : "bg-muted/60 text-muted-foreground border-transparent hover:border-border hover:text-foreground"
                        }`}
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
                              ? "bg-indigo-600 text-white border-indigo-600 shadow-sm"
                              : "bg-muted/60 text-muted-foreground border-transparent hover:border-border hover:text-foreground"
                          }`}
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
                    <BarChart
                      data={[...groupExecs].sort((a, b) => b.mtd - a.mtd)}
                      layout="vertical"
                      margin={{ left: 20, right: 30 }}
                    >
                      <CartesianGrid strokeDasharray="3 3" stroke="hsl(214 32% 88%)" horizontal={false} />
                      <XAxis type="number" tick={{ fontSize: 11 }} tickLine={false} axisLine={false} tickFormatter={(v) => fmt(v)} />
                      <YAxis type="category" dataKey="name" width={140} tick={{ fontSize: 11 }} tickLine={false} axisLine={false} />
                      <Tooltip content={<CustomTooltip />} />
                      <Legend wrapperStyle={{ fontSize: 12 }} />
                      <Bar dataKey="target" name="Target" fill={COLORS.slate} barSize={11} shape={<GlassBar />} />
                      <Bar dataKey="mtd" name="MTD Sales" fill={COLORS.blue} barSize={11} shape={<GlassBar />} />
                    </BarChart>
                  </ResponsiveContainer>
                </div>
              )}

              <div className="table-scroll-wrap">
                <table className="w-full text-sm">
                  <thead>
                    <tr className="bg-gradient-to-r from-slate-800 to-slate-700">
                      <th className="text-left px-5 py-2.5 text-[11px] font-bold uppercase tracking-[0.07em] text-slate-200 whitespace-nowrap">Account Executive</th>
                      <th className="text-left px-5 py-2.5 text-[11px] font-bold uppercase tracking-[0.07em] text-slate-200 whitespace-nowrap">Supervisor</th>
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
                        : b.mtd - a.mtd
                    ).map((ex, i) => (
                      <tr key={i} className={i % 2 === 0 ? "bg-card hover:bg-blue-50/40 transition-colors" : "bg-muted/40 hover:bg-blue-50/60 transition-colors"}>
                        <td className="px-5 py-3 font-medium text-foreground">{ex.name}</td>
                        <td className="px-5 py-3 text-muted-foreground">{ex.supervisor}</td>
                        <td className="px-5 py-3 text-muted-foreground">{ex.zone}</td>
                        <td className="px-5 py-3 text-right text-foreground">{ex.target > 0 ? fmtFull(ex.target) : "—"}</td>
                        <td className={`px-5 py-3 text-right font-medium ${ex.mtd < 0 ? "text-red-600" : "text-foreground"}`}>
                          {fmtFull(ex.mtd)}
                        </td>
                        <td className={`px-5 py-3 text-right font-bold ${ex.target === 0 ? "text-muted-foreground" : pctColor(ex.pct)}`}>
                          {ex.target === 0 ? "—" : `${ex.pct.toFixed(1)}%`}
                        </td>
                      </tr>
                    ))}
                  </tbody>
                  <tfoot className="border-t border-border">
                    <tr className="bg-muted/50 font-semibold">
                      <td className="px-5 py-3 text-foreground" colSpan={3}>Total</td>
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
                  <div className={`h-1 ${pctBg(mg.pct)}`} />
                  <div className="p-4 flex flex-col gap-3 flex-1">
                    <div className="flex items-start justify-between gap-2">
                      <div className="min-w-0">
                        <span className="text-[10px] font-semibold uppercase tracking-widest text-muted-foreground">Manager</span>
                        <p className="text-[17px] font-bold text-foreground mt-0.5 leading-tight truncate">{mg.name}</p>
                      </div>
                      <span className={`shrink-0 mt-0.5 text-sm font-bold tabular-nums px-2.5 py-1 rounded-lg ${
                        mg.pct >= 70 ? "bg-emerald-100 text-emerald-700" :
                        mg.pct >= 50 ? "bg-blue-100 text-blue-700" :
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
                      <div className={`h-full rounded-full transition-all ${pctBg(mg.pct)}`} style={{ width: `${Math.min(mg.pct, 100)}%` }} />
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
                    <XAxis type="number" domain={[0, 100]} unit="%" tick={{ fontSize: 10 }} tickLine={false} axisLine={false} />
                    <YAxis type="category" dataKey="name" tick={{ fontSize: 11 }} tickLine={false} axisLine={false} width={90} />
                    <Tooltip formatter={(v: number, _: string, p) => {
                      const d = p.payload as typeof brandPerfData[0];
                      return [`${v.toFixed(1)}% (AED ${fmtFull(d.indomie_mtd)} / ${fmtFull(d.indomie_target)})`, "Indomie"];
                    }} />
                    <ReferenceLine x={timeGonePct} stroke={COLORS.amber} strokeDasharray="5 3" strokeWidth={2}
                      label={{ value: `${timeGonePct}%`, position: "insideTopRight", fontSize: 9, fill: COLORS.amber }} />
                    <Bar dataKey="indomie_pct" name="Indomie %" shape={<GlassBar />}>
                      {brandPerfData.map(entry => (
                        <Cell key={entry.name}
                          fill={entry.indomie_pct >= timeGonePct ? COLORS.green : entry.indomie_pct >= 40 ? COLORS.amber : COLORS.red} />
                      ))}
                    </Bar>
                  </BarChart>
                </ResponsiveContainer>
                </div>
              </div>

              {/* Other Brands Achievement % */}
              <div className="bg-card border border-border rounded-xl overflow-hidden">
                <div className="px-5 py-3.5 border-b border-border bg-gradient-to-r from-purple-50 to-violet-50/40 flex items-center gap-2.5">
                  <div className="h-7 w-7 rounded-lg bg-gradient-to-br from-purple-500 to-purple-700 shadow-sm flex items-center justify-center flex-shrink-0">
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
                    <XAxis type="number" domain={[0, 100]} unit="%" tick={{ fontSize: 10 }} tickLine={false} axisLine={false} />
                    <YAxis type="category" dataKey="name" tick={{ fontSize: 11 }} tickLine={false} axisLine={false} width={90} />
                    <Tooltip formatter={(v: number, _: string, p) => {
                      const d = p.payload as typeof brandPerfData[0];
                      return [`${v.toFixed(1)}% (AED ${fmtFull(d.other_mtd)} / ${fmtFull(d.other_target)})`, "Other Brands"];
                    }} />
                    <ReferenceLine x={timeGonePct} stroke={COLORS.amber} strokeDasharray="5 3" strokeWidth={2}
                      label={{ value: `${timeGonePct}%`, position: "insideTopRight", fontSize: 9, fill: COLORS.amber }} />
                    <Bar dataKey="other_pct" name="Other Brands %" shape={<GlassBar />}>
                      {brandPerfData.map(entry => (
                        <Cell key={entry.name}
                          fill={entry.other_pct >= timeGonePct ? COLORS.green : entry.other_pct >= 40 ? COLORS.amber : COLORS.red} />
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
                      <th className="text-right px-4 py-2.5 text-[11px] font-bold uppercase tracking-[0.07em] text-slate-200 whitespace-nowrap">Indomie %</th>
                    </tr>
                  </thead>
                  <tbody className="divide-y divide-border/40">
                    {supervisorBrandTargetSplit.map((sv, i) => (
                      <tr key={sv.name} className={i % 2 === 0 ? "bg-card hover:bg-blue-50/40 transition-colors" : "bg-muted/40 hover:bg-blue-50/60 transition-colors"}>
                        <td className="px-4 py-3 text-xs font-medium text-muted-foreground whitespace-nowrap">{sv.manager}</td>
                        <td className="px-4 py-3 font-medium text-foreground whitespace-nowrap">{sv.name}</td>
                        <td className="px-4 py-3 text-right text-blue-600 whitespace-nowrap">{fmtFull(sv.indomie)}</td>
                        <td className="px-4 py-3 text-right text-purple-600 whitespace-nowrap">{fmtFull(sv.other)}</td>
                        <td className="px-4 py-3 text-right font-medium text-foreground whitespace-nowrap">{fmtFull(sv.total)}</td>
                        <td className="px-4 py-3 text-right text-muted-foreground whitespace-nowrap">
                          {sv.total > 0 ? `${((sv.indomie / sv.total) * 100).toFixed(0)}%` : "—"}
                        </td>
                      </tr>
                    ))}
                  </tbody>
                  <tfoot className="border-t border-border">
                    <tr className="bg-muted/50 font-semibold">
                      <td className="px-4 py-3 text-foreground whitespace-nowrap" colSpan={2}>Total</td>
                      <td className="px-4 py-3 text-right text-blue-600 whitespace-nowrap">
                        {fmtFull(supervisorBrandTargetSplit.reduce((s, d) => s + d.indomie, 0))}
                      </td>
                      <td className="px-4 py-3 text-right text-purple-600 whitespace-nowrap">
                        {fmtFull(supervisorBrandTargetSplit.reduce((s, d) => s + d.other, 0))}
                      </td>
                      <td className="px-4 py-3 text-right text-foreground whitespace-nowrap">
                        {fmtFull(supervisorBrandTargetSplit.reduce((s, d) => s + d.total, 0))}
                      </td>
                      <td className="px-4 py-3 text-right text-muted-foreground whitespace-nowrap">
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

        {/* ─── AEs PERFORMANCE TAB ─── */}
        {activeTab === "aeperf" && (() => {
          // Build KAE → supervisor/zone lookup from salesExecData
          const kaeMap = new Map<string, { supervisor: string; zone: string }>();
          for (const ae of salesExecData) {
            kaeMap.set(ae.name.trim().toLowerCase(), { supervisor: ae.supervisor, zone: ae.zone ?? "" });
          }
          const enrich = (ka: typeof keyAccountsData[0]) => {
            const key = ka.manager.trim().toLowerCase();
            return kaeMap.get(key) ?? { supervisor: "Unknown", zone: "" };
          };

          // Derive all available filter options
          const allSupervisors = ["All", ...Array.from(new Set(
            keyAccountsData.map(ka => enrich(ka).supervisor).filter(Boolean)
          )).sort()];
          const allZones = ["All", ...Array.from(new Set(
            keyAccountsData.map(ka => enrich(ka).zone).filter(Boolean)
          )).sort()];
          const allKams = ["All", ...Array.from(new Set(keyAccountsData.map(d => d.kam))).sort()];

          // Apply filters
          const filtered = keyAccountsData.filter(ka => {
            const { supervisor, zone } = enrich(ka);
            if (cpSupervisor !== "All" && supervisor !== cpSupervisor) return false;
            if (cpZone !== "All" && zone !== cpZone) return false;
            if (cpKam !== "All" && ka.kam !== cpKam) return false;
            return true;
          });

          // Brand-adjusted target/mtd
          const getBrandVals = (ka: typeof keyAccountsData[0]) => {
            if (cpBrand === "Indomie") return { target: ka.indomie_target, mtd: ka.indomie_mtd };
            if (cpBrand === "Other")   return { target: ka.other_target,   mtd: ka.other_mtd };
            return { target: ka.target, mtd: ka.mtd };
          };

          const enrichedRows = filtered.map(ka => {
            const { supervisor, zone } = enrich(ka);
            const { target, mtd } = getBrandVals(ka);
            const pctVal = target > 0 ? +(mtd / target * 100).toFixed(1) : 0;
            const balance = Math.max(0, target - mtd);
            return { ...ka, supervisor, zone, target, mtd, pctVal, balance };
          });

          type CpCol = typeof cpSortCol;
          const sorted = [...enrichedRows].sort((a, b) => {
            const va = cpSortCol === "pct" ? a.pctVal : cpSortCol === "mtd" ? a.mtd : cpSortCol === "target" ? a.target : a.balance;
            const vb = cpSortCol === "pct" ? b.pctVal : cpSortCol === "mtd" ? b.mtd : cpSortCol === "target" ? b.target : b.balance;
            return cpSortDir === "desc" ? vb - va : va - vb;
          });

          // Chart data — rank by % achievement for the achievement chart
          const chartPct = [...enrichedRows]
            .filter(r => r.target > 0)
            .sort((a, b) => b.pctVal - a.pctVal)
            .map(r => ({ name: r.group || r.manager, pct: r.pctVal, kam: r.kam, manager: r.manager }));

          // Target vs MTD chart — sort by target desc
          const chartMtd = [...enrichedRows]
            .sort((a, b) => b.target - a.target)
            .map(r => ({ name: r.group || r.manager, target: r.target, mtd: r.mtd, kam: r.kam }));

          const barH = 24;
          const chartPctH = Math.max(320, chartPct.length * barH + 60);
          const chartMtdH = Math.max(320, chartMtd.length * barH + 60);

          const labelW = Math.min(
            160,
            Math.max(80, ...enrichedRows.map(r => (r.group || r.manager).length * 6.5))
          );

          function CpSortTh({ col, label, align = "right" }: { col: CpCol; label: string; align?: "left" | "right" }) {
            const active = cpSortCol === col;
            return (
              <th
                className={`px-3 py-2.5 text-[11px] font-bold uppercase tracking-[0.07em] text-slate-200 whitespace-nowrap cursor-pointer select-none hover:text-white ${align === "right" ? "text-right" : "text-left"}`}
                onClick={() => { if (active) setCpSortDir(d => d === "desc" ? "asc" : "desc"); else { setCpSortCol(col); setCpSortDir("desc"); } }}
              >
                {label}{active ? (cpSortDir === "desc" ? " ↓" : " ↑") : ""}
              </th>
            );
          }

          return (
            <>
              {/* ── Filter row ── */}
              <div className="bg-card border border-border rounded-xl p-4">
                <div className="flex flex-wrap gap-3 items-end">
                  {/* Supervisor */}
                  <div className="flex flex-col gap-1 min-w-[140px]">
                    <label className="text-[10px] font-semibold uppercase tracking-widest text-muted-foreground">Supervisor</label>
                    <select value={cpSupervisor} onChange={e => { setCpSupervisor(e.target.value); setCpKam("All"); }}
                      className="h-8 rounded-lg border border-border bg-background text-sm px-2 text-foreground focus:outline-none focus:ring-1 focus:ring-primary">
                      {allSupervisors.map(s => <option key={s} value={s}>{s}</option>)}
                    </select>
                  </div>
                  {/* Zone */}
                  <div className="flex flex-col gap-1 min-w-[120px]">
                    <label className="text-[10px] font-semibold uppercase tracking-widest text-muted-foreground">Zone</label>
                    <select value={cpZone} onChange={e => setCpZone(e.target.value)}
                      className="h-8 rounded-lg border border-border bg-background text-sm px-2 text-foreground focus:outline-none focus:ring-1 focus:ring-primary">
                      {allZones.map(z => <option key={z} value={z}>{z || "—"}</option>)}
                    </select>
                  </div>
                  {/* KA Manager */}
                  <div className="flex flex-col gap-1 min-w-[140px]">
                    <label className="text-[10px] font-semibold uppercase tracking-widest text-muted-foreground">KA Manager</label>
                    <select value={cpKam} onChange={e => setCpKam(e.target.value)}
                      className="h-8 rounded-lg border border-border bg-background text-sm px-2 text-foreground focus:outline-none focus:ring-1 focus:ring-primary">
                      {allKams.map(k => <option key={k} value={k}>{k}</option>)}
                    </select>
                  </div>
                  {/* Brand */}
                  <div className="flex flex-col gap-1 min-w-[120px]">
                    <label className="text-[10px] font-semibold uppercase tracking-widest text-muted-foreground">Brand</label>
                    <div className="flex gap-1.5">
                      {["All", "Indomie", "Other"].map(b => (
                        <button key={b} onClick={() => setCpBrand(b)}
                          className={`h-8 px-3 rounded-lg text-xs font-semibold transition-colors ${cpBrand === b ? "bg-primary text-primary-foreground" : "bg-muted text-muted-foreground hover:text-foreground border border-border"}`}>
                          {b}
                        </button>
                      ))}
                    </div>
                  </div>
                  {/* Result count */}
                  <div className="ml-auto flex items-end">
                    <span className="text-xs text-muted-foreground">{filtered.length} customer groups</span>
                  </div>
                </div>
              </div>

              {/* ── Achievement % chart ── */}
              {chartPct.length > 0 && (
                <div className="bg-card border border-border rounded-xl overflow-hidden">
                  <div className="px-5 py-3.5 border-b border-border bg-gradient-to-r from-blue-50 to-indigo-50/40 flex items-center gap-2.5">
                    <div className="h-7 w-7 rounded-lg bg-gradient-to-br from-blue-500 to-indigo-600 shadow-sm flex items-center justify-center flex-shrink-0">
                      <svg xmlns="http://www.w3.org/2000/svg" className="h-3.5 w-3.5 text-white" viewBox="0 0 24 24" fill="none" stroke="currentColor" strokeWidth="2" strokeLinecap="round" strokeLinejoin="round"><path d="M3 3v18h18"/><path d="M7 16l4-4 4 4 4-8"/></svg>
                    </div>
                    <h2 className="text-sm font-semibold text-foreground tracking-tight">
                      Achievement % by Customer Group
                      {cpBrand !== "All" && <span className="ml-2 text-xs text-muted-foreground">({cpBrand} only)</span>}
                    </h2>
                    <span className="ml-auto text-xs text-muted-foreground hidden sm:block">Best → Worst · Line = {timeGonePct}% pace</span>
                  </div>
                  <div className="p-4 overflow-x-auto">
                    <div style={{ minWidth: 400 }}>
                      <ResponsiveContainer width="100%" height={chartPctH}>
                        <BarChart layout="vertical" data={chartPct} margin={{ top: 4, right: 64, left: 4, bottom: 4 }} barSize={16}>
                          <CartesianGrid strokeDasharray="3 3" stroke="hsl(214 32% 88%)" horizontal={false} />
                          <XAxis type="number" domain={[0, (dm: number) => Math.ceil(Math.max(dm, 100) / 10) * 10]} unit="%" tick={{ fontSize: 11 }} tickLine={false} axisLine={false} />
                          <YAxis type="category" dataKey="name" width={labelW} tick={{ fontSize: 11 }} tickLine={false} axisLine={false} />
                          <Tooltip
                            formatter={(v: number, _: string, p) => [
                              `${v.toFixed(1)}% — ${(p.payload as typeof chartPct[0]).kam} / ${(p.payload as typeof chartPct[0]).manager}`,
                              "% Achieved",
                            ]}
                            cursor={{ fill: "hsl(214 32% 94%)" }}
                          />
                          <ReferenceLine x={timeGonePct} stroke={COLORS.red} strokeDasharray="6 3" strokeWidth={2}
                            label={{ value: `${timeGonePct}%`, position: "insideTopRight", fontSize: 10, fill: COLORS.red }} />
                          <Bar dataKey="pct" name="% Achieved" shape={<GlassBar />}>
                            {chartPct.map(r => (
                              <Cell key={r.name} fill={r.pct >= timeGonePct ? COLORS.green : r.pct >= 50 ? COLORS.amber : COLORS.red} />
                            ))}
                          </Bar>
                        </BarChart>
                      </ResponsiveContainer>
                    </div>
                    <p className="text-xs text-muted-foreground mt-1">Green ≥ {timeGonePct}% (on pace) · Amber ≥ 50% · Red &lt; 50%</p>
                  </div>
                </div>
              )}

              {/* ── Target vs MTD chart ── */}
              {chartMtd.length > 0 && (
                <div className="bg-card border border-border rounded-xl overflow-hidden">
                  <div className="px-5 py-3.5 border-b border-border bg-gradient-to-r from-emerald-50 to-teal-50/40 flex items-center gap-2.5">
                    <div className="h-7 w-7 rounded-lg bg-gradient-to-br from-emerald-500 to-teal-600 shadow-sm flex items-center justify-center flex-shrink-0">
                      <svg xmlns="http://www.w3.org/2000/svg" className="h-3.5 w-3.5 text-white" viewBox="0 0 24 24" fill="none" stroke="currentColor" strokeWidth="2" strokeLinecap="round" strokeLinejoin="round"><line x1="18" y1="20" x2="18" y2="10"/><line x1="12" y1="20" x2="12" y2="4"/><line x1="6" y1="20" x2="6" y2="14"/></svg>
                    </div>
                    <h2 className="text-sm font-semibold text-foreground tracking-tight">
                      Target vs MTD Sales — Customer Groups
                      {cpBrand !== "All" && <span className="ml-2 text-xs text-muted-foreground">({cpBrand} only)</span>}
                    </h2>
                    <span className="ml-auto text-xs text-muted-foreground hidden sm:block">Sorted by target size</span>
                  </div>
                  <div className="p-4 overflow-x-auto">
                    <div style={{ minWidth: 400 }}>
                      <ResponsiveContainer width="100%" height={chartMtdH}>
                        <BarChart layout="vertical" data={chartMtd} margin={{ top: 4, right: 64, left: 4, bottom: 4 }} barSize={10} barGap={2} barCategoryGap="28%">
                          <CartesianGrid strokeDasharray="3 3" stroke="hsl(214 32% 88%)" horizontal={false} />
                          <XAxis type="number" tickFormatter={(v: number) => fmt(v)} tick={{ fontSize: 11 }} tickLine={false} axisLine={false} />
                          <YAxis type="category" dataKey="name" width={labelW} tick={{ fontSize: 11 }} tickLine={false} axisLine={false} />
                          <Tooltip
                            formatter={(v: number, name: string, p) => [
                              `AED ${fmtFull(v)} — ${(p.payload as typeof chartMtd[0]).kam}`,
                              name,
                            ]}
                            cursor={{ fill: "hsl(214 32% 94%)" }}
                          />
                          <Legend iconSize={10} wrapperStyle={{ fontSize: 11 }} />
                          <Bar dataKey="target" name="Target" fill={COLORS.slate} shape={<GlassBar />} />
                          <Bar dataKey="mtd"    name="MTD Sales" fill={COLORS.blue}  shape={<GlassBar />} />
                        </BarChart>
                      </ResponsiveContainer>
                    </div>
                  </div>
                </div>
              )}

              {/* ── Detail table ── */}
              <div className="bg-card border border-border rounded-xl overflow-hidden">
                <div className="px-5 py-3.5 border-b border-border bg-gradient-to-r from-slate-50 to-slate-100/40 flex items-center gap-2.5">
                  <div className="h-7 w-7 rounded-lg bg-gradient-to-br from-slate-600 to-slate-800 shadow-sm flex items-center justify-center flex-shrink-0">
                    <svg xmlns="http://www.w3.org/2000/svg" className="h-3.5 w-3.5 text-white" viewBox="0 0 24 24" fill="none" stroke="currentColor" strokeWidth="2" strokeLinecap="round" strokeLinejoin="round"><line x1="8" y1="6" x2="21" y2="6"/><line x1="8" y1="12" x2="21" y2="12"/><line x1="8" y1="18" x2="21" y2="18"/><line x1="3" y1="6" x2="3.01" y2="6"/><line x1="3" y1="12" x2="3.01" y2="12"/><line x1="3" y1="18" x2="3.01" y2="18"/></svg>
                  </div>
                  <h2 className="text-sm font-semibold text-foreground tracking-tight">Customer Detail — click column headers to sort</h2>
                  <span className="ml-auto text-xs text-muted-foreground">{sorted.length} rows</span>
                </div>
                <div className="table-scroll-wrap">
                  <table className="w-full text-sm min-w-[820px]">
                    <thead>
                      <tr className="bg-gradient-to-r from-slate-800 to-slate-700">
                        <th className="text-left px-3 py-2.5 text-[11px] font-bold uppercase tracking-[0.07em] text-slate-200 whitespace-nowrap">#</th>
                        <th className="text-left px-3 py-2.5 text-[11px] font-bold uppercase tracking-[0.07em] text-slate-200 whitespace-nowrap">Customer Group</th>
                        <th className="text-left px-3 py-2.5 text-[11px] font-bold uppercase tracking-[0.07em] text-slate-200 whitespace-nowrap">KA Manager</th>
                        <th className="text-left px-3 py-2.5 text-[11px] font-bold uppercase tracking-[0.07em] text-slate-200 whitespace-nowrap">KAE</th>
                        <th className="text-left px-3 py-2.5 text-[11px] font-bold uppercase tracking-[0.07em] text-slate-200 whitespace-nowrap">Supervisor</th>
                        <th className="text-left px-3 py-2.5 text-[11px] font-bold uppercase tracking-[0.07em] text-slate-200 whitespace-nowrap">Zone</th>
                        <CpSortTh col="target"  label="Target (AED)" />
                        <CpSortTh col="mtd"     label="MTD (AED)" />
                        <CpSortTh col="balance" label="Balance (AED)" />
                        <CpSortTh col="pct"     label="% Ach" />
                        <th className="text-center px-3 py-2.5 text-[11px] font-bold uppercase tracking-[0.07em] text-slate-200 whitespace-nowrap">Pace</th>
                      </tr>
                    </thead>
                    <tbody className="divide-y divide-border/40">
                      {sorted.length === 0 && (
                        <tr><td colSpan={11} className="px-4 py-8 text-center text-muted-foreground text-sm">No customer groups match these filters.</td></tr>
                      )}
                      {sorted.map((row, i) => {
                        const isOnPace = row.target > 0 && row.pctVal >= timeGonePct;
                        const pctCls   = row.target === 0 ? "text-muted-foreground"
                          : row.pctVal >= timeGonePct ? "text-emerald-600 font-bold"
                          : row.pctVal >= 50 ? "text-amber-600 font-bold"
                          : "text-red-600 font-bold";
                        return (
                          <tr key={`${row.manager}-${row.group}-${i}`} className={`hover:bg-muted/30 transition-colors ${i % 2 === 0 ? "" : "bg-muted/10"}`}>
                            <td className="px-3 py-2.5 text-muted-foreground text-xs">{i + 1}</td>
                            <td className="px-3 py-2.5 font-medium text-foreground whitespace-nowrap">{row.group || "—"}</td>
                            <td className="px-3 py-2.5 text-muted-foreground whitespace-nowrap">{row.kam}</td>
                            <td className="px-3 py-2.5 text-muted-foreground whitespace-nowrap">{row.manager}</td>
                            <td className="px-3 py-2.5 text-muted-foreground whitespace-nowrap">{row.supervisor}</td>
                            <td className="px-3 py-2.5 text-muted-foreground whitespace-nowrap">{row.zone || "—"}</td>
                            <td className="px-3 py-2.5 text-right text-foreground tabular-nums">{row.target > 0 ? fmtFull(row.target) : "—"}</td>
                            <td className="px-3 py-2.5 text-right text-blue-600 font-semibold tabular-nums">{fmtFull(row.mtd)}</td>
                            <td className="px-3 py-2.5 text-right text-amber-600 tabular-nums">{row.target > 0 ? fmtFull(row.balance) : "—"}</td>
                            <td className={`px-3 py-2.5 text-right tabular-nums ${pctCls}`}>{row.target > 0 ? `${row.pctVal.toFixed(1)}%` : "—"}</td>
                            <td className="px-3 py-2.5 text-center">
                              {row.target > 0 ? (
                                <span className={`inline-flex items-center gap-1 px-2 py-0.5 rounded-full text-[10px] font-semibold ${isOnPace ? "bg-emerald-100 text-emerald-700" : "bg-red-100 text-red-700"}`}>
                                  {isOnPace ? "✓ On Pace" : "↓ Behind"}
                                </span>
                              ) : <span className="text-muted-foreground text-xs">—</span>}
                            </td>
                          </tr>
                        );
                      })}
                    </tbody>
                  </table>
                </div>
              </div>
            </>
          );
        })()}

        {/* ─── EXECUTIVES KPI TAB ─── */}
        {activeTab === "executives" && (() => {
          const daysRem = daysTotal - daysGone;
          const withTarget = salesExecData.filter(d => d.target > 0);
          const noTarget   = salesExecData.filter(d => d.target === 0);
          const onPace     = withTarget.filter(d => d.pct >= timeGonePct);
          const behind     = withTarget.filter(d => d.pct < timeGonePct);

          const svNames = ["All", ...Array.from(new Set(salesExecData.map(d => d.supervisor))).sort()];

          const enriched = salesExecData
            .filter(d => aeSvFilter === "All" || d.supervisor === aeSvFilter)
            .map(d => {
              const balance  = Math.max(0, d.target - d.mtd);
              const daily    = daysGone > 0 ? d.mtd / daysGone : 0;
              const proj     = daily * daysTotal;
              const reqDay   = daysRem > 0 ? balance / daysRem : 0;
              return { ...d, balance, daily, proj, reqDay };
            });

          const sortedAEs = [...enriched].sort((a, b) => {
            const v = aeSortCol === "balance" ? [a.balance, b.balance]
                    : aeSortCol === "proj"    ? [a.proj, b.proj]
                    : aeSortCol === "reqDay"  ? [a.reqDay, b.reqDay]
                    : aeSortCol === "mtd"     ? [a.mtd, b.mtd]
                    : aeSortCol === "target"  ? [a.target, b.target]
                    :                          [a.pct, b.pct];
            return aeSortDir === "desc" ? v[1]! - v[0]! : v[0]! - v[1]!;
          });

          const svSummary = Array.from(new Set(salesExecData.map(d => d.supervisor))).map(sv => {
            const rows = salesExecData.filter(d => d.supervisor === sv && d.target > 0);
            const avgPct = rows.length > 0 ? rows.reduce((s, d) => s + d.pct, 0) / rows.length : 0;
            const totalMtd = rows.reduce((s, d) => s + d.mtd, 0);
            const totalTarget = rows.reduce((s, d) => s + d.target, 0);
            return { sv, avgPct: +avgPct.toFixed(1), totalMtd, totalTarget, count: rows.length };
          }).sort((a, b) => b.avgPct - a.avgPct);

          const zoneSummary = Array.from(new Set(salesExecData.map(d => d.zone).filter(Boolean))).map(z => {
            const rows = salesExecData.filter(d => d.zone === z && d.target > 0);
            const avgPct = rows.length > 0 ? rows.reduce((s, d) => s + d.pct, 0) / rows.length : 0;
            return { zone: z, avgPct: +avgPct.toFixed(1), count: rows.length };
          }).sort((a, b) => b.avgPct - a.avgPct);

          type AeSortCol = typeof aeSortCol;
          function SortTh({ col, label, align = "right" }: { col: AeSortCol; label: string; align?: "left" | "right" }) {
            const active = aeSortCol === col;
            return (
              <th
                className={`px-4 py-2.5 text-[11px] font-bold uppercase tracking-[0.07em] text-slate-200 whitespace-nowrap cursor-pointer select-none hover:text-white ${align === "right" ? "text-right" : "text-left"}`}
                onClick={() => { if (active) setAeSortDir(d => d === "desc" ? "asc" : "desc"); else { setAeSortCol(col); setAeSortDir("desc"); } }}
              >
                {label}{active ? (aeSortDir === "desc" ? " ↓" : " ↑") : ""}
              </th>
            );
          }

          return (
            <>
              {/* ── KPI Summary ── */}
              <div className="grid grid-cols-2 sm:grid-cols-4 gap-3">
                <KpiCard label="Total Executives" value={salesExecData.length.toString()} sub="Account Executives" color="indigo"
                  icon={<svg xmlns="http://www.w3.org/2000/svg" className="h-4 w-4 text-white" viewBox="0 0 24 24" fill="none" stroke="currentColor" strokeWidth="2" strokeLinecap="round" strokeLinejoin="round"><path d="M20 21v-2a4 4 0 0 0-4-4H8a4 4 0 0 0-4 4v2"/><circle cx="12" cy="7" r="4"/></svg>} />
                <KpiCard label="On Pace" value={onPace.length.toString()} sub={`≥ ${timeGonePct}% achieved`} color="emerald" accent="text-emerald-600"
                  icon={<svg xmlns="http://www.w3.org/2000/svg" className="h-4 w-4 text-white" viewBox="0 0 24 24" fill="none" stroke="currentColor" strokeWidth="2" strokeLinecap="round" strokeLinejoin="round"><polyline points="20 6 9 17 4 12"/></svg>} />
                <KpiCard label="Behind Pace" value={behind.length.toString()} sub={`< ${timeGonePct}% achieved`} color="rose" accent="text-rose-600"
                  icon={<svg xmlns="http://www.w3.org/2000/svg" className="h-4 w-4 text-white" viewBox="0 0 24 24" fill="none" stroke="currentColor" strokeWidth="2" strokeLinecap="round" strokeLinejoin="round"><line x1="18" y1="6" x2="6" y2="18"/><line x1="6" y1="6" x2="18" y2="18"/></svg>} />
                <KpiCard label="No Target" value={noTarget.length.toString()} sub="not yet assigned" color="slate"
                  icon={<svg xmlns="http://www.w3.org/2000/svg" className="h-4 w-4 text-white" viewBox="0 0 24 24" fill="none" stroke="currentColor" strokeWidth="2" strokeLinecap="round" strokeLinejoin="round"><circle cx="12" cy="12" r="10"/><line x1="4.93" y1="4.93" x2="19.07" y2="19.07"/></svg>} />
              </div>

              {/* ── Achievement % Ranking chart ── */}
              <div className="bg-card border border-border rounded-xl overflow-hidden">
                <div className="px-5 py-3.5 border-b border-border bg-gradient-to-r from-indigo-50 to-blue-50/40 flex items-center gap-2.5">
                  <div className="h-7 w-7 rounded-lg bg-gradient-to-br from-indigo-500 to-indigo-700 shadow-sm flex items-center justify-center flex-shrink-0">
                    <svg xmlns="http://www.w3.org/2000/svg" className="h-3.5 w-3.5 text-white" viewBox="0 0 24 24" fill="none" stroke="currentColor" strokeWidth="2" strokeLinecap="round" strokeLinejoin="round"><line x1="18" y1="20" x2="18" y2="10"/><line x1="12" y1="20" x2="12" y2="4"/><line x1="6" y1="20" x2="6" y2="14"/></svg>
                  </div>
                  <h2 className="text-sm font-semibold text-foreground tracking-tight">Achievement % Ranking — All Executives</h2>
                  <span className="ml-auto text-xs text-muted-foreground hidden sm:block">Sorted best → worst · Line = {timeGonePct}% pace</span>
                </div>
                <div className="p-4">
                  <ResponsiveContainer width="100%" height={Math.max(280, salesExecData.filter(d => d.target > 0).length * 22)}>
                    <BarChart
                      layout="vertical"
                      data={[...salesExecData.filter(d => d.target > 0)].sort((a, b) => b.pct - a.pct)}
                      margin={{ top: 4, right: 56, left: 4, bottom: 4 }}
                      barSize={14}
                    >
                      <CartesianGrid strokeDasharray="3 3" stroke="hsl(214 32% 88%)" horizontal={false} />
                      <XAxis type="number" domain={[0, (dm: number) => Math.ceil(Math.max(dm, 100) / 10) * 10]} unit="%" tick={{ fontSize: 11 }} tickLine={false} axisLine={false} />
                      <YAxis type="category" dataKey="name" width={110} tick={{ fontSize: 11 }} tickLine={false} axisLine={false} />
                      <Tooltip formatter={(v: number) => [`${v.toFixed(1)}%`, "% Achieved"]} cursor={{ fill: "hsl(214 32% 94%)" }} />
                      <ReferenceLine x={timeGonePct} stroke={COLORS.red} strokeDasharray="6 3" strokeWidth={2}
                        label={{ value: `${timeGonePct}%`, position: "insideTopRight", fontSize: 10, fill: COLORS.red }} />
                      <Bar dataKey="pct" name="% Achieved" shape={<GlassBar />}>
                        {[...salesExecData.filter(d => d.target > 0)].sort((a, b) => b.pct - a.pct).map(e => (
                          <Cell key={e.name} fill={e.pct >= timeGonePct ? COLORS.green : e.pct >= 50 ? COLORS.amber : COLORS.red} />
                        ))}
                      </Bar>
                    </BarChart>
                  </ResponsiveContainer>
                  <p className="text-xs text-muted-foreground mt-1">Green ≥ {timeGonePct}% (on pace) · Amber ≥ 50% · Red &lt; 50%</p>
                </div>
              </div>

              {/* ── Detail Table ── */}
              <div className="bg-card border border-border rounded-xl overflow-hidden">
                <div className="px-5 py-3.5 border-b border-border bg-gradient-to-r from-slate-50 to-slate-100/40 flex flex-wrap items-center gap-3">
                  <div className="flex items-center gap-2.5">
                    <div className="h-7 w-7 rounded-lg bg-gradient-to-br from-slate-600 to-slate-800 shadow-sm flex items-center justify-center flex-shrink-0">
                      <svg xmlns="http://www.w3.org/2000/svg" className="h-3.5 w-3.5 text-white" viewBox="0 0 24 24" fill="none" stroke="currentColor" strokeWidth="2" strokeLinecap="round" strokeLinejoin="round"><line x1="8" y1="6" x2="21" y2="6"/><line x1="8" y1="12" x2="21" y2="12"/><line x1="8" y1="18" x2="21" y2="18"/><line x1="3" y1="6" x2="3.01" y2="6"/><line x1="3" y1="12" x2="3.01" y2="12"/><line x1="3" y1="18" x2="3.01" y2="18"/></svg>
                    </div>
                    <h2 className="text-sm font-semibold text-foreground tracking-tight">Executive Detail — Click headers to sort</h2>
                  </div>
                  <div className="flex gap-2 flex-wrap ml-auto">
                    {svNames.map(sv => (
                      <button key={sv} onClick={() => setAeSvFilter(sv)}
                        className={`px-3 py-1 rounded-md text-xs font-medium transition-colors ${aeSvFilter === sv ? "bg-primary text-primary-foreground" : "bg-muted text-muted-foreground hover:text-foreground"}`}>
                        {sv}
                      </button>
                    ))}
                  </div>
                </div>
                <div className="table-scroll-wrap">
                  <table className="w-full text-sm min-w-[980px]">
                    <thead>
                      <tr className="bg-gradient-to-r from-slate-800 to-slate-700">
                        <th className="text-left px-4 py-2.5 text-[11px] font-bold uppercase tracking-[0.07em] text-slate-200 whitespace-nowrap">#</th>
                        <th className="text-left px-4 py-2.5 text-[11px] font-bold uppercase tracking-[0.07em] text-slate-200 whitespace-nowrap">Account Executive</th>
                        <th className="text-left px-4 py-2.5 text-[11px] font-bold uppercase tracking-[0.07em] text-slate-200 whitespace-nowrap">Supervisor</th>
                        <th className="text-left px-4 py-2.5 text-[11px] font-bold uppercase tracking-[0.07em] text-slate-200 whitespace-nowrap">Zone</th>
                        <SortTh col="target"  label="Target (AED)" />
                        <SortTh col="mtd"     label="MTD Sales (AED)" />
                        <SortTh col="balance" label="Balance (AED)" />
                        <SortTh col="pct"     label="% Ach" />
                        <SortTh col="proj"    label="Proj. EOM (AED)" />
                        <SortTh col="reqDay"  label="Req/Day (AED)" />
                        <th className="text-center px-4 py-2.5 text-[11px] font-bold uppercase tracking-[0.07em] text-slate-200 whitespace-nowrap">Pace</th>
                      </tr>
                    </thead>
                    <tbody className="divide-y divide-border/40">
                      {sortedAEs.map((ae, i) => {
                        const isOnPace = ae.pct >= timeGonePct;
                        const pctCls   = ae.pct >= timeGonePct ? "text-emerald-600 font-bold" : ae.pct >= 50 ? "text-amber-600 font-bold" : "text-red-600 font-bold";
                        return (
                          <tr key={ae.name} className={`hover:bg-muted/30 transition-colors ${i % 2 === 0 ? "" : "bg-muted/10"}`}>
                            <td className="px-4 py-2.5 text-muted-foreground text-xs">{i + 1}</td>
                            <td className="px-4 py-2.5 font-medium text-foreground whitespace-nowrap">{ae.name}</td>
                            <td className="px-4 py-2.5 text-muted-foreground whitespace-nowrap">{ae.supervisor}</td>
                            <td className="px-4 py-2.5 text-muted-foreground whitespace-nowrap">{ae.zone || "—"}</td>
                            <td className="px-4 py-2.5 text-right text-foreground tabular-nums">{ae.target > 0 ? fmtFull(ae.target) : "—"}</td>
                            <td className="px-4 py-2.5 text-right text-blue-600 font-semibold tabular-nums">{fmtFull(ae.mtd)}</td>
                            <td className="px-4 py-2.5 text-right text-amber-600 tabular-nums">{ae.target > 0 ? fmtFull(ae.balance) : "—"}</td>
                            <td className={`px-4 py-2.5 text-right tabular-nums ${pctCls}`}>{ae.target > 0 ? `${ae.pct.toFixed(1)}%` : "—"}</td>
                            <td className="px-4 py-2.5 text-right text-foreground tabular-nums">{ae.target > 0 && daysGone > 0 ? fmtFull(ae.proj) : "—"}</td>
                            <td className="px-4 py-2.5 text-right text-foreground tabular-nums">{ae.target > 0 && daysRem > 0 ? fmtFull(ae.reqDay) : "—"}</td>
                            <td className="px-4 py-2.5 text-center">
                              {ae.target > 0 ? (
                                <span className={`inline-flex items-center gap-1 px-2 py-0.5 rounded-full text-[10px] font-semibold ${isOnPace ? "bg-emerald-100 text-emerald-700" : "bg-red-100 text-red-700"}`}>
                                  {isOnPace ? "✓ On Pace" : "↓ Behind"}
                                </span>
                              ) : <span className="text-muted-foreground text-xs">—</span>}
                            </td>
                          </tr>
                        );
                      })}
                    </tbody>
                  </table>
                </div>
              </div>

              {/* ── By Supervisor + By Zone ── */}
              <div className="grid grid-cols-1 lg:grid-cols-2 gap-4">
                {/* By Supervisor */}
                <div className="bg-card border border-border rounded-xl overflow-hidden">
                  <div className="px-5 py-3.5 border-b border-border bg-gradient-to-r from-violet-50 to-purple-50/40 flex items-center gap-2.5">
                    <div className="h-7 w-7 rounded-lg bg-gradient-to-br from-violet-500 to-violet-700 shadow-sm flex items-center justify-center flex-shrink-0">
                      <svg xmlns="http://www.w3.org/2000/svg" className="h-3.5 w-3.5 text-white" viewBox="0 0 24 24" fill="none" stroke="currentColor" strokeWidth="2" strokeLinecap="round" strokeLinejoin="round"><path d="M17 21v-2a4 4 0 0 0-4-4H5a4 4 0 0 0-4 4v2"/><circle cx="9" cy="7" r="4"/><path d="M23 21v-2a4 4 0 0 0-3-3.87"/><path d="M16 3.13a4 4 0 0 1 0 7.75"/></svg>
                    </div>
                    <h2 className="text-sm font-semibold text-foreground tracking-tight">Avg Achievement % by Supervisor Team</h2>
                  </div>
                  <div className="p-4">
                    <ResponsiveContainer width="100%" height={Math.max(200, svSummary.length * 42)}>
                      <BarChart layout="vertical" data={svSummary} margin={{ top: 4, right: 56, left: 4, bottom: 4 }} barSize={18}>
                        <CartesianGrid strokeDasharray="3 3" stroke="hsl(214 32% 88%)" horizontal={false} />
                        <XAxis type="number" domain={[0, (dm: number) => Math.ceil(Math.max(dm, 100) / 10) * 10]} unit="%" tick={{ fontSize: 11 }} tickLine={false} axisLine={false} />
                        <YAxis type="category" dataKey="sv" width={90} tick={{ fontSize: 11 }} tickLine={false} axisLine={false} />
                        <Tooltip formatter={(v: number, _: string, p) => [`${v}% avg (${(p.payload as typeof svSummary[0]).count} AEs)`, "Team Avg %"]} cursor={{ fill: "hsl(214 32% 94%)" }} />
                        <ReferenceLine x={timeGonePct} stroke={COLORS.red} strokeDasharray="6 3" strokeWidth={1.5}
                          label={{ value: `${timeGonePct}%`, position: "insideTopRight", fontSize: 9, fill: COLORS.red }} />
                        <Bar dataKey="avgPct" name="Avg %" shape={<GlassBar />}>
                          {svSummary.map(s => (
                            <Cell key={s.sv} fill={s.avgPct >= timeGonePct ? COLORS.green : s.avgPct >= 50 ? COLORS.amber : COLORS.red} />
                          ))}
                        </Bar>
                      </BarChart>
                    </ResponsiveContainer>
                  </div>
                </div>

                {/* By Zone */}
                <div className="bg-card border border-border rounded-xl overflow-hidden">
                  <div className="px-5 py-3.5 border-b border-border bg-gradient-to-r from-teal-50 to-cyan-50/40 flex items-center gap-2.5">
                    <div className="h-7 w-7 rounded-lg bg-gradient-to-br from-teal-500 to-teal-700 shadow-sm flex items-center justify-center flex-shrink-0">
                      <svg xmlns="http://www.w3.org/2000/svg" className="h-3.5 w-3.5 text-white" viewBox="0 0 24 24" fill="none" stroke="currentColor" strokeWidth="2" strokeLinecap="round" strokeLinejoin="round"><circle cx="12" cy="10" r="3"/><path d="M12 2a8 8 0 0 0-8 8c0 5.25 8 13 8 13s8-7.75 8-13a8 8 0 0 0-8-8z"/></svg>
                    </div>
                    <h2 className="text-sm font-semibold text-foreground tracking-tight">Avg Achievement % by Zone</h2>
                  </div>
                  <div className="p-4">
                    <ResponsiveContainer width="100%" height={Math.max(200, zoneSummary.length * 42)}>
                      <BarChart layout="vertical" data={zoneSummary} margin={{ top: 4, right: 56, left: 4, bottom: 4 }} barSize={18}>
                        <CartesianGrid strokeDasharray="3 3" stroke="hsl(214 32% 88%)" horizontal={false} />
                        <XAxis type="number" domain={[0, (dm: number) => Math.ceil(Math.max(dm, 100) / 10) * 10]} unit="%" tick={{ fontSize: 11 }} tickLine={false} axisLine={false} />
                        <YAxis type="category" dataKey="zone" width={90} tick={{ fontSize: 11 }} tickLine={false} axisLine={false} />
                        <Tooltip formatter={(v: number, _: string, p) => [`${v}% avg (${(p.payload as typeof zoneSummary[0]).count} AEs)`, "Zone Avg %"]} cursor={{ fill: "hsl(214 32% 94%)" }} />
                        <ReferenceLine x={timeGonePct} stroke={COLORS.red} strokeDasharray="6 3" strokeWidth={1.5}
                          label={{ value: `${timeGonePct}%`, position: "insideTopRight", fontSize: 9, fill: COLORS.red }} />
                        <Bar dataKey="avgPct" name="Avg %" shape={<GlassBar />}>
                          {zoneSummary.map(z => (
                            <Cell key={z.zone} fill={z.avgPct >= timeGonePct ? COLORS.green : z.avgPct >= 50 ? COLORS.amber : COLORS.red} />
                          ))}
                        </Bar>
                      </BarChart>
                    </ResponsiveContainer>
                  </div>
                </div>
              </div>
            </>
          );
        })()}

        {/* ─── BRAND PERFORMANCE TAB ─── */}
        {activeTab === "brands" && (
          <>
            {/* Filters row */}
            <div className="bg-card border border-border rounded-xl p-4 space-y-3">
              {/* Search by brand name */}
              <div className="flex items-center gap-3">
                <span className="text-xs font-medium text-muted-foreground w-24 shrink-0">Brand</span>
                <input
                  type="text"
                  placeholder="Search brand…"
                  value={brandSearch}
                  onChange={e => setBrandSearch(e.target.value)}
                  className="flex-1 max-w-xs px-3 py-1.5 text-sm bg-muted border border-border rounded-md text-foreground placeholder:text-muted-foreground focus:outline-none focus:ring-1 focus:ring-primary"
                />
                {brandSearch && (
                  <button onClick={() => setBrandSearch("")} className="text-xs text-muted-foreground hover:text-foreground">
                    Clear
                  </button>
                )}
              </div>
              {/* Sort column */}
              <div className="flex items-center gap-3 flex-wrap">
                <span className="text-xs font-medium text-muted-foreground w-24 shrink-0">Sort by</span>
                <div className="flex gap-2 flex-wrap">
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
                      className={`px-3 py-1 rounded-md text-xs font-medium transition-colors flex items-center gap-1 ${
                        brandSortCol === col.value
                          ? "bg-primary text-primary-foreground"
                          : "bg-muted text-muted-foreground hover:text-foreground"
                      }`}
                    >
                      {col.label}
                      {brandSortCol === col.value && (
                        <span>{brandSortDir === "asc" ? "↑" : "↓"}</span>
                      )}
                    </button>
                  ))}
                </div>
              </div>
              {/* Filter by achievement */}
              <div className="flex items-center gap-3 flex-wrap">
                <span className="text-xs font-medium text-muted-foreground w-24 shrink-0">Achievement</span>
                <div className="flex gap-2 flex-wrap">
                  {[
                    { label: "All",         value: "All" },
                    { label: `On Pace ≥${timeGonePct}%`, value: "onpace" },
                    { label: `50–${timeGonePct}%`,      value: "mid" },
                    { label: "Below 50%",   value: "low" },
                    { label: "No Target",   value: "none" },
                  ].map(opt => (
                    <button
                      key={opt.value}
                      onClick={() => setBrandAchievement(opt.value)}
                      className={`px-3 py-1 rounded-md text-xs font-medium transition-colors ${
                        brandAchievement === opt.value
                          ? "bg-primary text-primary-foreground"
                          : "bg-muted text-muted-foreground hover:text-foreground"
                      }`}
                    >
                      {opt.label}
                    </button>
                  ))}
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
                  if (brandAchievement === "mid")    return br.target > 0 && (br.pct ?? 0) >= 50 && (br.pct ?? 0) < timeGonePct;
                  if (brandAchievement === "low")    return br.target > 0 && (br.pct ?? 0) < 50;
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
                      <div className="h-7 w-7 rounded-lg bg-gradient-to-br from-pink-500 to-pink-700 shadow-sm flex items-center justify-center flex-shrink-0">
                        <svg xmlns="http://www.w3.org/2000/svg" className="h-3.5 w-3.5 text-white" viewBox="0 0 24 24" fill="none" stroke="currentColor" strokeWidth="2" strokeLinecap="round" strokeLinejoin="round"><polyline points="22 12 18 12 15 21 9 3 6 12 2 12"/></svg>
                      </div>
                      <h2 className="text-sm font-semibold text-foreground">Brandwise Performance Detail</h2>
                    </div>
                    <span className="text-xs text-muted-foreground">{filtered.length} brand{filtered.length !== 1 ? "s" : ""}</span>
                  </div>
                  <div className="table-scroll-wrap">
                    <table className="w-full text-sm">
                      <thead>
                        <tr className="bg-gradient-to-r from-slate-800 to-slate-700">
                          <th className="text-left px-5 py-2.5 text-[11px] font-bold uppercase tracking-[0.07em] text-slate-200">Brand</th>
                          <th className="text-left px-5 py-2.5 text-[11px] font-bold uppercase tracking-[0.07em] text-slate-200">Principal</th>
                          <th className="text-right px-5 py-2.5 text-[11px] font-bold uppercase tracking-[0.07em] text-slate-200">Target</th>
                          <th className="text-right px-5 py-2.5 text-[11px] font-bold uppercase tracking-[0.07em] text-slate-200">MTD Sales</th>
                          <th className="text-right px-5 py-2.5 text-[11px] font-bold uppercase tracking-[0.07em] text-slate-200">% Achieved</th>
                          <th className="px-5 py-2.5 text-[11px] font-bold uppercase tracking-[0.07em] text-slate-200">Progress</th>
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
                            <td className={`px-5 py-3 text-right font-bold ${br.target > 0 ? pctColor(br.pct ?? 0) : "text-muted-foreground"}`}>
                              {br.target > 0 ? `${(br.pct ?? 0).toFixed(1)}%` : "—"}
                            </td>
                            <td className="px-5 py-3">
                              {br.target > 0 && (br.pct ?? 0) >= 0 && (
                                <div className="h-2 bg-muted rounded-full overflow-hidden w-24">
                                  <div
                                    className={`h-full rounded-full ${pctBg(br.pct ?? 0)}`}
                                    style={{ width: `${Math.min(br.pct ?? 0, 100)}%` }}
                                  />
                                </div>
                              )}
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
                <div className="px-5 py-3.5 border-b border-border bg-gradient-to-r from-indigo-50 to-blue-50/40 flex items-center gap-2.5">
                  <div className="h-7 w-7 rounded-lg bg-gradient-to-br from-indigo-500 to-indigo-700 shadow-sm flex items-center justify-center flex-shrink-0">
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
                  const avatarGrads = ["from-violet-500 to-purple-700", "from-rose-500 to-pink-700"];
                  const barGrad = isOnPace
                    ? "from-emerald-400 to-teal-500"
                    : kam.pct >= 40 ? "from-amber-400 to-orange-500" : "from-red-400 to-red-600";
                  const accentBar = isOnPace
                    ? "from-emerald-500 to-teal-500"
                    : kam.pct >= 40 ? "from-amber-400 to-orange-500" : "from-red-500 to-red-600";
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
                        <p className={`text-sm font-bold mt-2 ${pctColor(kam.pct)}`}>{kam.pct.toFixed(1)}% achieved</p>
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
                            className="absolute top-0 w-px h-2.5 bg-blue-400/70"
                            style={{ left: `${Math.min(timeGonePct, 100)}%` }}
                          />
                          <span
                            className="absolute text-[9px] text-blue-400/80 font-semibold"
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
                    <XAxis type="number" domain={[0, 100]} unit="%" tick={{ fontSize: 10 }} tickLine={false} axisLine={false} />
                    <YAxis type="category" dataKey="manager" tick={{ fontSize: 11 }} tickLine={false} axisLine={false} width={90} />
                    <Tooltip formatter={(v: number, _: string, p) => {
                      const d = p.payload as typeof keyAccountsData[0];
                      return [`${v.toFixed(1)}% (AED ${fmtFull(d.indomie_mtd)} / ${fmtFull(d.indomie_target)})`, "Indomie"];
                    }} />
                    <ReferenceLine x={timeGonePct} stroke={COLORS.amber} strokeDasharray="5 3" strokeWidth={2}
                      label={{ value: `${timeGonePct}%`, position: "insideTopRight", fontSize: 9, fill: COLORS.amber }} />
                    <Bar dataKey={(d) => d.indomie_target > 0 ? +(d.indomie_mtd / d.indomie_target * 100).toFixed(1) : 0}
                      name="Indomie %" shape={<GlassBar />}>
                      {keyAccountsData.map(entry => {
                        const p = entry.indomie_target > 0 ? entry.indomie_mtd / entry.indomie_target * 100 : 0;
                        return <Cell key={entry.manager} fill={p >= timeGonePct ? COLORS.green : p >= 40 ? COLORS.amber : COLORS.red} />;
                      })}
                    </Bar>
                  </BarChart>
                </ResponsiveContainer>
                </div>
              </div>

              {/* Other Brands */}
              <div className="bg-card border border-border rounded-xl overflow-hidden">
                <div className="px-5 py-3.5 border-b border-border bg-gradient-to-r from-purple-50 to-violet-50/40 flex items-center gap-2.5">
                  <div className="h-7 w-7 rounded-lg bg-gradient-to-br from-purple-500 to-purple-700 shadow-sm flex items-center justify-center flex-shrink-0">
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
                    <XAxis type="number" domain={[0, 100]} unit="%" tick={{ fontSize: 10 }} tickLine={false} axisLine={false} />
                    <YAxis type="category" dataKey="manager" tick={{ fontSize: 11 }} tickLine={false} axisLine={false} width={90} />
                    <Tooltip formatter={(v: number, _: string, p) => {
                      const d = p.payload as typeof keyAccountsData[0];
                      return [`${v.toFixed(1)}% (AED ${fmtFull(d.other_mtd)} / ${fmtFull(d.other_target)})`, "Other Brands"];
                    }} />
                    <ReferenceLine x={timeGonePct} stroke={COLORS.amber} strokeDasharray="5 3" strokeWidth={2}
                      label={{ value: `${timeGonePct}%`, position: "insideTopRight", fontSize: 9, fill: COLORS.amber }} />
                    <Bar dataKey={(d) => d.other_target > 0 ? +(d.other_mtd / d.other_target * 100).toFixed(1) : 0}
                      name="Other Brands %" shape={<GlassBar />}>
                      {keyAccountsData.map((entry: KeyAccountRow) => {
                        const p = entry.other_target > 0 ? entry.other_mtd / entry.other_target * 100 : 0;
                        return <Cell key={entry.manager} fill={p >= timeGonePct ? COLORS.green : p >= 40 ? COLORS.amber : COLORS.red} />;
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
                <table className="w-full text-sm table-fixed min-w-[820px]">
                  <colgroup>
                    <col className="w-28" />
                    <col className="w-32" />
                    <col />
                    <col className="w-36" />
                    <col className="w-36" />
                    <col className="w-36" />
                    <col className="w-20" />
                  </colgroup>
                  <thead>
                    <tr className="bg-gradient-to-r from-slate-800 to-slate-700">
                      <th className="text-left px-4 py-2.5 text-[11px] font-bold uppercase tracking-[0.07em] text-slate-200">KAM</th>
                      <th className="text-left px-4 py-2.5 text-[11px] font-bold uppercase tracking-[0.07em] text-slate-200">KAE</th>
                      <th className="text-left px-4 py-2.5 text-[11px] font-bold uppercase tracking-[0.07em] text-slate-200">Customer Group</th>
                      <th className="text-right px-4 py-2.5 text-[11px] font-bold uppercase tracking-[0.07em] text-slate-200">Target (AED)</th>
                      <th className="text-right px-4 py-2.5 text-[11px] font-bold uppercase tracking-[0.07em] text-slate-200">MTD Sales (AED)</th>
                      <th className="text-right px-4 py-2.5 text-[11px] font-bold uppercase tracking-[0.07em] text-slate-200">Balance (AED)</th>
                      <th className="text-right px-4 py-2.5 text-[11px] font-bold uppercase tracking-[0.07em] text-slate-200">% Ach</th>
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
                            <td className={`px-4 py-3 text-right font-bold ${pctColor(ka.pct)}`}>{ka.pct.toFixed(1)}%</td>
                          </tr>
                        )),
                        <tr key={`${kamName}-total`} className="bg-blue-50 font-semibold border-t border-border">
                          <td className="px-4 py-2.5 text-foreground text-xs" colSpan={3}>{kamName} Total</td>
                          <td className="px-4 py-2.5 text-right text-foreground">{fmtFull(kamTotals.target)}</td>
                          <td className="px-4 py-2.5 text-right text-blue-600">{fmtFull(kamTotals.mtd)}</td>
                          <td className="px-4 py-2.5 text-right text-amber-600">{fmtFull(bal(kamTotals.target, kamTotals.mtd))}</td>
                          <td className={`px-4 py-2.5 text-right font-bold ${pctColor(kamTotals.pct)}`}>{kamTotals.pct.toFixed(1)}%</td>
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
                      <td className={`px-4 py-3 text-right font-bold ${pctColor(kaTotalPct)}`}>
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
            <div className={`value ${overallKPIs.achievementPct >= timeGonePct ? "pr-green" : overallKPIs.achievementPct >= 35 ? "pr-amber" : "pr-red"}`}>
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
                  <td className={`r ${mg.pct >= timeGonePct ? "pr-green" : mg.pct >= 35 ? "pr-amber" : "pr-red"}`} style={{ fontWeight:700 }}>{mg.pct.toFixed(1)}%</td>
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
                <td className={`r ${sv.pct >= timeGonePct ? "pr-green" : sv.pct >= 35 ? "pr-amber" : "pr-red"}`} style={{ fontWeight:700 }}>{sv.pct.toFixed(1)}%</td>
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
                <td className={`r ${ka.pct >= timeGonePct ? "pr-green" : ka.pct >= 35 ? "pr-amber" : "pr-red"}`} style={{ fontWeight:700 }}>{ka.pct.toFixed(1)}%</td>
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
