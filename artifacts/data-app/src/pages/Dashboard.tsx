import { useState, useMemo, useRef, useCallback } from "react";
import {
  BarChart, Bar, XAxis, YAxis, CartesianGrid, Tooltip, Legend,
  ResponsiveContainer, RadialBarChart, RadialBar, Cell,
  ComposedChart, Line, PieChart, Pie,
} from "recharts";
import { useData } from "@/context/DataContext";
import { exportToPDF } from "@/utils/exportPDF";
import type { ParsedData } from "@/utils/parseExcel";

const COLORS = {
  blue:   "hsl(211 100% 47%)",
  purple: "hsl(250 100% 68%)",
  green:  "hsl(130 100% 28%)",
  red:    "hsl(0 91% 34%)",
  amber:  "hsl(38 92% 50%)",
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

function pctBarColor(pct: number) {
  if (pct >= 70) return COLORS.green;
  if (pct >= 50) return COLORS.blue;
  if (pct >= 35) return COLORS.amber;
  return COLORS.red;
}

interface TipProps {
  active?: boolean;
  payload?: Array<{ name: string; value: number; color: string }>;
  label?: string;
}

function CustomTooltip({ active, payload, label }: TipProps) {
  if (!active || !payload?.length) return null;
  return (
    <div className="bg-card border border-border rounded-lg px-3 py-2 text-sm shadow-lg z-50">
      <p className="font-semibold text-foreground mb-1">{label}</p>
      {payload.map((p, i) => (
        <p key={i} style={{ color: p.color }}>{p.name}: {fmt(p.value)}</p>
      ))}
    </div>
  );
}

function KpiCard({ label, value, sub, accent }: { label: string; value: string; sub?: string; accent?: string }) {
  return (
    <div className="bg-card border border-border rounded-xl p-4 flex flex-col gap-1">
      <span className="text-xs font-medium text-muted-foreground uppercase tracking-wider">{label}</span>
      <span className={`text-2xl font-bold ${accent ?? "text-foreground"}`}>{value}</span>
      {sub && <span className="text-xs text-muted-foreground">{sub}</span>}
    </div>
  );
}

type Tab = "overview" | "supervisors" | "brands" | "accounts" | "drr";
type BrandSort = "mtd" | "target" | "pct" | "brand";

// ─── Status badge ─────────────────────────────────────────────────────────────
function StatusBadge({ status }: { status: "ahead" | "on-track" | "behind" | "critical" }) {
  const map = {
    ahead:    "bg-emerald-100 text-emerald-700 dark:bg-emerald-900/40 dark:text-emerald-300",
    "on-track": "bg-blue-100 text-blue-700 dark:bg-blue-900/40 dark:text-blue-300",
    behind:   "bg-amber-100 text-amber-700 dark:bg-amber-900/40 dark:text-amber-300",
    critical: "bg-red-100 text-red-700 dark:bg-red-900/40 dark:text-red-300",
  };
  const label = { ahead: "Ahead", "on-track": "On Track", behind: "Behind", critical: "Critical" };
  return (
    <span className={`inline-flex items-center px-2 py-0.5 rounded-full text-xs font-semibold ${map[status]}`}>
      {label[status]}
    </span>
  );
}

function drrStatus(projectedPct: number): "ahead" | "on-track" | "behind" | "critical" {
  if (projectedPct >= 100) return "ahead";
  if (projectedPct >= 85)  return "on-track";
  if (projectedPct >= 65)  return "behind";
  return "critical";
}

// Empty data used as safe default while hooks run before any data is loaded
const EMPTY: ParsedData = {
  reportDate: "", timeGonePct: 0, daysGone: 0, daysTotal: 30,
  overallKPIs: { totalTarget: 0, totalMTD: 0, achievementPct: 0 },
  supervisorData: [], supervisorBrandSplit: [], keyAccountsData: [], brandData: [], salesExecData: [],
  sheetNames: [],
};

export default function Dashboard() {
  const { data, fileName, loading, error, loadFile, clearFile, clearError } = useData();

  // All hooks must run unconditionally — use safe fallback when data is null
  const d = data ?? EMPTY;
  const {
    reportDate, timeGonePct, daysGone, daysTotal,
    overallKPIs, supervisorData, supervisorBrandSplit,
    keyAccountsData, brandData, salesExecData,
  } = d;

  const fileInputRef = useRef<HTMLInputElement>(null);

  const [activeTab,  setActiveTab]  = useState<Tab>("overview");
  const [exporting,  setExporting]  = useState(false);
  const [execFilter, setExecFilter] = useState("All");

  // Brand tab
  const [brandSearch, setBrandSearch]     = useState("");
  const [brandSupplier, setBrandSupplier] = useState("All");
  const [brandSort, setBrandSort]         = useState<BrandSort>("mtd");
  const [brandFilter, setBrandFilter]     = useState<"all" | "targeted" | "above" | "below">("all");
  const [brandPage, setBrandPage]         = useState(0);
  const PAGE = 20;

  const allSuppliers = useMemo(() =>
    ["All", ...Array.from(new Set(brandData.map(b => b.supplier))).sort()], [brandData]);

  const filteredBrands = useMemo(() => {
    let r = [...brandData];
    if (brandSearch.trim()) {
      const q = brandSearch.toLowerCase();
      r = r.filter(b => b.brand.toLowerCase().includes(q) || b.supplier.toLowerCase().includes(q));
    }
    if (brandSupplier !== "All") r = r.filter(b => b.supplier === brandSupplier);
    if (brandFilter === "targeted") r = r.filter(b => b.target > 0);
    if (brandFilter === "above")    r = r.filter(b => b.pct !== null && b.pct >= 70);
    if (brandFilter === "below")    r = r.filter(b => b.pct !== null && b.pct < 50 && b.pct >= 0);
    r.sort((a, b) => {
      if (brandSort === "brand")  return a.brand.localeCompare(b.brand);
      if (brandSort === "target") return b.target - a.target;
      if (brandSort === "pct")    return (b.pct ?? -999) - (a.pct ?? -999);
      return b.mtd - a.mtd;
    });
    return r;
  }, [brandData, brandSearch, brandSupplier, brandSort, brandFilter]);

  const pagedBrands  = filteredBrands.slice(brandPage * PAGE, (brandPage + 1) * PAGE);
  const totalBrandPages = Math.ceil(filteredBrands.length / PAGE);

  // DRR computations
  const daysRemaining = daysTotal - daysGone;
  const drrRows = useMemo(() => supervisorData.map(sv => {
    const dailyActual  = daysGone > 0 ? sv.mtd / daysGone : 0;
    const projected    = dailyActual * daysTotal;
    const projectedPct = sv.target > 0 ? (projected / sv.target) * 100 : 0;
    const requiredDaily = daysRemaining > 0 ? (sv.target - sv.mtd) / daysRemaining : 0;
    const gapVsRequired = dailyActual - requiredDaily;
    return {
      ...sv,
      dailyActual: Math.round(dailyActual),
      projected: Math.round(projected),
      projectedPct: Math.round(projectedPct * 10) / 10,
      requiredDaily: Math.round(requiredDaily),
      gapVsRequired: Math.round(gapVsRequired),
      status: drrStatus(projectedPct),
    };
  }), [supervisorData, daysGone, daysTotal, daysRemaining]);

  const overallDailyActual  = daysGone > 0 ? overallKPIs.totalMTD / daysGone : 0;
  const overallProjected    = overallDailyActual * daysTotal;
  const overallProjectedPct = overallKPIs.totalTarget > 0 ? (overallProjected / overallKPIs.totalTarget) * 100 : 0;
  const overallRequiredDaily = daysRemaining > 0 ? (overallKPIs.totalTarget - overallKPIs.totalMTD) / daysRemaining : 0;

  // Top 15 chart brands
  const chartBrands = useMemo(() =>
    [...brandData].filter(b => b.target > 0 && b.mtd > 0).sort((a, b) => b.mtd - a.mtd).slice(0, 15), [brandData]);

  const achievementBrands = useMemo(() =>
    [...brandData].filter(b => b.target > 0 && b.pct !== null && b.pct >= 0 && b.pct <= 200)
      .sort((a, b) => (b.pct ?? 0) - (a.pct ?? 0)).slice(0, 30), [brandData]);

  const supervisors = [...new Set(salesExecData.map(d => d.supervisor))];
  const filteredExecs = execFilter === "All" ? salesExecData : salesExecData.filter(d => d.supervisor === execFilter);

  const brandsWithTarget  = brandData.filter(b => b.target > 0);
  const brandsOnTrack     = brandsWithTarget.filter(b => b.pct !== null && b.pct >= 70).length;
  const brandsBehind      = brandsWithTarget.filter(b => b.pct !== null && b.pct < 50 && b.pct >= 0).length;
  const brandsOverTarget  = brandsWithTarget.filter(b => b.pct !== null && b.pct > 100).length;

  const tabs: { id: Tab; label: string }[] = [
    { id: "overview",    label: "Overview" },
    { id: "supervisors", label: "Supervisor Detail" },
    { id: "brands",      label: "Brand Performance" },
    { id: "accounts",    label: "Key Accounts" },
    { id: "drr",         label: "Daily Run Rate" },
  ];

  const handleExportPDF = useCallback(async () => {
    if (exporting || !data) return;
    setExporting(true);
    try {
      await exportToPDF(data, fileName, activeTab);
    } finally {
      setExporting(false);
    }
  }, [exporting, data, fileName, activeTab]);

  // ── File input trigger ────────────────────────────────────────────────────
  const triggerUpload = () => fileInputRef.current?.click();
  const fileInput = (
    <input
      ref={fileInputRef}
      type="file"
      accept=".xlsx,.xls"
      className="hidden"
      onChange={e => {
        const file = e.target.files?.[0];
        if (file) loadFile(file);
        e.target.value = "";
      }}
    />
  );

  // ── Loading screen (shown while parsing a new file) ───────────────────────
  if (loading) {
    return (
      <div className="min-h-screen bg-background flex flex-col items-center justify-center gap-6">
        {fileInput}
        <div className="w-14 h-14 border-4 border-primary border-t-transparent rounded-full animate-spin" />
        <div className="text-center">
          <p className="text-lg font-semibold text-foreground">Parsing file…</p>
          <p className="text-sm text-muted-foreground mt-1">Reading sheets and calculating totals</p>
        </div>
      </div>
    );
  }

  // ── Upload prompt (shown when no file has been loaded yet, or after clear) ─
  if (!data) {
    return (
      <div className="min-h-screen bg-background flex flex-col">
        {fileInput}
        {/* Error banner if a previous upload failed */}
        {error && (
          <div className="bg-red-50 dark:bg-red-950/40 border-b border-red-200 dark:border-red-800 px-6 py-3">
            <div className="max-w-2xl mx-auto flex items-start gap-3">
              <span className="text-red-500 text-lg leading-none mt-0.5 shrink-0">⚠</span>
              <div className="flex-1 min-w-0">
                <p className="text-sm font-semibold text-red-700 dark:text-red-400">File not supported</p>
                <p className="text-xs text-red-600 dark:text-red-500 mt-0.5 whitespace-pre-line leading-relaxed">{error}</p>
              </div>
              <button onClick={clearError} className="shrink-0 text-red-400 hover:text-red-600 transition-colors text-lg leading-none" aria-label="Dismiss">✕</button>
            </div>
          </div>
        )}
        <div className="flex-1 flex flex-col items-center justify-center gap-8 px-6 py-16">
          <div className="text-center max-w-md">
            <div className="w-20 h-20 rounded-2xl bg-primary/10 flex items-center justify-center mx-auto mb-6">
              <span className="text-4xl">📊</span>
            </div>
            <h1 className="text-2xl font-bold text-foreground tracking-tight">Sales vs. Target Dashboard</h1>
            <p className="text-muted-foreground mt-3 leading-relaxed">
              Upload your Sales vs. Target Excel file to populate the dashboard.<br />
              The file must contain a <strong>Supervisor Summary</strong> sheet and a <strong>Brandwise Performance</strong> sheet.
            </p>
          </div>
          <button
            onClick={triggerUpload}
            className="px-8 py-3 rounded-xl bg-primary text-primary-foreground font-semibold text-base hover:bg-primary/90 transition-colors shadow-md"
          >
            📂 Load Excel File
          </button>
          <div className="grid grid-cols-1 sm:grid-cols-3 gap-4 max-w-xl w-full text-center">
            {[
              { icon: "📋", label: "5 Dashboard Tabs", sub: "Overview, Supervisors, Brands, Key Accounts, Daily Run Rate" },
              { icon: "📈", label: "Live Charts", sub: "Bar, radial, and composed charts built from your data" },
              { icon: "📄", label: "PDF Export", sub: "Generate a formatted report from any tab" },
            ].map(item => (
              <div key={item.label} className="bg-card border border-border rounded-xl p-4">
                <div className="text-2xl mb-2">{item.icon}</div>
                <p className="font-semibold text-sm text-foreground">{item.label}</p>
                <p className="text-xs text-muted-foreground mt-1">{item.sub}</p>
              </div>
            ))}
          </div>
        </div>
      </div>
    );
  }

  return (
    <div className="min-h-screen bg-background">
      {/* ── Error alert banner ────────────────────────────────────────────── */}
      {error && (
        <div className="bg-red-50 dark:bg-red-950/40 border-b border-red-200 dark:border-red-800 px-6 py-3">
          <div className="max-w-[1400px] mx-auto flex items-start gap-3">
            <span className="text-red-500 text-lg leading-none mt-0.5 shrink-0">⚠</span>
            <div className="flex-1 min-w-0">
              <p className="text-sm font-semibold text-red-700 dark:text-red-400">File not supported</p>
              <p className="text-xs text-red-600 dark:text-red-500 mt-0.5 whitespace-pre-line leading-relaxed">{error}</p>
            </div>
            <button
              onClick={clearError}
              className="shrink-0 text-red-400 hover:text-red-600 dark:hover:text-red-300 transition-colors text-lg leading-none"
              aria-label="Dismiss"
            >
              ✕
            </button>
          </div>
        </div>
      )}

      {/* ── Header ─────────────────────────────────────────────────────────── */}
      <header className="border-b border-border bg-card px-6 py-4">
        <div className="max-w-[1400px] mx-auto flex items-center justify-between gap-4 flex-wrap">
          <div>
            <h1 className="text-xl font-bold text-foreground tracking-tight">Sales vs. Target Dashboard</h1>
            <p className="text-sm text-muted-foreground mt-0.5">
              Retail Performance · {reportDate}
              {fileName && <span className="ml-2 text-xs text-primary">· {fileName}</span>}
            </p>
          </div>

          {/* File upload controls */}
          <div className="flex items-center gap-3 flex-wrap">
            {fileName && (
              <button
                onClick={clearFile}
                className="px-3 py-1.5 rounded-md border border-border text-xs text-muted-foreground hover:text-foreground transition-colors"
              >
                ✕ Clear file
              </button>
            )}
            <button
              onClick={handleExportPDF}
              disabled={exporting}
              className="px-4 py-1.5 rounded-md border border-border bg-card text-foreground text-xs font-medium hover:bg-muted transition-colors disabled:opacity-50 flex items-center gap-1.5"
            >
              {exporting
                ? <><span className="inline-block w-3 h-3 border-2 border-current border-t-transparent rounded-full animate-spin" /> Exporting…</>
                : "⬇ Export PDF"
              }
            </button>
            <button
              onClick={triggerUpload}
              className="px-4 py-1.5 rounded-md bg-primary text-primary-foreground text-xs font-medium hover:bg-primary/90 transition-colors"
            >
              📂 Load New File
            </button>
            {fileInput}
            <div className="text-right">
              <p className="text-xs text-muted-foreground">Time Gone</p>
              <p className="text-sm font-semibold text-foreground">{timeGonePct}%</p>
            </div>
            <div className="h-8 w-8 rounded-full bg-primary/10 border border-primary/20 flex items-center justify-center shrink-0">
              <span className="text-xs font-bold text-primary">{daysGone}/{daysTotal}</span>
            </div>
          </div>
        </div>
      </header>

      {/* ── Tabs ───────────────────────────────────────────────────────────── */}
      <div className="border-b border-border bg-card">
        <div className="max-w-[1400px] mx-auto px-6 flex gap-1 overflow-x-auto">
          {tabs.map(t => (
            <button
              key={t.id}
              onClick={() => setActiveTab(t.id)}
              className={`px-4 py-3 text-sm font-medium border-b-2 transition-colors whitespace-nowrap ${
                activeTab === t.id
                  ? "border-primary text-primary"
                  : "border-transparent text-muted-foreground hover:text-foreground"
              }`}
            >
              {t.label}
            </button>
          ))}
        </div>
      </div>

      <main className="max-w-[1400px] mx-auto px-6 py-6 space-y-6">

        {/* ════════════════════════════════════════════ OVERVIEW ══ */}
        {activeTab === "overview" && (
          <>
            <div className="grid grid-cols-2 sm:grid-cols-4 gap-4">
              <KpiCard label="Total Target"  value={`AED ${fmt(overallKPIs.totalTarget)}`} sub={reportDate.replace(/\s+\d+,?/, "")} />
              <KpiCard label="MTD Sales"     value={`AED ${fmt(overallKPIs.totalMTD)}`}    sub={`as of ${reportDate}`} accent="text-blue-600 dark:text-blue-400" />
              <KpiCard label="% Achieved"    value={`${overallKPIs.achievementPct.toFixed(1)}%`} sub={`vs. ${timeGonePct}% time gone`} accent={pctColor(overallKPIs.achievementPct)} />
              <KpiCard label="Balance to Go" value={`AED ${fmt(overallKPIs.totalTarget - overallKPIs.totalMTD)}`} sub={`in ${daysRemaining} days remaining`} accent="text-amber-600 dark:text-amber-400" />
            </div>

            <div className="grid grid-cols-1 lg:grid-cols-3 gap-4">
              <div className="bg-card border border-border rounded-xl p-4 flex flex-col items-center justify-center">
                <h2 className="text-sm font-semibold text-muted-foreground mb-2 self-start">Overall Achievement</h2>
                <div className="relative flex items-center justify-center" style={{ height: 180, width: "100%" }}>
                  <svg width="180" height="180" viewBox="0 0 180 180" className="absolute">
                    <circle cx="90" cy="90" r="70" fill="none" stroke="hsl(214 32% 88%)" strokeWidth="18" />
                    <circle cx="90" cy="90" r="70" fill="none" stroke={COLORS.blue} strokeWidth="18"
                      strokeDasharray={`${2 * Math.PI * 70 * Math.min(overallKPIs.achievementPct, 100) / 100} ${2 * Math.PI * 70}`}
                      strokeLinecap="round" transform="rotate(-90 90 90)" />
                  </svg>
                  <div className="flex flex-col items-center justify-center z-10">
                    <span className="text-3xl font-bold text-foreground">{overallKPIs.achievementPct.toFixed(1)}%</span>
                    <span className="text-xs text-muted-foreground">achieved</span>
                  </div>
                </div>
                <div className="grid grid-cols-2 gap-3 w-full mt-2">
                  <div className="bg-muted rounded-lg p-2 text-center">
                    <p className="text-xs text-muted-foreground">MTD Sales</p>
                    <p className="text-sm font-bold">AED {fmt(overallKPIs.totalMTD)}</p>
                  </div>
                  <div className="bg-muted rounded-lg p-2 text-center">
                    <p className="text-xs text-muted-foreground">Balance</p>
                    <p className="text-sm font-bold text-amber-600">AED {fmt(overallKPIs.totalTarget - overallKPIs.totalMTD)}</p>
                  </div>
                </div>
              </div>

              <div className="lg:col-span-2 bg-card border border-border rounded-xl p-4">
                <h2 className="text-sm font-semibold text-foreground mb-3">Supervisor: Target vs MTD Sales</h2>
                <ResponsiveContainer width="100%" height={220}>
                  <BarChart data={supervisorData} barSize={12} barGap={2}>
                    <CartesianGrid strokeDasharray="3 3" stroke="hsl(214 32% 88%)" vertical={false} />
                    <XAxis dataKey="name" tick={{ fontSize: 11 }} tickLine={false} axisLine={false} />
                    <YAxis tickFormatter={fmt} tick={{ fontSize: 11 }} tickLine={false} axisLine={false} width={48} />
                    <Tooltip content={<CustomTooltip />} />
                    <Legend wrapperStyle={{ fontSize: 12 }} />
                    <Bar dataKey="target" name="Target"    fill={COLORS.slate} radius={[3,3,0,0]} />
                    <Bar dataKey="mtd"    name="MTD Sales" fill={COLORS.blue}  radius={[3,3,0,0]} />
                  </BarChart>
                </ResponsiveContainer>
              </div>
            </div>

            <div className="bg-card border border-border rounded-xl p-5">
              <h2 className="text-sm font-semibold text-foreground mb-4">Achievement % by Supervisor</h2>
              <div className="grid grid-cols-1 sm:grid-cols-2 lg:grid-cols-3 gap-3">
                {[...supervisorData].sort((a,b) => b.pct - a.pct).map(sv => (
                  <div key={sv.name} className="flex flex-col gap-1">
                    <div className="flex items-center justify-between">
                      <span className="text-sm font-medium text-foreground">{sv.name}</span>
                      <span className={`text-sm font-bold ${pctColor(sv.pct)}`}>{sv.pct.toFixed(1)}%</span>
                    </div>
                    <div className="h-2 bg-muted rounded-full overflow-hidden">
                      <div className={`h-full rounded-full ${pctBg(sv.pct)}`} style={{ width: `${Math.min(sv.pct, 100)}%` }} />
                    </div>
                    <div className="flex justify-between text-xs text-muted-foreground">
                      <span>MTD: AED {fmt(sv.mtd)}</span>
                      <span>Tgt: AED {fmt(sv.target)}</span>
                    </div>
                  </div>
                ))}
              </div>
            </div>

            <div className="grid grid-cols-1 lg:grid-cols-2 gap-4">
              <div className="bg-card border border-border rounded-xl p-4">
                <h2 className="text-sm font-semibold text-foreground mb-3">Indomie vs Other Brands — MTD Sales</h2>
                <ResponsiveContainer width="100%" height={260}>
                  <BarChart data={supervisorBrandSplit} barSize={18} layout="vertical">
                    <CartesianGrid strokeDasharray="3 3" stroke="hsl(214 32% 88%)" horizontal={false} />
                    <XAxis type="number" tickFormatter={fmt} tick={{ fontSize: 10 }} tickLine={false} axisLine={false} />
                    <YAxis type="category" dataKey="name" tick={{ fontSize: 11 }} tickLine={false} axisLine={false} width={56} />
                    <Tooltip content={<CustomTooltip />} />
                    <Legend wrapperStyle={{ fontSize: 12 }} />
                    <Bar dataKey="indomie" name="Indomie"      stackId="a" fill={COLORS.blue}   />
                    <Bar dataKey="other"   name="Other Brands" stackId="a" fill={COLORS.purple} radius={[0,3,3,0]} />
                  </BarChart>
                </ResponsiveContainer>
              </div>

              {keyAccountsData.length > 0 && (
                <div className="bg-card border border-border rounded-xl p-4">
                  <h2 className="text-sm font-semibold text-foreground mb-3">Key Accounts Achievement</h2>
                  <div className="space-y-3">
                    {keyAccountsData.map(ka => (
                      <div key={ka.manager} className="flex flex-col gap-1">
                        <div className="flex items-center justify-between">
                          <div>
                            <span className="text-sm font-medium text-foreground">{ka.group}</span>
                            <span className="ml-2 text-xs text-muted-foreground">({ka.manager})</span>
                          </div>
                          <span className={`text-sm font-bold ${pctColor(ka.pct)}`}>{ka.pct.toFixed(1)}%</span>
                        </div>
                        <div className="h-2 bg-muted rounded-full overflow-hidden">
                          <div className={`h-full rounded-full ${pctBg(ka.pct)}`} style={{ width: `${Math.min(ka.pct,100)}%` }} />
                        </div>
                        <div className="flex justify-between text-xs text-muted-foreground">
                          <span>MTD: AED {fmt(ka.mtd)}</span><span>Tgt: AED {fmt(ka.target)}</span>
                        </div>
                      </div>
                    ))}
                  </div>
                </div>
              )}
            </div>
          </>
        )}

        {/* ════════════════════════════════════ SUPERVISOR DETAIL ══ */}
        {activeTab === "supervisors" && (() => {
          const svSorted     = [...supervisorData].sort((a,b) => b.pct - a.pct);
          const svAbovePace  = supervisorData.filter(s => s.pct >= timeGonePct).length;
          const svBelowPace  = supervisorData.length - svAbovePace;
          const topSv        = svSorted[0];
          const totalBalance = supervisorData.reduce((s,d) => s + (d.target - d.mtd), 0);
          return (
          <>
            {/* ── KPI row ────────────────────────────────────────────────── */}
            <div className="grid grid-cols-2 sm:grid-cols-4 gap-4">
              <KpiCard label="Total Supervisors" value={`${supervisorData.length}`} sub={`${svAbovePace} at or above pace`} />
              <KpiCard label="Above Pace" value={`${svAbovePace}`} sub={`≥ ${timeGonePct}% achieved`} accent="text-emerald-600 dark:text-emerald-400" />
              <KpiCard label="Below Pace" value={`${svBelowPace}`} sub="need acceleration" accent={svBelowPace > 0 ? "text-red-600 dark:text-red-400" : "text-foreground"} />
              <KpiCard label="Top Performer" value={topSv?.name ?? "—"} sub={topSv ? `${topSv.pct.toFixed(1)}% achieved` : ""} accent="text-emerald-600 dark:text-emerald-400" />
            </div>

            {/* ── Two charts side by side ─────────────────────────────────── */}
            <div className="grid grid-cols-1 lg:grid-cols-2 gap-4">
              {/* Target vs MTD horizontal grouped bars */}
              <div className="bg-card border border-border rounded-xl p-5">
                <h2 className="text-sm font-semibold text-foreground mb-1">Target vs MTD Sales</h2>
                <p className="text-xs text-muted-foreground mb-3">Sorted by MTD achievement</p>
                <ResponsiveContainer width="100%" height={Math.max(220, supervisorData.length * 44)}>
                  <BarChart data={svSorted} layout="vertical" barSize={10} barGap={2} margin={{ left: 4, right: 16 }}>
                    <CartesianGrid strokeDasharray="3 3" stroke="hsl(214 32% 88%)" horizontal={false} />
                    <XAxis type="number" tickFormatter={fmt} tick={{ fontSize: 10 }} tickLine={false} axisLine={false} />
                    <YAxis type="category" dataKey="name" tick={{ fontSize: 11 }} tickLine={false} axisLine={false} width={64} />
                    <Tooltip content={<CustomTooltip />} />
                    <Legend wrapperStyle={{ fontSize: 12 }} />
                    <Bar dataKey="target" name="Target"    fill={COLORS.slate}  radius={[0,3,3,0]} />
                    <Bar dataKey="mtd"    name="MTD Sales" fill={COLORS.blue}   radius={[0,3,3,0]} />
                  </BarChart>
                </ResponsiveContainer>
              </div>

              {/* Achievement % vs time-gone reference line */}
              <div className="bg-card border border-border rounded-xl p-5">
                <h2 className="text-sm font-semibold text-foreground mb-1">Achievement % vs Pace</h2>
                <p className="text-xs text-muted-foreground mb-3">Dashed line = {timeGonePct}% time elapsed</p>
                <ResponsiveContainer width="100%" height={Math.max(220, supervisorData.length * 44)}>
                  <ComposedChart data={svSorted} layout="vertical" margin={{ left: 4, right: 32 }}>
                    <CartesianGrid strokeDasharray="3 3" stroke="hsl(214 32% 88%)" horizontal={false} />
                    <XAxis type="number" tick={{ fontSize: 10 }} tickLine={false} axisLine={false} unit="%" domain={[0, Math.max(100, Math.ceil((Math.max(...supervisorData.map(s => s.pct)) + 5) / 10) * 10)]} />
                    <YAxis type="category" dataKey="name" tick={{ fontSize: 11 }} tickLine={false} axisLine={false} width={64} />
                    <Tooltip content={<CustomTooltip />} />
                    <Legend wrapperStyle={{ fontSize: 12 }} />
                    <Bar dataKey="pct" name="% Achieved" barSize={18} radius={[0,4,4,0]}>
                      {svSorted.map(entry => (
                        <Cell key={entry.name} fill={entry.pct >= timeGonePct ? COLORS.green : entry.pct >= 40 ? COLORS.amber : COLORS.red} />
                      ))}
                    </Bar>
                    <Line type="monotone" dataKey={() => timeGonePct} name={`Pace (${timeGonePct}%)`} stroke={COLORS.red} strokeWidth={2} strokeDasharray="6 3" dot={false} />
                  </ComposedChart>
                </ResponsiveContainer>
                <p className="text-xs text-muted-foreground mt-2">Green = on/above pace · Amber = below · Red = critical</p>
              </div>
            </div>

            {/* ── Supervisor scorecards ───────────────────────────────────── */}
            <div>
              <h2 className="text-sm font-semibold text-foreground mb-3">Individual Scorecards</h2>
              <div className="grid grid-cols-1 sm:grid-cols-2 lg:grid-cols-3 gap-4">
                {svSorted.map(sv => {
                  const r = 34;
                  const circ = 2 * Math.PI * r;
                  const filled = circ * Math.min(sv.pct, 100) / 100;
                  const balance = sv.target - sv.mtd;
                  return (
                    <div key={sv.name} className={`bg-card border rounded-xl p-4 flex gap-4 items-start ${sv.pct >= timeGonePct ? "border-emerald-200 dark:border-emerald-800" : sv.pct >= 40 ? "border-amber-200 dark:border-amber-800" : "border-red-200 dark:border-red-800"}`}>
                      {/* Circular gauge */}
                      <div className="shrink-0 flex flex-col items-center gap-1">
                        <svg width="84" height="84" viewBox="0 0 84 84">
                          <circle cx="42" cy="42" r={r} fill="none" stroke="hsl(214 32% 91%)" strokeWidth="9" />
                          <circle cx="42" cy="42" r={r} fill="none"
                            stroke={sv.pct >= timeGonePct ? COLORS.green : sv.pct >= 40 ? COLORS.amber : COLORS.red}
                            strokeWidth="9" strokeDasharray={`${filled} ${circ}`}
                            strokeLinecap="round" transform="rotate(-90 42 42)" />
                          <text x="42" y="39" textAnchor="middle" fontSize="13" fontWeight="700" fill="currentColor" className="fill-foreground">{sv.pct.toFixed(0)}%</text>
                          <text x="42" y="52" textAnchor="middle" fontSize="9" fill="currentColor" className="fill-muted-foreground">achieved</text>
                        </svg>
                      </div>
                      {/* Stats */}
                      <div className="flex-1 min-w-0 space-y-2">
                        <div>
                          <p className="font-semibold text-sm text-foreground truncate">{sv.name}</p>
                          <span className={`inline-flex items-center px-2 py-0.5 rounded-full text-xs font-medium mt-0.5 ${
                            sv.pct >= timeGonePct
                              ? "bg-emerald-100 text-emerald-700 dark:bg-emerald-900/40 dark:text-emerald-300"
                              : sv.pct >= 40
                              ? "bg-amber-100 text-amber-700 dark:bg-amber-900/40 dark:text-amber-300"
                              : "bg-red-100 text-red-700 dark:bg-red-900/40 dark:text-red-300"
                          }`}>
                            {sv.pct >= timeGonePct ? "On Pace" : sv.pct >= 40 ? "Below Pace" : "Critical"}
                          </span>
                        </div>
                        <div className="space-y-1 text-xs">
                          <div className="flex justify-between">
                            <span className="text-muted-foreground">Target</span>
                            <span className="font-medium text-foreground">AED {fmt(sv.target)}</span>
                          </div>
                          <div className="flex justify-between">
                            <span className="text-muted-foreground">MTD Sales</span>
                            <span className="font-medium text-blue-600 dark:text-blue-400">AED {fmt(sv.mtd)}</span>
                          </div>
                          <div className="flex justify-between">
                            <span className="text-muted-foreground">Balance</span>
                            <span className="font-medium text-amber-600">AED {fmt(balance)}</span>
                          </div>
                        </div>
                        {/* Mini progress track */}
                        <div className="space-y-0.5">
                          <div className="h-1.5 bg-muted rounded-full overflow-hidden">
                            <div className={`h-full rounded-full transition-all ${pctBg(sv.pct)}`} style={{ width: `${Math.min(sv.pct, 100)}%` }} />
                          </div>
                          <div className="flex justify-between text-[10px] text-muted-foreground">
                            <span>0%</span><span>{timeGonePct}% pace</span><span>100%</span>
                          </div>
                        </div>
                      </div>
                    </div>
                  );
                })}
              </div>
            </div>

            {/* ── Detail table ─────────────────────────────────────────────── */}
            <div className="bg-card border border-border rounded-xl overflow-hidden">
              <div className="px-5 py-4 border-b border-border flex items-center justify-between">
                <h2 className="text-sm font-semibold text-foreground">Performance Summary Table</h2>
                <span className="text-xs text-muted-foreground">Balance to close: <span className="font-semibold text-amber-600">AED {fmt(totalBalance)}</span></span>
              </div>
              <div className="overflow-x-auto">
                <table className="w-full text-sm">
                  <thead>
                    <tr className="bg-muted/50">
                      <th className="text-left px-5 py-3 font-medium text-muted-foreground">Supervisor</th>
                      <th className="text-right px-5 py-3 font-medium text-muted-foreground">Target</th>
                      <th className="text-right px-5 py-3 font-medium text-muted-foreground">MTD Sales</th>
                      <th className="text-right px-5 py-3 font-medium text-muted-foreground">Balance</th>
                      <th className="text-right px-4 py-3 font-medium text-muted-foreground">% Done</th>
                      <th className="px-5 py-3 font-medium text-muted-foreground w-36">Progress</th>
                    </tr>
                  </thead>
                  <tbody>
                    {svSorted.map((sv, i) => (
                      <tr key={sv.name} className={i % 2 === 0 ? "bg-card" : "bg-muted/20"}>
                        <td className="px-5 py-3 font-medium text-foreground">
                          <div className="flex items-center gap-2">
                            <span className={`w-2 h-2 rounded-full shrink-0 ${pctBg(sv.pct)}`} />
                            {sv.name}
                          </div>
                        </td>
                        <td className="px-5 py-3 text-right tabular-nums">AED {fmtFull(sv.target)}</td>
                        <td className="px-5 py-3 text-right tabular-nums text-blue-600 dark:text-blue-400 font-medium">AED {fmtFull(sv.mtd)}</td>
                        <td className="px-5 py-3 text-right tabular-nums text-amber-600">AED {fmtFull(sv.target - sv.mtd)}</td>
                        <td className={`px-4 py-3 text-right font-bold tabular-nums ${pctColor(sv.pct)}`}>{sv.pct.toFixed(1)}%</td>
                        <td className="px-5 py-3">
                          <div className="flex items-center gap-2">
                            <div className="flex-1 h-2 bg-muted rounded-full overflow-hidden">
                              <div className={`h-full rounded-full ${pctBg(sv.pct)}`} style={{ width: `${Math.min(sv.pct,100)}%` }} />
                            </div>
                            <span className="text-[10px] text-muted-foreground w-6 text-right">{Math.round(sv.pct)}%</span>
                          </div>
                        </td>
                      </tr>
                    ))}
                  </tbody>
                  <tfoot className="border-t-2 border-border">
                    <tr className="bg-muted/50 font-semibold">
                      <td className="px-5 py-3">Grand Total</td>
                      <td className="px-5 py-3 text-right tabular-nums">AED {fmtFull(supervisorData.reduce((s,d) => s+d.target,0))}</td>
                      <td className="px-5 py-3 text-right tabular-nums text-blue-600 dark:text-blue-400">AED {fmtFull(supervisorData.reduce((s,d) => s+d.mtd,0))}</td>
                      <td className="px-5 py-3 text-right tabular-nums text-amber-600">AED {fmtFull(totalBalance)}</td>
                      <td className={`px-4 py-3 text-right font-bold ${pctColor(overallKPIs.achievementPct)}`}>{overallKPIs.achievementPct.toFixed(1)}%</td>
                      <td />
                    </tr>
                  </tfoot>
                </table>
              </div>
            </div>

            {salesExecData.length > 0 && (
              <div className="bg-card border border-border rounded-xl overflow-hidden">
                <div className="px-5 py-4 border-b border-border flex items-center justify-between flex-wrap gap-3">
                  <h2 className="text-sm font-semibold text-foreground">Sales Executive Drill-Down</h2>
                  <div className="flex gap-2 flex-wrap">
                    {["All", ...supervisors].map(s => (
                      <button key={s} onClick={() => setExecFilter(s)}
                        className={`px-3 py-1 rounded-md text-xs font-medium transition-colors ${execFilter === s ? "bg-primary text-primary-foreground" : "bg-muted text-muted-foreground hover:text-foreground"}`}>
                        {s}
                      </button>
                    ))}
                  </div>
                </div>
                <div className="overflow-x-auto">
                  <table className="w-full text-sm">
                    <thead>
                      <tr className="bg-muted/50">
                        <th className="text-left px-5 py-3 font-medium text-muted-foreground">Sales Executive</th>
                        <th className="text-left px-5 py-3 font-medium text-muted-foreground">Supervisor</th>
                        <th className="text-right px-5 py-3 font-medium text-muted-foreground">Target</th>
                        <th className="text-right px-5 py-3 font-medium text-muted-foreground">MTD Sales</th>
                        <th className="text-right px-5 py-3 font-medium text-muted-foreground">% Achieved</th>
                      </tr>
                    </thead>
                    <tbody>
                      {[...filteredExecs].sort((a,b) => b.pct - a.pct).map((ex, i) => (
                        <tr key={i} className={i % 2 === 0 ? "bg-card" : "bg-muted/20"}>
                          <td className="px-5 py-3 font-medium text-foreground">{ex.name}</td>
                          <td className="px-5 py-3 text-muted-foreground">{ex.supervisor}</td>
                          <td className="px-5 py-3 text-right tabular-nums">AED {fmtFull(ex.target)}</td>
                          <td className={`px-5 py-3 text-right tabular-nums font-medium ${ex.mtd < 0 ? "text-red-600" : ""}`}>AED {fmtFull(ex.mtd)}</td>
                          <td className={`px-5 py-3 text-right font-bold ${pctColor(ex.pct)}`}>{ex.pct.toFixed(1)}%</td>
                        </tr>
                      ))}
                    </tbody>
                  </table>
                </div>
              </div>
            )}
          </>
          );
        })()}

        {/* ════════════════════════════════════ BRAND PERFORMANCE ══ */}
        {activeTab === "brands" && (
          <>
            <div className="grid grid-cols-2 sm:grid-cols-4 gap-4">
              <KpiCard label="Total Brands"    value={`${brandData.length}`}       sub="across all suppliers" />
              <KpiCard label="With Target"     value={`${brandsWithTarget.length}`} sub="have monthly targets" />
              <KpiCard label="On Track (≥70%)" value={`${brandsOnTrack}`}           sub={`of ${brandsWithTarget.length} targeted`} accent="text-emerald-600 dark:text-emerald-400" />
              <KpiCard label="Behind (<50%)"   value={`${brandsBehind}`}            sub={`${brandsOverTarget} brands over 100%`}   accent="text-red-600 dark:text-red-400" />
            </div>

            <div className="grid grid-cols-1 lg:grid-cols-2 gap-4">
              <div className="bg-card border border-border rounded-xl p-4">
                <h2 className="text-sm font-semibold text-foreground mb-1">Top 15 Brands by MTD Sales</h2>
                <p className="text-xs text-muted-foreground mb-3">Brands with targets · sorted by AED MTD</p>
                <ResponsiveContainer width="100%" height={340}>
                  <BarChart data={chartBrands} layout="vertical" barSize={14}>
                    <CartesianGrid strokeDasharray="3 3" stroke="hsl(214 32% 88%)" horizontal={false} />
                    <XAxis type="number" tickFormatter={fmt} tick={{ fontSize: 10 }} tickLine={false} axisLine={false} />
                    <YAxis type="category" dataKey="brand" tick={{ fontSize: 10 }} tickLine={false} axisLine={false} width={90} />
                    <Tooltip content={<CustomTooltip />} />
                    <Legend wrapperStyle={{ fontSize: 12 }} />
                    <Bar dataKey="target" name="Target"    fill={COLORS.slate} />
                    <Bar dataKey="mtd"    name="MTD Sales" fill={COLORS.blue} radius={[0,3,3,0]} />
                  </BarChart>
                </ResponsiveContainer>
              </div>

              <div className="bg-card border border-border rounded-xl p-4">
                <h2 className="text-sm font-semibold text-foreground mb-1">Achievement % — Top 30 Brands</h2>
                <p className="text-xs text-muted-foreground mb-3">Capped at 200% · color-coded by status</p>
                <ResponsiveContainer width="100%" height={340}>
                  <BarChart data={achievementBrands} layout="vertical" barSize={9}>
                    <CartesianGrid strokeDasharray="3 3" stroke="hsl(214 32% 88%)" horizontal={false} />
                    <XAxis type="number" unit="%" tick={{ fontSize: 10 }} tickLine={false} axisLine={false} domain={[0,200]} />
                    <YAxis type="category" dataKey="brand" tick={{ fontSize: 9 }} tickLine={false} axisLine={false} width={90} />
                    <Tooltip formatter={(val: number) => [`${val.toFixed(1)}%`, "% Achieved"]} />
                    <Bar dataKey="pct" name="% Achieved" radius={[0,3,3,0]}>
                      {achievementBrands.map(e => <Cell key={e.brand} fill={pctBarColor(e.pct ?? 0)} />)}
                    </Bar>
                  </BarChart>
                </ResponsiveContainer>
              </div>
            </div>

            {/* Full table with search/filter */}
            <div className="bg-card border border-border rounded-xl overflow-hidden">
              <div className="px-5 py-4 border-b border-border">
                <div className="flex flex-col sm:flex-row gap-3 items-start sm:items-center justify-between">
                  <div>
                    <h2 className="text-sm font-semibold text-foreground">All Brands — Complete Detail</h2>
                    <p className="text-xs text-muted-foreground mt-0.5">Showing {filteredBrands.length} of {brandData.length} brands</p>
                  </div>
                  <div className="flex flex-wrap gap-2 items-center">
                    <input type="text" placeholder="Search brand or supplier…" value={brandSearch}
                      onChange={e => { setBrandSearch(e.target.value); setBrandPage(0); }}
                      className="px-3 py-1.5 rounded-md border border-border bg-background text-sm w-52 focus:outline-none focus:ring-1 focus:ring-primary" />
                    <select value={brandSupplier} onChange={e => { setBrandSupplier(e.target.value); setBrandPage(0); }}
                      className="px-3 py-1.5 rounded-md border border-border bg-background text-sm focus:outline-none focus:ring-1 focus:ring-primary">
                      {allSuppliers.map(s => <option key={s} value={s}>{s}</option>)}
                    </select>
                    <select value={brandFilter} onChange={e => { setBrandFilter(e.target.value as typeof brandFilter); setBrandPage(0); }}
                      className="px-3 py-1.5 rounded-md border border-border bg-background text-sm focus:outline-none focus:ring-1 focus:ring-primary">
                      <option value="all">All brands</option>
                      <option value="targeted">With target only</option>
                      <option value="above">On track (≥70%)</option>
                      <option value="below">Behind (&lt;50%)</option>
                    </select>
                    <select value={brandSort} onChange={e => { setBrandSort(e.target.value as BrandSort); setBrandPage(0); }}
                      className="px-3 py-1.5 rounded-md border border-border bg-background text-sm focus:outline-none focus:ring-1 focus:ring-primary">
                      <option value="mtd">Sort: MTD Sales</option>
                      <option value="target">Sort: Target</option>
                      <option value="pct">Sort: % Achieved</option>
                      <option value="brand">Sort: Brand A–Z</option>
                    </select>
                  </div>
                </div>
              </div>
              <div className="overflow-x-auto">
                <table className="w-full text-sm">
                  <thead>
                    <tr className="bg-muted/50">
                      <th className="text-left px-4 py-3 font-medium text-muted-foreground">Brand</th>
                      <th className="text-left px-4 py-3 font-medium text-muted-foreground">Supplier</th>
                      <th className="text-right px-4 py-3 font-medium text-muted-foreground">Target</th>
                      <th className="text-right px-4 py-3 font-medium text-muted-foreground">MTD Sales</th>
                      <th className="text-right px-4 py-3 font-medium text-muted-foreground">% Achieved</th>
                      <th className="px-4 py-3 font-medium text-muted-foreground w-28">Progress</th>
                    </tr>
                  </thead>
                  <tbody>
                    {pagedBrands.map((br, i) => (
                      <tr key={`${br.supplier}-${br.brand}`} className={i % 2 === 0 ? "bg-card" : "bg-muted/20"}>
                        <td className="px-4 py-2.5 font-medium text-foreground">{br.brand}</td>
                        <td className="px-4 py-2.5 text-muted-foreground text-xs">{br.supplier}</td>
                        <td className="px-4 py-2.5 text-right text-xs">{br.target > 0 ? `AED ${fmtFull(br.target)}` : "—"}</td>
                        <td className={`px-4 py-2.5 text-right font-medium text-xs ${br.mtd < 0 ? "text-red-600" : ""}`}>AED {fmtFull(br.mtd)}</td>
                        <td className={`px-4 py-2.5 text-right font-bold text-xs ${br.pct !== null ? pctColor(br.pct) : "text-muted-foreground"}`}>
                          {br.pct !== null && br.target > 0 ? `${br.pct.toFixed(1)}%` : "—"}
                        </td>
                        <td className="px-4 py-2.5">
                          {br.pct !== null && br.target > 0 && br.pct >= 0 && (
                            <div className="h-2 bg-muted rounded-full overflow-hidden">
                              <div className="h-full rounded-full" style={{ width: `${Math.min(br.pct,100)}%`, backgroundColor: pctBarColor(br.pct) }} />
                            </div>
                          )}
                        </td>
                      </tr>
                    ))}
                    {pagedBrands.length === 0 && (
                      <tr><td colSpan={6} className="px-5 py-8 text-center text-muted-foreground text-sm">No brands match your filters.</td></tr>
                    )}
                  </tbody>
                </table>
              </div>
              {totalBrandPages > 1 && (
                <div className="px-5 py-3 border-t border-border flex items-center justify-between">
                  <span className="text-xs text-muted-foreground">Page {brandPage + 1} of {totalBrandPages} · {filteredBrands.length} brands</span>
                  <div className="flex gap-2">
                    <button onClick={() => setBrandPage(p => Math.max(0,p-1))} disabled={brandPage === 0}
                      className="px-3 py-1 rounded-md text-xs font-medium bg-muted text-muted-foreground disabled:opacity-40">← Prev</button>
                    <button onClick={() => setBrandPage(p => Math.min(totalBrandPages-1,p+1))} disabled={brandPage >= totalBrandPages-1}
                      className="px-3 py-1 rounded-md text-xs font-medium bg-muted text-muted-foreground disabled:opacity-40">Next →</button>
                  </div>
                </div>
              )}
            </div>
          </>
        )}

        {/* ════════════════════════════════════════ KEY ACCOUNTS ══ */}
        {activeTab === "accounts" && (
          <>
            {keyAccountsData.length === 0 ? (
              <div className="bg-amber-50 dark:bg-amber-950/30 border border-amber-200 dark:border-amber-800 rounded-xl p-6 text-center space-y-3">
                <p className="text-amber-700 dark:text-amber-400 font-semibold text-sm">No Key Accounts data found in this file.</p>
                <p className="text-amber-600 dark:text-amber-500 text-xs">
                  The parser looked for sheets named: KEY ACCOUNT, KA SUMMARY, KA, ACCOUNTS, MODERN TRADE, etc.
                </p>
                <p className="text-xs text-muted-foreground">
                  Sheets found in your file: <strong>{d.sheetNames.join(" · ")}</strong>
                </p>
                <p className="text-xs text-muted-foreground">
                  Please share the exact sheet name that contains Key Accounts data so the parser can be updated.
                </p>
              </div>
            ) : (
              <>
            <div className="grid grid-cols-2 sm:grid-cols-4 gap-4">
              <KpiCard label="Total KA Target" value={`AED ${fmt(keyAccountsData.reduce((s,d) => s+d.target,0))}`} sub={reportDate.replace(/\s+\d+,?/, "")} />
              <KpiCard label="Total KA MTD"    value={`AED ${fmt(keyAccountsData.reduce((s,d) => s+d.mtd,0))}`}    sub={reportDate} accent="text-blue-600 dark:text-blue-400" />
              <KpiCard label="Best Performer"  value={[...keyAccountsData].sort((a,b) => b.pct-a.pct)[0]?.manager ?? "—"} sub={`${[...keyAccountsData].sort((a,b) => b.pct-a.pct)[0]?.pct.toFixed(1)}% achieved`} accent="text-emerald-600 dark:text-emerald-400" />
              <KpiCard label="Needs Attention" value={[...keyAccountsData].sort((a,b) => a.pct-b.pct)[0]?.manager ?? "—"} sub={`${[...keyAccountsData].sort((a,b) => a.pct-b.pct)[0]?.pct.toFixed(1)}% achieved`} accent="text-red-600 dark:text-red-400" />
            </div>

            <div className="grid grid-cols-1 lg:grid-cols-2 gap-4">
              <div className="bg-card border border-border rounded-xl p-4">
                <h2 className="text-sm font-semibold text-foreground mb-3">Target vs MTD by Account Group</h2>
                <ResponsiveContainer width="100%" height={260}>
                  <BarChart data={keyAccountsData} barSize={18}>
                    <CartesianGrid strokeDasharray="3 3" stroke="hsl(214 32% 88%)" vertical={false} />
                    <XAxis dataKey="manager" tick={{ fontSize: 11 }} tickLine={false} axisLine={false} />
                    <YAxis tickFormatter={fmt} tick={{ fontSize: 11 }} tickLine={false} axisLine={false} width={52} />
                    <Tooltip content={<CustomTooltip />} />
                    <Legend wrapperStyle={{ fontSize: 12 }} />
                    <Bar dataKey="target" name="Target"    fill={COLORS.slate} radius={[3,3,0,0]} />
                    <Bar dataKey="mtd"    name="MTD Sales" fill={COLORS.blue}  radius={[3,3,0,0]} />
                  </BarChart>
                </ResponsiveContainer>
              </div>

              <div className="bg-card border border-border rounded-xl p-4">
                <h2 className="text-sm font-semibold text-foreground mb-3">Achievement % by Key Account</h2>
                <ResponsiveContainer width="100%" height={260}>
                  <RadialBarChart
                    data={[...keyAccountsData].sort((a,b) => b.pct-a.pct).map(d => ({
                      ...d, fill: d.pct >= 70 ? COLORS.green : d.pct >= 50 ? COLORS.blue : d.pct >= 35 ? COLORS.amber : COLORS.red
                    }))}
                    cx="50%" cy="50%" innerRadius={30} outerRadius={100} startAngle={180} endAngle={0} barSize={14}
                  >
                    <RadialBar dataKey="pct" label={{ position: "insideStart", fill: "#fff", fontSize: 10 }} />
                    <Legend formatter={(_v, e: any) => e.payload.manager} wrapperStyle={{ fontSize: 11 }} />
                    <Tooltip formatter={(val: number, _n: string, e: any) => [`${val.toFixed(1)}%`, e.payload.manager]} />
                  </RadialBarChart>
                </ResponsiveContainer>
              </div>
            </div>

            <div className="bg-card border border-border rounded-xl overflow-hidden">
              <div className="px-5 py-4 border-b border-border">
                <h2 className="text-sm font-semibold text-foreground">Key Accounts Detail</h2>
              </div>
              <div className="overflow-x-auto">
                <table className="w-full text-sm">
                  <thead>
                    <tr className="bg-muted/50">
                      <th className="text-left px-5 py-3 font-medium text-muted-foreground">Manager</th>
                      <th className="text-left px-5 py-3 font-medium text-muted-foreground">Customer Group</th>
                      <th className="text-right px-5 py-3 font-medium text-muted-foreground">Target</th>
                      <th className="text-right px-5 py-3 font-medium text-muted-foreground">MTD Sales</th>
                      <th className="text-right px-5 py-3 font-medium text-muted-foreground">Balance</th>
                      <th className="text-right px-5 py-3 font-medium text-muted-foreground">% Achieved</th>
                    </tr>
                  </thead>
                  <tbody>
                    {[...keyAccountsData].sort((a,b) => b.pct-a.pct).map((ka, i) => (
                      <tr key={ka.manager} className={i % 2 === 0 ? "bg-card" : "bg-muted/20"}>
                        <td className="px-5 py-3 font-medium text-foreground">{ka.manager}</td>
                        <td className="px-5 py-3 text-muted-foreground text-xs">{ka.group}</td>
                        <td className="px-5 py-3 text-right">AED {fmtFull(ka.target)}</td>
                        <td className="px-5 py-3 text-right">AED {fmtFull(ka.mtd)}</td>
                        <td className="px-5 py-3 text-right text-amber-600">AED {fmtFull(ka.target - ka.mtd)}</td>
                        <td className={`px-5 py-3 text-right font-bold ${pctColor(ka.pct)}`}>{ka.pct.toFixed(1)}%</td>
                      </tr>
                    ))}
                  </tbody>
                  <tfoot className="border-t border-border">
                    <tr className="bg-muted/50 font-semibold">
                      <td className="px-5 py-3" colSpan={2}>Total</td>
                      <td className="px-5 py-3 text-right">AED {fmtFull(keyAccountsData.reduce((s,d) => s+d.target,0))}</td>
                      <td className="px-5 py-3 text-right text-blue-600">AED {fmtFull(keyAccountsData.reduce((s,d) => s+d.mtd,0))}</td>
                      <td className="px-5 py-3 text-right text-amber-600">AED {fmtFull(keyAccountsData.reduce((s,d) => s+(d.target-d.mtd),0))}</td>
                      <td className={`px-5 py-3 text-right font-bold ${pctColor(keyAccountsData.reduce((s,d) => s+d.mtd,0) / keyAccountsData.reduce((s,d) => s+d.target,0) * 100)}`}>
                        {(keyAccountsData.reduce((s,d) => s+d.mtd,0) / keyAccountsData.reduce((s,d) => s+d.target,0) * 100).toFixed(1)}%
                      </td>
                    </tr>
                  </tfoot>
                </table>
              </div>
            </div>
              </>
            )}
          </>
        )}

        {/* ════════════════════════════════════════ DAILY RUN RATE ══ */}
        {activeTab === "drr" && (
          <>
            {/* Overall DRR KPIs */}
            <div className="grid grid-cols-2 sm:grid-cols-4 gap-4">
              <KpiCard label="Actual Daily Rate"   value={`AED ${fmt(overallDailyActual)}`}  sub={`avg over ${daysGone} days`} />
              <KpiCard label="Required Daily Rate"  value={`AED ${fmt(overallRequiredDaily)}`} sub={`to hit target in ${daysRemaining} days`} accent={overallDailyActual >= overallRequiredDaily ? "text-emerald-600 dark:text-emerald-400" : "text-red-600 dark:text-red-400"} />
              <KpiCard label="Projected Month-End"  value={`AED ${fmt(overallProjected)}`}    sub={`${overallProjectedPct.toFixed(1)}% of target`} accent={pctColor(overallProjectedPct)} />
              <KpiCard
                label="Run Rate Gap"
                value={`${overallDailyActual >= overallRequiredDaily ? "+" : ""}AED ${fmt(overallDailyActual - overallRequiredDaily)}/day`}
                sub={overallDailyActual >= overallRequiredDaily ? "Ahead of required pace" : "Need to accelerate"}
                accent={overallDailyActual >= overallRequiredDaily ? "text-emerald-600 dark:text-emerald-400" : "text-red-600 dark:text-red-400"}
              />
            </div>

            {/* Projected vs Target chart */}
            <div className="bg-card border border-border rounded-xl p-4">
              <h2 className="text-sm font-semibold text-foreground mb-1">Projected Month-End vs Target by Supervisor</h2>
              <p className="text-xs text-muted-foreground mb-3">Based on current daily run rate × {daysTotal} days</p>
              <ResponsiveContainer width="100%" height={260}>
                <BarChart data={[...drrRows].sort((a,b) => b.projectedPct - a.projectedPct)} barSize={14} barGap={2}>
                  <CartesianGrid strokeDasharray="3 3" stroke="hsl(214 32% 88%)" vertical={false} />
                  <XAxis dataKey="name" tick={{ fontSize: 11 }} tickLine={false} axisLine={false} />
                  <YAxis tickFormatter={fmt} tick={{ fontSize: 11 }} tickLine={false} axisLine={false} width={52} />
                  <Tooltip content={<CustomTooltip />} />
                  <Legend wrapperStyle={{ fontSize: 12 }} />
                  <Bar dataKey="target"    name="Target"         fill={COLORS.slate} radius={[3,3,0,0]} />
                  <Bar dataKey="projected" name="Projected EOM"  radius={[3,3,0,0]}>
                    {[...drrRows].sort((a,b) => b.projectedPct - a.projectedPct).map(e => (
                      <Cell key={e.name} fill={e.projectedPct >= 100 ? COLORS.green : e.projectedPct >= 85 ? COLORS.blue : e.projectedPct >= 65 ? COLORS.amber : COLORS.red} />
                    ))}
                  </Bar>
                </BarChart>
              </ResponsiveContainer>
            </div>

            {/* Actual vs Required daily rate */}
            <div className="bg-card border border-border rounded-xl p-4">
              <h2 className="text-sm font-semibold text-foreground mb-1">Actual Daily Rate vs Required Daily Rate</h2>
              <p className="text-xs text-muted-foreground mb-3">Required = (Target − MTD) ÷ days remaining</p>
              <ResponsiveContainer width="100%" height={240}>
                <BarChart data={[...drrRows].sort((a,b) => b.dailyActual - a.dailyActual)} barSize={14} barGap={2}>
                  <CartesianGrid strokeDasharray="3 3" stroke="hsl(214 32% 88%)" vertical={false} />
                  <XAxis dataKey="name" tick={{ fontSize: 11 }} tickLine={false} axisLine={false} />
                  <YAxis tickFormatter={fmt} tick={{ fontSize: 11 }} tickLine={false} axisLine={false} width={52} />
                  <Tooltip content={<CustomTooltip />} />
                  <Legend wrapperStyle={{ fontSize: 12 }} />
                  <Bar dataKey="dailyActual"   name="Actual Daily Rate"   fill={COLORS.blue}  radius={[3,3,0,0]} />
                  <Bar dataKey="requiredDaily" name="Required Daily Rate" fill={COLORS.amber} radius={[3,3,0,0]} />
                </BarChart>
              </ResponsiveContainer>
            </div>

            {/* DRR detail table */}
            <div className="bg-card border border-border rounded-xl overflow-hidden">
              <div className="px-5 py-4 border-b border-border">
                <h2 className="text-sm font-semibold text-foreground">Daily Run Rate Detail by Supervisor</h2>
                <p className="text-xs text-muted-foreground mt-0.5">Days gone: {daysGone} · Days remaining: {daysRemaining} · Total: {daysTotal}</p>
              </div>
              <div className="overflow-x-auto">
                <table className="w-full text-sm">
                  <thead>
                    <tr className="bg-muted/50">
                      <th className="text-left px-4 py-3 font-medium text-muted-foreground">Supervisor</th>
                      <th className="text-right px-4 py-3 font-medium text-muted-foreground">MTD Sales</th>
                      <th className="text-right px-4 py-3 font-medium text-muted-foreground">Actual Daily Rate</th>
                      <th className="text-right px-4 py-3 font-medium text-muted-foreground">Required Daily Rate</th>
                      <th className="text-right px-4 py-3 font-medium text-muted-foreground">Rate Gap / Day</th>
                      <th className="text-right px-4 py-3 font-medium text-muted-foreground">Projected EOM</th>
                      <th className="text-right px-4 py-3 font-medium text-muted-foreground">Proj. %</th>
                      <th className="px-4 py-3 font-medium text-muted-foreground">Status</th>
                    </tr>
                  </thead>
                  <tbody>
                    {[...drrRows].sort((a,b) => b.projectedPct - a.projectedPct).map((row, i) => (
                      <tr key={row.name} className={i % 2 === 0 ? "bg-card" : "bg-muted/20"}>
                        <td className="px-4 py-3 font-medium text-foreground">{row.name}</td>
                        <td className="px-4 py-3 text-right">AED {fmtFull(row.mtd)}</td>
                        <td className="px-4 py-3 text-right font-medium text-blue-600 dark:text-blue-400">AED {fmtFull(row.dailyActual)}</td>
                        <td className="px-4 py-3 text-right text-muted-foreground">AED {fmtFull(row.requiredDaily)}</td>
                        <td className={`px-4 py-3 text-right font-medium ${row.gapVsRequired >= 0 ? "text-emerald-600 dark:text-emerald-400" : "text-red-600 dark:text-red-400"}`}>
                          {row.gapVsRequired >= 0 ? "+" : ""}AED {fmtFull(row.gapVsRequired)}
                        </td>
                        <td className="px-4 py-3 text-right">AED {fmtFull(row.projected)}</td>
                        <td className={`px-4 py-3 text-right font-bold ${pctColor(row.projectedPct)}`}>{row.projectedPct.toFixed(1)}%</td>
                        <td className="px-4 py-3"><StatusBadge status={row.status} /></td>
                      </tr>
                    ))}
                  </tbody>
                  <tfoot className="border-t border-border">
                    <tr className="bg-muted/50 font-semibold">
                      <td className="px-4 py-3">Total</td>
                      <td className="px-4 py-3 text-right text-blue-600">AED {fmtFull(overallKPIs.totalMTD)}</td>
                      <td className="px-4 py-3 text-right text-blue-600">AED {fmtFull(Math.round(overallDailyActual))}</td>
                      <td className="px-4 py-3 text-right text-muted-foreground">AED {fmtFull(Math.round(overallRequiredDaily))}</td>
                      <td className={`px-4 py-3 text-right ${overallDailyActual >= overallRequiredDaily ? "text-emerald-600" : "text-red-600"}`}>
                        {overallDailyActual >= overallRequiredDaily ? "+" : ""}AED {fmtFull(Math.round(overallDailyActual - overallRequiredDaily))}
                      </td>
                      <td className="px-4 py-3 text-right">AED {fmtFull(Math.round(overallProjected))}</td>
                      <td className={`px-4 py-3 text-right font-bold ${pctColor(overallProjectedPct)}`}>{overallProjectedPct.toFixed(1)}%</td>
                      <td className="px-4 py-3"><StatusBadge status={drrStatus(overallProjectedPct)} /></td>
                    </tr>
                  </tfoot>
                </table>
              </div>
            </div>

            {/* Projection legend */}
            <div className="bg-muted/40 border border-border rounded-xl p-4 text-xs text-muted-foreground grid grid-cols-2 sm:grid-cols-4 gap-3">
              <div className="flex items-center gap-2"><span className="w-3 h-3 rounded-full bg-emerald-500 shrink-0" /><span><strong className="text-foreground">Ahead</strong> — Projected ≥100% of target</span></div>
              <div className="flex items-center gap-2"><span className="w-3 h-3 rounded-full bg-blue-500 shrink-0" /><span><strong className="text-foreground">On Track</strong> — Projected 85–99%</span></div>
              <div className="flex items-center gap-2"><span className="w-3 h-3 rounded-full bg-amber-500 shrink-0" /><span><strong className="text-foreground">Behind</strong> — Projected 65–84%</span></div>
              <div className="flex items-center gap-2"><span className="w-3 h-3 rounded-full bg-red-500 shrink-0" /><span><strong className="text-foreground">Critical</strong> — Projected &lt;65%</span></div>
            </div>
          </>
        )}
      </main>

      <footer className="border-t border-border bg-card px-6 py-3 mt-8">
        <div className="max-w-[1400px] mx-auto flex items-center justify-between text-xs text-muted-foreground flex-wrap gap-2">
          <span>{reportDate} · Time Gone: {timeGonePct}% ({daysGone}/{daysTotal} days)</span>
          <span className="text-primary">Loaded from: {fileName}</span>
        </div>
      </footer>
    </div>
  );
}
