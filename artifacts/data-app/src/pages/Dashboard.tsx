import { useState, useMemo } from "react";
import {
  BarChart, Bar, XAxis, YAxis, CartesianGrid, Tooltip, Legend,
  ResponsiveContainer, RadialBarChart, RadialBar, Cell,
  ComposedChart, Line, PieChart, Pie
} from "recharts";
import {
  supervisorData,
  supervisorBrandSplit,
  keyAccountsData,
  brandData,
  salesExecData,
  overallKPIs,
  reportDate,
  timeGonePct,
  daysGone,
  daysTotal,
} from "@/data/salesData";

const COLORS = {
  blue:   "hsl(211 100% 47%)",
  purple: "hsl(250 100% 68%)",
  green:  "hsl(130 100% 28%)",
  red:    "hsl(0 91% 34%)",
  amber:  "hsl(38 92% 50%)",
  teal:   "hsl(174 72% 40%)",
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

interface TooltipProps {
  active?: boolean;
  payload?: Array<{ name: string; value: number; color: string }>;
  label?: string;
}

function CustomTooltip({ active, payload, label }: TooltipProps) {
  if (!active || !payload?.length) return null;
  return (
    <div className="bg-card border border-border rounded-lg px-3 py-2 text-sm shadow-lg">
      <p className="font-semibold text-foreground mb-1">{label}</p>
      {payload.map((p, i) => (
        <p key={i} style={{ color: p.color }}>
          {p.name}: {fmt(p.value)}
        </p>
      ))}
    </div>
  );
}

function KpiCard({ label, value, sub, accent }: {
  label: string; value: string; sub?: string; accent?: string;
}) {
  return (
    <div className="bg-card border border-border rounded-xl p-4 flex flex-col gap-1">
      <span className="text-xs font-medium text-muted-foreground uppercase tracking-wider">{label}</span>
      <span className={`text-2xl font-bold ${accent ?? "text-foreground"}`}>{value}</span>
      {sub && <span className="text-xs text-muted-foreground">{sub}</span>}
    </div>
  );
}

type Tab = "overview" | "supervisors" | "brands" | "accounts";
type BrandSort = "mtd" | "target" | "pct" | "brand";

export default function Dashboard() {
  const [activeTab, setActiveTab] = useState<Tab>("overview");
  const [execFilter, setExecFilter] = useState<string>("All");

  // Brand tab state
  const [brandSearch, setBrandSearch] = useState("");
  const [brandSupplier, setBrandSupplier] = useState("All");
  const [brandSort, setBrandSort] = useState<BrandSort>("mtd");
  const [brandFilter, setBrandFilter] = useState<"all" | "targeted" | "above" | "below">("all");
  const [brandPage, setBrandPage] = useState(0);
  const BRAND_PAGE_SIZE = 20;

  const supervisors = [...new Set(salesExecData.map(d => d.supervisor))];

  const allSuppliers = useMemo(() =>
    ["All", ...Array.from(new Set(brandData.map(b => b.supplier))).sort()],
    []
  );

  const filteredBrands = useMemo(() => {
    let result = [...brandData];
    if (brandSearch.trim()) {
      const q = brandSearch.toLowerCase();
      result = result.filter(b =>
        b.brand.toLowerCase().includes(q) || b.supplier.toLowerCase().includes(q)
      );
    }
    if (brandSupplier !== "All") {
      result = result.filter(b => b.supplier === brandSupplier);
    }
    if (brandFilter === "targeted") result = result.filter(b => b.target > 0);
    if (brandFilter === "above")    result = result.filter(b => b.pct !== null && b.pct >= 70);
    if (brandFilter === "below")    result = result.filter(b => b.pct !== null && b.pct < 50 && b.pct >= 0);

    result.sort((a, b) => {
      if (brandSort === "brand")  return a.brand.localeCompare(b.brand);
      if (brandSort === "target") return b.target - a.target;
      if (brandSort === "pct")    return (b.pct ?? -999) - (a.pct ?? -999);
      return b.mtd - a.mtd; // default: mtd
    });
    return result;
  }, [brandSearch, brandSupplier, brandSort, brandFilter]);

  const pagedBrands = filteredBrands.slice(brandPage * BRAND_PAGE_SIZE, (brandPage + 1) * BRAND_PAGE_SIZE);
  const totalPages = Math.ceil(filteredBrands.length / BRAND_PAGE_SIZE);

  // Top 15 by MTD for the chart (only positive MTD, with target)
  const chartBrands = useMemo(() =>
    [...brandData]
      .filter(b => b.target > 0 && b.mtd > 0)
      .sort((a, b) => b.mtd - a.mtd)
      .slice(0, 15),
    []
  );

  // Achievement scatter (brands with target + valid pct, capped at 200%)
  const achievementBrands = useMemo(() =>
    [...brandData]
      .filter(b => b.target > 0 && b.pct !== null && b.pct >= 0 && b.pct <= 200)
      .sort((a, b) => (b.pct ?? 0) - (a.pct ?? 0))
      .slice(0, 30),
    []
  );

  const filteredExecs = execFilter === "All"
    ? salesExecData
    : salesExecData.filter(d => d.supervisor === execFilter);

  const achievedMTD = overallKPIs.totalMTD;
  const tabs: { id: Tab; label: string }[] = [
    { id: "overview",    label: "Overview" },
    { id: "supervisors", label: "Supervisor Detail" },
    { id: "brands",      label: "Brand Performance" },
    { id: "accounts",    label: "Key Accounts" },
  ];

  // Brand summary stats
  const brandsWithTarget = brandData.filter(b => b.target > 0);
  const brandsOnTrack   = brandsWithTarget.filter(b => b.pct !== null && b.pct >= 70).length;
  const brandsBehind    = brandsWithTarget.filter(b => b.pct !== null && b.pct < 50 && b.pct >= 0).length;
  const brandsOverTarget = brandsWithTarget.filter(b => b.pct !== null && b.pct > 100).length;

  return (
    <div className="min-h-screen bg-background">
      {/* Header */}
      <header className="border-b border-border bg-card px-6 py-4">
        <div className="max-w-[1400px] mx-auto flex items-center justify-between">
          <div>
            <h1 className="text-xl font-bold text-foreground tracking-tight">Sales vs. Target Dashboard</h1>
            <p className="text-sm text-muted-foreground mt-0.5">Retail Performance · {reportDate}</p>
          </div>
          <div className="flex items-center gap-3">
            <div className="text-right">
              <p className="text-xs text-muted-foreground">Time Gone</p>
              <p className="text-sm font-semibold text-foreground">{timeGonePct}%</p>
            </div>
            <div className="h-8 w-8 rounded-full bg-primary/10 border border-primary/20 flex items-center justify-center">
              <span className="text-xs font-bold text-primary">{daysGone}/{daysTotal}</span>
            </div>
          </div>
        </div>
      </header>

      {/* Tabs */}
      <div className="border-b border-border bg-card">
        <div className="max-w-[1400px] mx-auto px-6 flex gap-1">
          {tabs.map(t => (
            <button
              key={t.id}
              onClick={() => setActiveTab(t.id)}
              className={`px-4 py-3 text-sm font-medium border-b-2 transition-colors ${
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

        {/* ─── OVERVIEW TAB ─── */}
        {activeTab === "overview" && (
          <>
            <div className="grid grid-cols-2 sm:grid-cols-4 gap-4">
              <KpiCard label="Total Target"  value={`AED ${fmt(overallKPIs.totalTarget)}`} sub="June 2026" />
              <KpiCard label="MTD Sales"     value={`AED ${fmt(achievedMTD)}`} sub={`as of ${reportDate}`} accent="text-blue-600 dark:text-blue-400" />
              <KpiCard label="% Achieved"    value={`${overallKPIs.achievementPct.toFixed(1)}%`} sub={`vs. ${timeGonePct}% time gone`} accent={pctColor(overallKPIs.achievementPct)} />
              <KpiCard label="Balance to Go" value={`AED ${fmt(overallKPIs.totalTarget - achievedMTD)}`} sub={`in ${daysTotal - daysGone} days remaining`} accent="text-amber-600 dark:text-amber-400" />
            </div>

            <div className="grid grid-cols-1 lg:grid-cols-3 gap-4">
              {/* Donut gauge */}
              <div className="bg-card border border-border rounded-xl p-4 flex flex-col items-center justify-center">
                <h2 className="text-sm font-semibold text-muted-foreground mb-2 self-start">Overall Achievement</h2>
                <div className="relative flex items-center justify-center" style={{ height: 180, width: "100%" }}>
                  <svg width="180" height="180" viewBox="0 0 180 180" className="absolute">
                    <circle cx="90" cy="90" r="70" fill="none" stroke="hsl(214 32% 88%)" strokeWidth="18" />
                    <circle
                      cx="90" cy="90" r="70" fill="none" stroke={COLORS.blue} strokeWidth="18"
                      strokeDasharray={`${2 * Math.PI * 70 * overallKPIs.achievementPct / 100} ${2 * Math.PI * 70}`}
                      strokeLinecap="round" transform="rotate(-90 90 90)"
                    />
                  </svg>
                  <div className="flex flex-col items-center justify-center z-10">
                    <span className="text-3xl font-bold text-foreground">{overallKPIs.achievementPct.toFixed(1)}%</span>
                    <span className="text-xs text-muted-foreground">achieved</span>
                  </div>
                </div>
                <div className="grid grid-cols-2 gap-3 w-full mt-2">
                  <div className="bg-muted rounded-lg p-2 text-center">
                    <p className="text-xs text-muted-foreground">MTD Sales</p>
                    <p className="text-sm font-bold text-foreground">AED {fmt(achievedMTD)}</p>
                  </div>
                  <div className="bg-muted rounded-lg p-2 text-center">
                    <p className="text-xs text-muted-foreground">Balance</p>
                    <p className="text-sm font-bold text-amber-600">AED {fmt(overallKPIs.totalTarget - achievedMTD)}</p>
                  </div>
                </div>
              </div>

              {/* Supervisor bar */}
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

            {/* Achievement % ranking */}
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

            {/* Brand split + Key Accounts */}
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
                        <span>MTD: AED {fmt(ka.mtd)}</span>
                        <span>Tgt: AED {fmt(ka.target)}</span>
                      </div>
                    </div>
                  ))}
                </div>
              </div>
            </div>
          </>
        )}

        {/* ─── SUPERVISOR DETAIL TAB ─── */}
        {activeTab === "supervisors" && (
          <>
            <div className="bg-card border border-border rounded-xl overflow-hidden">
              <div className="px-5 py-4 border-b border-border">
                <h2 className="text-sm font-semibold text-foreground">Supervisor Performance Summary</h2>
              </div>
              <div className="overflow-x-auto">
                <table className="w-full text-sm">
                  <thead>
                    <tr className="bg-muted/50">
                      <th className="text-left px-5 py-3 font-medium text-muted-foreground">Supervisor</th>
                      <th className="text-right px-5 py-3 font-medium text-muted-foreground">Target</th>
                      <th className="text-right px-5 py-3 font-medium text-muted-foreground">MTD Sales</th>
                      <th className="text-right px-5 py-3 font-medium text-muted-foreground">Balance</th>
                      <th className="text-right px-5 py-3 font-medium text-muted-foreground">% Achieved</th>
                      <th className="px-5 py-3 font-medium text-muted-foreground">Progress</th>
                    </tr>
                  </thead>
                  <tbody>
                    {[...supervisorData].sort((a,b) => b.pct - a.pct).map((sv, i) => (
                      <tr key={sv.name} className={i % 2 === 0 ? "bg-card" : "bg-muted/20"}>
                        <td className="px-5 py-3 font-medium text-foreground">{sv.name}</td>
                        <td className="px-5 py-3 text-right text-foreground">AED {fmtFull(sv.target)}</td>
                        <td className="px-5 py-3 text-right text-foreground">AED {fmtFull(sv.mtd)}</td>
                        <td className="px-5 py-3 text-right text-amber-600">AED {fmtFull(sv.target - sv.mtd)}</td>
                        <td className={`px-5 py-3 text-right font-bold ${pctColor(sv.pct)}`}>{sv.pct.toFixed(1)}%</td>
                        <td className="px-5 py-3">
                          <div className="h-2 bg-muted rounded-full overflow-hidden w-24">
                            <div className={`h-full rounded-full ${pctBg(sv.pct)}`} style={{ width: `${Math.min(sv.pct,100)}%` }} />
                          </div>
                        </td>
                      </tr>
                    ))}
                  </tbody>
                  <tfoot className="border-t border-border">
                    <tr className="bg-muted/50 font-semibold">
                      <td className="px-5 py-3 text-foreground">Total</td>
                      <td className="px-5 py-3 text-right">AED {fmtFull(supervisorData.reduce((s,d) => s+d.target,0))}</td>
                      <td className="px-5 py-3 text-right text-blue-600">AED {fmtFull(supervisorData.reduce((s,d) => s+d.mtd,0))}</td>
                      <td className="px-5 py-3 text-right text-amber-600">AED {fmtFull(supervisorData.reduce((s,d) => s+(d.target-d.mtd),0))}</td>
                      <td className={`px-5 py-3 text-right font-bold ${pctColor(overallKPIs.achievementPct)}`}>{overallKPIs.achievementPct.toFixed(1)}%</td>
                      <td />
                    </tr>
                  </tfoot>
                </table>
              </div>
            </div>

            <div className="bg-card border border-border rounded-xl p-5">
              <h2 className="text-sm font-semibold text-foreground mb-4">Achievement % vs Time Gone ({timeGonePct}%)</h2>
              <ResponsiveContainer width="100%" height={260}>
                <ComposedChart data={[...supervisorData].sort((a,b) => b.pct - a.pct)}>
                  <CartesianGrid strokeDasharray="3 3" stroke="hsl(214 32% 88%)" vertical={false} />
                  <XAxis dataKey="name" tick={{ fontSize: 11 }} tickLine={false} axisLine={false} />
                  <YAxis tick={{ fontSize: 11 }} tickLine={false} axisLine={false} unit="%" domain={[0,100]} />
                  <Tooltip content={<CustomTooltip />} />
                  <Legend wrapperStyle={{ fontSize: 12 }} />
                  <Bar dataKey="pct" name="% Achieved" radius={[4,4,0,0]} barSize={28}>
                    {[...supervisorData].sort((a,b) => b.pct-a.pct).map(entry => (
                      <Cell key={entry.name} fill={entry.pct >= timeGonePct ? COLORS.green : entry.pct >= 40 ? COLORS.amber : COLORS.red} />
                    ))}
                  </Bar>
                  <Line type="monotone" dataKey={() => timeGonePct} name="Time Gone %" stroke={COLORS.red} strokeWidth={2} strokeDasharray="6 3" dot={false} />
                </ComposedChart>
              </ResponsiveContainer>
              <p className="text-xs text-muted-foreground mt-2">Green = on/above pace · Amber = below pace · Red = significantly behind</p>
            </div>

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
                        <td className="px-5 py-3 text-right">AED {fmtFull(ex.target)}</td>
                        <td className={`px-5 py-3 text-right font-medium ${ex.mtd < 0 ? "text-red-600" : "text-foreground"}`}>AED {fmtFull(ex.mtd)}</td>
                        <td className={`px-5 py-3 text-right font-bold ${pctColor(ex.pct)}`}>{ex.pct.toFixed(1)}%</td>
                      </tr>
                    ))}
                  </tbody>
                </table>
              </div>
            </div>
          </>
        )}

        {/* ─── BRAND PERFORMANCE TAB ─── */}
        {activeTab === "brands" && (
          <>
            {/* Brand KPI cards */}
            <div className="grid grid-cols-2 sm:grid-cols-4 gap-4">
              <KpiCard label="Total Brands" value={`${brandData.length}`} sub="across all suppliers" />
              <KpiCard label="With Target" value={`${brandsWithTarget.length}`} sub="have monthly targets" accent="text-foreground" />
              <KpiCard label="On Track (≥70%)" value={`${brandsOnTrack}`} sub={`of ${brandsWithTarget.length} targeted brands`} accent="text-emerald-600 dark:text-emerald-400" />
              <KpiCard label="Behind (<50%)" value={`${brandsBehind}`} sub={`${brandsOverTarget} brands over 100%`} accent="text-red-600 dark:text-red-400" />
            </div>

            {/* Charts */}
            <div className="grid grid-cols-1 lg:grid-cols-2 gap-4">
              {/* Top 15 by MTD */}
              <div className="bg-card border border-border rounded-xl p-4">
                <h2 className="text-sm font-semibold text-foreground mb-1">Top 15 Brands by MTD Sales</h2>
                <p className="text-xs text-muted-foreground mb-3">Brands with target, sorted by MTD AED</p>
                <ResponsiveContainer width="100%" height={340}>
                  <BarChart data={chartBrands} layout="vertical" barSize={14}>
                    <CartesianGrid strokeDasharray="3 3" stroke="hsl(214 32% 88%)" horizontal={false} />
                    <XAxis type="number" tickFormatter={fmt} tick={{ fontSize: 10 }} tickLine={false} axisLine={false} />
                    <YAxis type="category" dataKey="brand" tick={{ fontSize: 10 }} tickLine={false} axisLine={false} width={90} />
                    <Tooltip content={<CustomTooltip />} />
                    <Legend wrapperStyle={{ fontSize: 12 }} />
                    <Bar dataKey="target" name="Target"    fill={COLORS.slate} radius={[0,0,0,0]} />
                    <Bar dataKey="mtd"    name="MTD Sales" fill={COLORS.blue}  radius={[0,3,3,0]} />
                  </BarChart>
                </ResponsiveContainer>
              </div>

              {/* Achievement % top 30 */}
              <div className="bg-card border border-border rounded-xl p-4">
                <h2 className="text-sm font-semibold text-foreground mb-1">Achievement % — Top 30 Brands</h2>
                <p className="text-xs text-muted-foreground mb-3">Capped at 200% · sorted descending</p>
                <ResponsiveContainer width="100%" height={340}>
                  <BarChart data={achievementBrands} layout="vertical" barSize={9}>
                    <CartesianGrid strokeDasharray="3 3" stroke="hsl(214 32% 88%)" horizontal={false} />
                    <XAxis type="number" unit="%" tick={{ fontSize: 10 }} tickLine={false} axisLine={false} domain={[0, 200]} />
                    <YAxis type="category" dataKey="brand" tick={{ fontSize: 9 }} tickLine={false} axisLine={false} width={90} />
                    <Tooltip formatter={(val: number) => [`${val.toFixed(1)}%`, "% Achieved"]} />
                    <Bar dataKey="pct" name="% Achieved" radius={[0,3,3,0]}>
                      {achievementBrands.map(entry => (
                        <Cell key={entry.brand} fill={pctBarColor(entry.pct ?? 0)} />
                      ))}
                    </Bar>
                  </BarChart>
                </ResponsiveContainer>
              </div>
            </div>

            {/* Filters + Search */}
            <div className="bg-card border border-border rounded-xl overflow-hidden">
              <div className="px-5 py-4 border-b border-border">
                <div className="flex flex-col sm:flex-row gap-3 items-start sm:items-center justify-between">
                  <div>
                    <h2 className="text-sm font-semibold text-foreground">All Brands — Complete Detail</h2>
                    <p className="text-xs text-muted-foreground mt-0.5">
                      Showing {filteredBrands.length} of {brandData.length} brands
                    </p>
                  </div>
                  <div className="flex flex-wrap gap-2 items-center">
                    {/* Search */}
                    <input
                      type="text"
                      placeholder="Search brand or supplier…"
                      value={brandSearch}
                      onChange={e => { setBrandSearch(e.target.value); setBrandPage(0); }}
                      className="px-3 py-1.5 rounded-md border border-border bg-background text-sm w-52 focus:outline-none focus:ring-1 focus:ring-primary"
                    />
                    {/* Supplier filter */}
                    <select
                      value={brandSupplier}
                      onChange={e => { setBrandSupplier(e.target.value); setBrandPage(0); }}
                      className="px-3 py-1.5 rounded-md border border-border bg-background text-sm focus:outline-none focus:ring-1 focus:ring-primary"
                    >
                      {allSuppliers.map(s => <option key={s} value={s}>{s}</option>)}
                    </select>
                    {/* Quick filter */}
                    <select
                      value={brandFilter}
                      onChange={e => { setBrandFilter(e.target.value as typeof brandFilter); setBrandPage(0); }}
                      className="px-3 py-1.5 rounded-md border border-border bg-background text-sm focus:outline-none focus:ring-1 focus:ring-primary"
                    >
                      <option value="all">All brands</option>
                      <option value="targeted">With target only</option>
                      <option value="above">On track (≥70%)</option>
                      <option value="below">Behind (&lt;50%)</option>
                    </select>
                    {/* Sort */}
                    <select
                      value={brandSort}
                      onChange={e => { setBrandSort(e.target.value as BrandSort); setBrandPage(0); }}
                      className="px-3 py-1.5 rounded-md border border-border bg-background text-sm focus:outline-none focus:ring-1 focus:ring-primary"
                    >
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
                      <th className="px-4 py-3 font-medium text-muted-foreground w-32">Progress</th>
                    </tr>
                  </thead>
                  <tbody>
                    {pagedBrands.map((br, i) => (
                      <tr key={`${br.supplier}-${br.brand}`} className={i % 2 === 0 ? "bg-card" : "bg-muted/20"}>
                        <td className="px-4 py-2.5 font-medium text-foreground">{br.brand}</td>
                        <td className="px-4 py-2.5 text-muted-foreground text-xs">{br.supplier}</td>
                        <td className="px-4 py-2.5 text-right text-foreground text-xs">
                          {br.target > 0 ? `AED ${fmtFull(br.target)}` : "—"}
                        </td>
                        <td className={`px-4 py-2.5 text-right font-medium text-xs ${br.mtd < 0 ? "text-red-600" : "text-foreground"}`}>
                          AED {fmtFull(br.mtd)}
                        </td>
                        <td className={`px-4 py-2.5 text-right font-bold text-xs ${br.pct !== null ? pctColor(br.pct) : "text-muted-foreground"}`}>
                          {br.pct !== null && br.target > 0 ? `${br.pct.toFixed(1)}%` : "—"}
                        </td>
                        <td className="px-4 py-2.5">
                          {br.pct !== null && br.target > 0 && br.pct >= 0 && (
                            <div className="h-2 bg-muted rounded-full overflow-hidden">
                              <div
                                className="h-full rounded-full transition-all"
                                style={{ width: `${Math.min(br.pct, 100)}%`, backgroundColor: pctBarColor(br.pct) }}
                              />
                            </div>
                          )}
                        </td>
                      </tr>
                    ))}
                    {pagedBrands.length === 0 && (
                      <tr>
                        <td colSpan={6} className="px-5 py-8 text-center text-muted-foreground text-sm">
                          No brands match your filters.
                        </td>
                      </tr>
                    )}
                  </tbody>
                </table>
              </div>

              {/* Pagination */}
              {totalPages > 1 && (
                <div className="px-5 py-3 border-t border-border flex items-center justify-between">
                  <span className="text-xs text-muted-foreground">
                    Page {brandPage + 1} of {totalPages} · {filteredBrands.length} brands
                  </span>
                  <div className="flex gap-2">
                    <button
                      onClick={() => setBrandPage(p => Math.max(0, p - 1))}
                      disabled={brandPage === 0}
                      className="px-3 py-1 rounded-md text-xs font-medium bg-muted text-muted-foreground disabled:opacity-40 hover:text-foreground transition-colors"
                    >
                      ← Previous
                    </button>
                    <button
                      onClick={() => setBrandPage(p => Math.min(totalPages - 1, p + 1))}
                      disabled={brandPage >= totalPages - 1}
                      className="px-3 py-1 rounded-md text-xs font-medium bg-muted text-muted-foreground disabled:opacity-40 hover:text-foreground transition-colors"
                    >
                      Next →
                    </button>
                  </div>
                </div>
              )}
            </div>
          </>
        )}

        {/* ─── KEY ACCOUNTS TAB ─── */}
        {activeTab === "accounts" && (
          <>
            <div className="grid grid-cols-2 sm:grid-cols-4 gap-4">
              <KpiCard label="Total KA Target" value={`AED ${fmt(keyAccountsData.reduce((s,d) => s+d.target,0))}`} sub="June 2026" />
              <KpiCard label="Total KA MTD"    value={`AED ${fmt(keyAccountsData.reduce((s,d) => s+d.mtd,0))}`} sub={reportDate} accent="text-blue-600 dark:text-blue-400" />
              <KpiCard
                label="Best Performer"
                value={[...keyAccountsData].sort((a,b) => b.pct-a.pct)[0].manager}
                sub={`${[...keyAccountsData].sort((a,b) => b.pct-a.pct)[0].pct.toFixed(1)}% achieved`}
                accent="text-emerald-600 dark:text-emerald-400"
              />
              <KpiCard
                label="Needs Attention"
                value={[...keyAccountsData].sort((a,b) => a.pct-b.pct)[0].manager}
                sub={`${[...keyAccountsData].sort((a,b) => a.pct-b.pct)[0].pct.toFixed(1)}% achieved`}
                accent="text-red-600 dark:text-red-400"
              />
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
                      ...d,
                      fill: d.pct >= 70 ? COLORS.green : d.pct >= 50 ? COLORS.blue : d.pct >= 35 ? COLORS.amber : COLORS.red
                    }))}
                    cx="50%" cy="50%" innerRadius={30} outerRadius={100} startAngle={180} endAngle={0} barSize={14}
                  >
                    <RadialBar dataKey="pct" label={{ position: "insideStart", fill: "#fff", fontSize: 10 }} />
                    <Legend formatter={(_v, entry: any) => entry.payload.manager} wrapperStyle={{ fontSize: 11 }} />
                    <Tooltip formatter={(val: number, _n: string, entry: any) => [`${val.toFixed(1)}%`, entry.payload.manager]} />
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
                      <td className={`px-5 py-3 text-right font-bold ${pctColor(
                        keyAccountsData.reduce((s,d) => s+d.mtd,0) / keyAccountsData.reduce((s,d) => s+d.target,0) * 100
                      )}`}>
                        {(keyAccountsData.reduce((s,d) => s+d.mtd,0) / keyAccountsData.reduce((s,d) => s+d.target,0) * 100).toFixed(1)}%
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
  );
}
