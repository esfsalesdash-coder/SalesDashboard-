import { useState, useEffect } from "react";

// ─── TYPES ────────────────────────────────────────────────────────────────────

export interface OverallKPIs {
  totalTarget: number;
  totalMTD: number;
  achievementPct: number;
}

export interface SupervisorRow {
  name: string;
  target: number;
  mtd: number;
  pct: number;
  daily: number;
}

export interface SalesExecRow {
  supervisor: string;
  name: string;
  zone: string;
  target: number;
  mtd: number;
  pct: number;
}

export interface ManagerRow {
  name: string;
  target: number;
  mtd: number;
  pct: number;
}

export interface BrandTargetRow {
  name: string;
  manager: string;
  indomie: number;
  other: number;
  total: number;
}

export interface BrandMtdRow {
  name: string;
  indomie: number;
  other: number;
  total: number;
  target: number;
  pct: number;
}

export interface KeyAccountRow {
  kam: string;
  manager: string;
  group: string;
  target: number;
  mtd: number;
  pct: number;
  indomie_target: number;
  other_target: number;
  indomie_mtd: number;
  other_mtd: number;
}

export interface KamRow {
  name: string;
  target: number;
  mtd: number;
  pct: number;
  indomie_target: number;
  other_target: number;
  indomie_mtd: number;
  other_mtd: number;
}

export interface BrandRow {
  supplier: string;
  brand: string;
  target: number;
  mtd: number;
  pct: number | null;
}

export interface SalesData {
  reportDate: string;
  timeGonePct: number;
  daysGone: number;
  daysTotal: number;
  overallKPIs: OverallKPIs;
  supervisorData: SupervisorRow[];
  salesExecData: SalesExecRow[];
  managerData: ManagerRow[];
  supervisorBrandTargetSplit: BrandTargetRow[];
  supervisorBrandSplit: BrandMtdRow[];
  keyAccountsData: KeyAccountRow[];
  kamData: KamRow[];
  brandData: BrandRow[];
}

export interface UseSalesDataResult {
  data: SalesData | null;
  loading: boolean;
  error: string | null;
  refetch: () => void;
}

// ─── HOOK ─────────────────────────────────────────────────────────────────────

export function useSalesData(): UseSalesDataResult {
  const [data, setData]       = useState<SalesData | null>(null);
  const [loading, setLoading] = useState(true);
  const [error, setError]     = useState<string | null>(null);
  const [tick, setTick]       = useState(0);

  useEffect(() => {
    let cancelled = false;

    async function load() {
      setLoading(true);
      setError(null);
      try {
        const res = await fetch("/api/data/sales");
        const json = await res.json() as SalesData & { error?: string };
        if (!res.ok || json.error) {
          throw new Error(json.error ?? `HTTP ${res.status}`);
        }
        if (!cancelled) setData(json as SalesData);
      } catch (err) {
        if (!cancelled) {
          setError(
            err instanceof Error
              ? err.message
              : "Failed to load dashboard data.",
          );
        }
      } finally {
        if (!cancelled) setLoading(false);
      }
    }

    void load();
    return () => { cancelled = true; };
  }, [tick]);

  return {
    data,
    loading,
    error,
    refetch: () => setTick(t => t + 1),
  };
}
