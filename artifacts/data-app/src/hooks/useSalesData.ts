import { useState, useEffect, useRef, useCallback } from "react";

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
  refreshing: boolean;
  lastUpdated: Date | null;
  error: string | null;
  refetch: () => void;
}

// ─── CONSTANTS ────────────────────────────────────────────────────────────────

const REFRESH_INTERVAL_MS = 5 * 60 * 1000; // 5 minutes

// ─── HOOK ─────────────────────────────────────────────────────────────────────

export function useSalesData(): UseSalesDataResult {
  const [data, setData]               = useState<SalesData | null>(null);
  const [loading, setLoading]         = useState(true);
  const [refreshing, setRefreshing]   = useState(false);
  const [lastUpdated, setLastUpdated] = useState<Date | null>(null);
  const [error, setError]             = useState<string | null>(null);
  const [tick, setTick]               = useState(0);

  // Track whether we have ever successfully loaded data so we can distinguish
  // "initial load" (show full-screen spinner) from "background refresh"
  // (keep showing current data, show subtle indicator).
  const hasDataRef = useRef(false);

  const timerRef  = useRef<ReturnType<typeof setTimeout> | null>(null);
  const isHidden  = useRef(document.hidden);

  // Schedule next poll measured from the end of the last fetch (not a fixed clock tick).
  const scheduleNext = useCallback(() => {
    if (timerRef.current) clearTimeout(timerRef.current);
    timerRef.current = setTimeout(() => {
      if (!document.hidden) {
        setTick(t => t + 1);
      }
      // If hidden, the visibilitychange handler will trigger a fetch on return.
    }, REFRESH_INTERVAL_MS);
  }, []);

  // Fetch data whenever tick changes
  useEffect(() => {
    let cancelled = false;
    const isBackground = hasDataRef.current;

    if (isBackground) {
      setRefreshing(true);
    } else {
      setLoading(true);
      setError(null);
    }

    async function load() {
      try {
        const res  = await fetch("/api/data/sales");
        const json = await res.json() as SalesData & { error?: string };
        if (!res.ok || json.error) {
          throw new Error(json.error ?? `HTTP ${res.status}`);
        }
        if (!cancelled) {
          setData(json as SalesData);
          setLastUpdated(new Date());
          hasDataRef.current = true;
          // Clear any previous initial-load error once data arrives
          setError(null);
        }
      } catch (err) {
        if (!cancelled) {
          if (!isBackground) {
            // Show error screen only when we have no data to fall back to
            setError(
              err instanceof Error
                ? err.message
                : "Failed to load dashboard data.",
            );
          }
          // On background refresh failure, silently keep showing existing data.
          // The stale lastUpdated timestamp tells users data hasn't refreshed.
        }
      } finally {
        if (!cancelled) {
          setLoading(false);
          setRefreshing(false);
          scheduleNext();
        }
      }
    }

    void load();
    return () => { cancelled = true; };
  }, [tick, scheduleNext]);

  // Pause/resume polling based on tab visibility
  useEffect(() => {
    function onVisibilityChange() {
      if (document.hidden) {
        // Tab hidden — cancel the pending timer; we'll re-fetch on return
        isHidden.current = true;
        if (timerRef.current) {
          clearTimeout(timerRef.current);
          timerRef.current = null;
        }
      } else {
        // Tab visible again — refresh immediately if we were hidden
        if (isHidden.current) {
          isHidden.current = false;
          setTick(t => t + 1);
        }
      }
    }

    document.addEventListener("visibilitychange", onVisibilityChange);
    return () => {
      document.removeEventListener("visibilitychange", onVisibilityChange);
      if (timerRef.current) clearTimeout(timerRef.current);
    };
  }, []);

  return {
    data,
    loading,
    refreshing,
    lastUpdated,
    error,
    refetch: () => {
      if (timerRef.current) clearTimeout(timerRef.current);
      setTick(t => t + 1);
    },
  };
}
