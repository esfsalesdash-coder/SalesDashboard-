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

// How often to poll the server for changes.
// The server caches for 30 s and re-checks Google Sheets only when the cache
// expires, so this value just controls how quickly the browser picks up a
// change after the server has already detected it.
const POLL_INTERVAL_MS = 30_000; // 30 seconds

// ─── HOOK ─────────────────────────────────────────────────────────────────────

export function useSalesData(): UseSalesDataResult {
  const [data, setData]               = useState<SalesData | null>(null);
  const [loading, setLoading]         = useState(true);
  const [refreshing, setRefreshing]   = useState(false);
  const [lastUpdated, setLastUpdated] = useState<Date | null>(null);
  const [error, setError]             = useState<string | null>(null);
  const [tick, setTick]               = useState(0);

  // Whether we have ever successfully loaded data.
  // Determines "initial load" (full-screen spinner) vs "background refresh"
  // (keep showing current data, show subtle indicator).
  const hasDataRef = useRef(false);

  // Last ETag received from the server. Sent as If-None-Match on the next
  // request so we get a 304 (no data transfer) when the sheet is unchanged.
  const etagRef = useRef<string | null>(null);

  // Pending timer handle for the next scheduled poll.
  const timerRef = useRef<ReturnType<typeof setTimeout> | null>(null);

  // Schedule the next poll to fire POLL_INTERVAL_MS after the current fetch
  // completes (measured from end, not start, to avoid overlap).
  const scheduleNext = useCallback(() => {
    if (timerRef.current) clearTimeout(timerRef.current);
    timerRef.current = setTimeout(() => {
      if (!document.hidden) setTick(t => t + 1);
      // If tab is hidden, visibilitychange will trigger on return instead.
    }, POLL_INTERVAL_MS);
  }, []);

  // Main fetch effect — runs whenever tick changes.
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
        const headers: HeadersInit = {};
        if (etagRef.current) {
          headers["If-None-Match"] = etagRef.current;
        }

        const res = await fetch("/api/data/sales", { headers });

        if (res.status === 304) {
          // Server confirmed: sheet data has not changed since last fetch.
          // Keep existing data; do not update lastUpdated.
          return;
        }

        const json = await res.json() as SalesData & { error?: string };
        if (!res.ok || json.error) {
          throw new Error(json.error ?? `HTTP ${res.status}`);
        }

        if (!cancelled) {
          // Store the new ETag for the next conditional request.
          const newEtag = res.headers.get("etag");
          if (newEtag) etagRef.current = newEtag;

          setData(json as SalesData);
          setLastUpdated(new Date());
          hasDataRef.current = true;
          setError(null);
        }
      } catch (err) {
        if (!cancelled && !isBackground) {
          setError(
            err instanceof Error
              ? err.message
              : "Failed to load dashboard data.",
          );
        }
        // On background fetch failure: silently keep stale data.
        // The unchanged lastUpdated timestamp signals data is stale.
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

  // Pause/resume polling based on tab visibility.
  useEffect(() => {
    function onVisibilityChange() {
      if (document.hidden) {
        if (timerRef.current) {
          clearTimeout(timerRef.current);
          timerRef.current = null;
        }
      } else {
        // Immediately re-check on return so data is always fresh.
        setTick(t => t + 1);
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
      // Force a fresh check by clearing the ETag (bypass 304 path).
      etagRef.current = null;
      if (timerRef.current) clearTimeout(timerRef.current);
      setTick(t => t + 1);
    },
  };
}
