import type {
  MinimalGraphState,
  StudioReportState,
  WorkbookDTO,
} from "@/types/sheet";

/**
 * Ensures a workbook payload returned from sync or refresh keeps the user's
 * currently selected sheet tab when that tab still exists in the workbook.
 */
export function preserveWorkbookActiveTab(
  updated: WorkbookDTO,
  preferredTabId: string | null | undefined
): WorkbookDTO {
  const visibleTabs = updated.tabs.filter((t) => !t.styles?.pendingDelete);
  const pool = visibleTabs.length > 0 ? visibleTabs : updated.tabs;

  if (preferredTabId && pool.some((t) => t.id === preferredTabId)) {
    return updated.activeTabId === preferredTabId
      ? updated
      : { ...updated, activeTabId: preferredTabId };
  }
  if (updated.activeTabId && pool.some((t) => t.id === updated.activeTabId)) {
    return updated;
  }
  const fallbackId = pool[0]?.id ?? null;
  return updated.activeTabId === fallbackId
    ? updated
    : { ...updated, activeTabId: fallbackId };
}

/**
 * Preserves local unpushed edits (e.g. Merge Variants previewed in the app)
 * on any tab listed in `pendingTabIds` when a background sync arrives.
 */
export function preservePendingTabEdits(
  existing: WorkbookDTO | undefined,
  incoming: WorkbookDTO,
  pendingTabIds?: Set<string>
): WorkbookDTO {
  if (!existing || !pendingTabIds || pendingTabIds.size === 0) {
    return incoming;
  }
  const existingById = new Map(existing.tabs.map((t) => [t.id, t]));
  let changed = false;
  const mergedTabs = incoming.tabs.map((t) => {
    if (pendingTabIds.has(t.id)) {
      const localTab = existingById.get(t.id);
      if (localTab) {
        changed = true;
        return localTab;
      }
    }
    return t;
  });
  return changed ? { ...incoming, tabs: mergedTabs } : incoming;
}

/**
 * Normalizes multi-graph state (supporting both legacy single `minimalGraph` and `minimalGraphs[]`).
 */
export function normalizeStudioGraphs(
  report: StudioReportState | null | undefined
): MinimalGraphState[] {
  if (!report) return [];
  const rawList = Array.isArray(report.minimalGraphs)
    ? report.minimalGraphs
    : report.minimalGraph?.open
    ? [report.minimalGraph]
    : [];
  return rawList
    .filter((g) => Boolean(g && g.open !== false))
    .map((g, idx) => ({
      ...g,
      id: g.id || `graph_${idx + 1}`,
      open: true,
    }));
}

/**
 * Checks whether a StudioReportState has any active cards, marked highlight, graphs, or marked columns.
 */
export function hasStudioReportContent(
  report: StudioReportState | null | undefined
): boolean {
  if (!report) return false;
  return Boolean(
    (report.dropCards && report.dropCards.length > 0) ||
      report.markedHighlight ||
      (report.markedCols && report.markedCols.length > 0) ||
      report.minimalGraph?.open ||
      (Array.isArray(report.minimalGraphs) &&
        report.minimalGraphs.some((g) => g && g.open !== false))
  );
}

/**
 * Merges a single updated workbook (e.g. from auto-sync or PATCH) into state
 * without letting stale server `activeTabId` snap the user back to tab 1,
 * without overwriting tabs that have unpushed local merges,
 * and preserving active Report Studio config if sync payload didn't carry newer changes.
 */
export function mergeWorkbookUpdate(
  prev: WorkbookDTO[],
  updated: WorkbookDTO,
  preferredTabsByWb: Record<string, string>,
  pendingTabIds?: Set<string>
): WorkbookDTO[] {
  const existing = prev.find((w) => w.id === updated.id);
  const preferred = preferredTabsByWb[updated.id] ?? existing?.activeTabId;
  const withTabEdits = preservePendingTabEdits(existing, updated, pendingTabIds);
  const merged = preserveWorkbookActiveTab(withTabEdits, preferred);
  if (!existing) {
    return [...prev, merged];
  }
  return prev.map((w) => (w.id === updated.id ? merged : w));
}

/**
 * Merges a full workbook list refresh while keeping each workbook's active tab
 * and preserving tabs with unpushed local merges.
 */
export function mergeWorkbooksRefresh(
  prev: WorkbookDTO[],
  incoming: WorkbookDTO[],
  preferredTabsByWb: Record<string, string>,
  pendingTabIds?: Set<string>
): WorkbookDTO[] {
  const prevById = new Map(prev.map((w) => [w.id, w]));
  return incoming.map((w) => {
    const existing = prevById.get(w.id);
    const preferred = preferredTabsByWb[w.id] ?? existing?.activeTabId;
    return preserveWorkbookActiveTab(
      preservePendingTabEdits(existing, w, pendingTabIds),
      preferred
    );
  });
}
