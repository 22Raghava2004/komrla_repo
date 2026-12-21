import type { WorkbookDTO } from "@/types/sheet";

/**
 * Ensures a workbook payload returned from sync or refresh keeps the user's
 * currently selected sheet tab when that tab still exists in the workbook.
 */
export function preserveWorkbookActiveTab(
  updated: WorkbookDTO,
  preferredTabId: string | null | undefined
): WorkbookDTO {
  if (preferredTabId && updated.tabs.some((t) => t.id === preferredTabId)) {
    return updated.activeTabId === preferredTabId
      ? updated
      : { ...updated, activeTabId: preferredTabId };
  }
  if (updated.activeTabId && updated.tabs.some((t) => t.id === updated.activeTabId)) {
    return updated;
  }
  const fallbackId = updated.tabs[0]?.id ?? null;
  return updated.activeTabId === fallbackId
    ? updated
    : { ...updated, activeTabId: fallbackId };
}

/**
 * Merges a single updated workbook (e.g. from auto-sync or PATCH) into state
 * without letting stale server `activeTabId` snap the user back to tab 1.
 */
export function mergeWorkbookUpdate(
  prev: WorkbookDTO[],
  updated: WorkbookDTO,
  preferredTabsByWb: Record<string, string>
): WorkbookDTO[] {
  const existing = prev.find((w) => w.id === updated.id);
  const preferred = preferredTabsByWb[updated.id] ?? existing?.activeTabId;
  const merged = preserveWorkbookActiveTab(updated, preferred);
  if (!existing) {
    return [...prev, merged];
  }
  return prev.map((w) => (w.id === updated.id ? merged : w));
}

/**
 * Merges a full workbook list refresh while keeping each workbook's active tab.
 */
export function mergeWorkbooksRefresh(
  prev: WorkbookDTO[],
  incoming: WorkbookDTO[],
  preferredTabsByWb: Record<string, string>
): WorkbookDTO[] {
  const prevById = new Map(prev.map((w) => [w.id, w]));
  return incoming.map((w) => {
    const preferred = preferredTabsByWb[w.id] ?? prevById.get(w.id)?.activeTabId;
    return preserveWorkbookActiveTab(w, preferred);
  });
}
