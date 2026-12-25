import type { ColumnDef, SheetTabDTO, StudioReportState } from "@/types/sheet";

export interface SavedLayout {
  id: string;
  name: string;
  description?: string;
  builtIn?: boolean;
  mode: SheetTabDTO["mode"];
  anchorDateCol?: string | null;
  columns: ColumnDef[];
  operations: string[];
  studioReport?: StudioReportState;
  createdAt?: string;
}

export const LOCAL_LAYOUTS_STORAGE_KEY = "komarla_saved_layouts_v1";

export const BLANK_SHEET_LAYOUT: SavedLayout = {
  id: "builtin_blank",
  name: "Blank Sheet",
  description: "5 empty columns ready for custom headers",
  builtIn: true,
  mode: "generic",
  anchorDateCol: null,
  columns: [1, 2, 3, 4, 5].map((n) => ({
    key: `c${n}`,
    label: `Col ${n}`,
    type: "char",
    width: 120,
  })),
  operations: [],
};

export const BUILT_IN_LAYOUTS: SavedLayout[] = [];

export function buildLayoutFromTab(name: string, tab: SheetTabDTO): SavedLayout {
  return {
    id: `layout_${Date.now()}_${Math.random().toString(36).slice(2, 6)}`,
    name: name.trim() || `${tab.name} Layout`,
    description: `${tab.columns.filter((c) => !c.virtual).length} columns from ${tab.name}`,
    builtIn: false,
    mode: tab.mode || "generic",
    anchorDateCol: tab.anchorDateCol ?? null,
    columns: tab.columns
      .filter((c) => !c.virtual)
      .map((c) => ({ ...c, virtual: false })),
    operations: Array.isArray(tab.operations) ? [...tab.operations] : [],
    studioReport: tab.styles?.studioReport
      ? {
          dropCards: Array.isArray(tab.styles.studioReport.dropCards)
            ? tab.styles.studioReport.dropCards
            : [],
          markedHighlight: tab.styles.studioReport.markedHighlight || null,
          markedCols: Array.isArray(tab.styles.studioReport.markedCols)
            ? tab.styles.studioReport.markedCols
            : [],
          ...(tab.styles.studioReport.minimalGraph
            ? { minimalGraph: tab.styles.studioReport.minimalGraph }
            : {}),
          ...(Array.isArray(tab.styles.studioReport.minimalGraphs) &&
          tab.styles.studioReport.minimalGraphs.length > 0
            ? { minimalGraphs: tab.styles.studioReport.minimalGraphs }
            : {}),
        }
      : undefined,
    createdAt: new Date().toISOString(),
  };
}

export function loadLocalSavedLayouts(): SavedLayout[] {
  if (typeof window === "undefined") return [];
  try {
    const raw = window.localStorage.getItem(LOCAL_LAYOUTS_STORAGE_KEY);
    if (!raw) return [];
    const parsed = JSON.parse(raw);
    return Array.isArray(parsed) ? (parsed as SavedLayout[]) : [];
  } catch {
    return [];
  }
}

export function saveLocalSavedLayouts(layouts: SavedLayout[]): void {
  if (typeof window === "undefined") return;
  try {
    const customOnly = layouts.filter((l) => !l.builtIn);
    window.localStorage.setItem(LOCAL_LAYOUTS_STORAGE_KEY, JSON.stringify(customOnly));
  } catch {
    // ignore storage quota errors
  }
}

export function mergeSavedLayouts(
  local: SavedLayout[],
  remote: SavedLayout[]
): SavedLayout[] {
  const byId = new Map<string, SavedLayout>();
  for (const item of [...local, ...remote]) {
    if (!item || item.builtIn || !item.id || !Array.isArray(item.columns)) continue;
    byId.set(item.id, item);
  }
  return Array.from(byId.values()).sort((a, b) =>
    (b.createdAt || "").localeCompare(a.createdAt || "")
  );
}
