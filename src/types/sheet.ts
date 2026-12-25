import type { DropCard, MarkedHighlight } from "@/lib/studioEngine";

export type ColumnDataType = "char" | "num" | "date" | "time" | "boolean" | "span";

export interface ColumnDef {
  key: string;
  label: string;
  type: ColumnDataType;
  width?: number;
  virtual?: boolean;
}

export type CellValue = string | number | boolean;
export type SheetRow = Record<string, CellValue>;

export interface CellStyle {
  bg?: string;
  color?: string;
  fontSize?: string;
  bold?: boolean;
}

export interface GraphFilterCard {
  id: string;
  colKey: string;
  scope: "full" | "year";
  yearFilter: string;
  searchQuery?: string;
  selectedVals: string[];
}

export interface MinimalGraphState {
  id?: string;
  title?: string;
  open: boolean;
  xKey: string;
  yKey: string;
  spanStartKey?: string;
  spanEndKey?: string;
  spanLabelKey?: string;
  chartType: "bar" | "line" | "timespan";
  groupMode?: "grouped" | "rows" | "monthly";
  spanSort?: "sheet" | "longest";
  spanSwapAxes?: boolean;
  spanView?: "range_xy" | "gantt";
  filters: GraphFilterCard[];
}

export interface StudioReportState {
  dropCards: DropCard[];
  markedHighlight: MarkedHighlight | null;
  markedCols?: string[];
  minimalGraph?: MinimalGraphState | null;
  minimalGraphs?: MinimalGraphState[];
}

export interface SheetStyles {
  cellStyles: Record<string, CellStyle>;
  colHeaderStyles: Record<string, CellStyle>;
  studioReport?: StudioReportState;
  pendingDelete?: boolean;
}

export interface ChartSuggestion {
  title: string;
  desc: string;
  type: "span" | "bar" | "line" | "pie";
  x: string;
  y: string;
  agg: "sum" | "avg" | "count";
}

export interface SharePerson {
  name: string;
  email: string;
  role: "editor" | "commenter" | "viewer";
}

export interface ShareConfig {
  owner: { name: string; email: string };
  people: SharePerson[];
  generalAccess: "restricted" | "anyone";
  linkRole: "viewer" | "commenter" | "editor";
  lookerStudioUrl?: string;
}

export type AccessRole = "owner" | "editor" | "commenter" | "viewer" | null;

export interface SheetTabDTO {
  id: string;
  workbookId: string;
  name: string;
  orderIndex: number;
  mode: "spares" | "stock" | "reference" | "generic";
  anchorDateCol: string | null;
  columns: ColumnDef[];
  rows: SheetRow[];
  operations: string[];
  suggestions: ChartSuggestion[];
  styles: SheetStyles;
}

export interface WorkbookDTO {
  id: string;
  ownerEmail: string;
  fileName: string;
  googleFileId: string | null;
  activeTabId: string | null;
  shareConfig: ShareConfig;
  currentUserRole?: AccessRole;
  lastSavedAt: string;
  tabs: SheetTabDTO[];
}

export interface AuditEntryDTO {
  id: string;
  workbookId: string;
  sheetName: string;
  actor: string;
  source: string;
  summary: string;
  createdAt: string;
}

export interface ChatProposedAction {
  kind:
    | "insert_rows_at"
    | "update_cell"
    | "update_stock"
    | "apply_formula"
    | "create_chart"
    | "open_filter"
    | "rollover_month"
    | "message";
  summary: string;
  rowIndex?: number;
  rows?: SheetRow[];
  colKey?: string;
  value?: CellValue;
  formula?: string;
  chart?: Partial<ChartSuggestion>;
}
