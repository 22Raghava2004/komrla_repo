import { colIdxToLetters, inferColumnTypes, parseSheetNum } from "@/lib/formulaEngine";
import type { ColumnDef, SheetRow } from "@/types/sheet";

export type StudioScope = "full" | "year";
export type StudioMetricKey =
  | "total"
  | "min"
  | "max"
  | "avg"
  | "critical"
  | "uniqueList"
  | "count";
export type CritOp = "<" | "<=" | ">" | ">=";
export type CritMode = "fixed" | "col";

export interface DropCard {
  id: string;
  colKey: string;
  configuring: boolean;
  scope: StudioScope;
  year: string; // "all" or "YYYY"
  selectedMetrics: StudioMetricKey[];
  critEnabled: boolean;
  critOp: CritOp;
  critMode: CritMode;
  critColKey: string;
  critThreshold: number;
}

export interface MarkedHighlight {
  colKey: string;
  matchVal: string; // "__ALL__" or exact string value
  scope: StudioScope;
  year: string;
  cardLabel: string;
}

export interface BuyStockItem {
  id: string;
  rowIdx: number;
  label: string;
  colKey: string;
  colLabel: string;
  curVal: number;
  op: CritOp;
  threshold: number;
  orderQty: number;
  isLow: boolean;
}

export interface ColumnStats {
  count: number;
  total: number;
  min: number;
  max: number;
  avg: number;
  minRow: number; // 1-based first min row
  maxRow: number; // 1-based first max row
  minRows: number[]; // all 1-based row numbers matching min
  maxRows: number[]; // all 1-based row numbers matching max
}

export type StockBannerState =
  | {
      kind: "sheet_crit";
      lowCount: number;
      stockCol: ColumnDef;
      critCol: ColumnDef;
    }
  | {
      kind: "card_crit";
      hitCount: number;
      colLabels: string[];
    };

/** Convert an Excel serial date number (e.g. 45717 -> 2025-03-01) cleanly. */
export function excelSerialToIsoDate(serial: number): string | null {
  if (!Number.isFinite(serial) || serial < 20000 || serial > 75000) return null;
  const utcMs = Math.round((serial - 25569) * 86400 * 1000);
  const d = new Date(utcMs);
  if (Number.isNaN(d.getTime())) return null;
  return d.toISOString().slice(0, 10);
}

/** Parse ISO (YYYY-MM-DD) or DD/MM/YYYY (including timestamps) into YYYY-MM-DD. */
export function toIsoDateStr(raw: unknown): string | null {
  if (raw instanceof Date && !Number.isNaN(raw.getTime())) {
    return raw.toISOString().slice(0, 10);
  }
  const s = String(raw ?? "").trim();
  if (!s) return null;
  const iso = s.match(/^(\d{4})-(\d{1,2})-(\d{1,2})/);
  if (iso) {
    return `${iso[1]}-${iso[2].padStart(2, "0")}-${iso[3].padStart(2, "0")}`;
  }
  const dmy = s.match(/^(\d{1,2})[/-](\d{1,2})[/-](\d{2,4})(?:\s.*)?$/);
  if (dmy) {
    const day = Number(dmy[1]);
    const mon = Number(dmy[2]);
    let yr = Number(dmy[3]);
    if (yr < 100) yr += 2000;
    if (mon >= 1 && mon <= 12 && day >= 1 && day <= 31) {
      return `${yr}-${String(mon).padStart(2, "0")}-${String(day).padStart(2, "0")}`;
    }
  }
  return null;
}

/**
 * Fix columns whose header names clearly denote dates (e.g. FIXED DATE, REMOVED DATE)
 * so Excel serial integers like 45717 render as YYYY-MM-DD and type as "date" instead of "num".
 */
export function normalizeExistingDateCols(
  columns: ColumnDef[],
  rows: SheetRow[]
): { columns: ColumnDef[]; rows: SheetRow[] } {
  const dateSerialCols = columns.filter(
    (c) => !c.virtual && /\bdate\b/i.test(c.label)
  );
  if (!dateSerialCols.length) return { columns, rows };

  const serialColKeys = new Set<string>();
  for (const col of dateSerialCols) {
    const vals = rows
      .map((r) => r[col.key])
      .filter((v) => v !== "" && v !== null && v !== undefined);
    const hasSerialOrIso = vals.some((v) => {
      if (typeof v === "number") return excelSerialToIsoDate(v) !== null;
      const n = Number(String(v).replace(/,/g, ""));
      if (!Number.isNaN(n) && /^\d{5}(\.\d+)?$/.test(String(v).replace(/,/g, ""))) {
        return excelSerialToIsoDate(n) !== null;
      }
      return toIsoDateStr(v) !== null;
    });
    if (hasSerialOrIso) serialColKeys.add(col.key);
  }

  if (!serialColKeys.size) return { columns, rows };

  const nextCols = columns.map((c) =>
    serialColKeys.has(c.key) ? { ...c, type: "date" as const } : c
  );
  const nextRows = rows.map((r) => {
    let changed = false;
    const copy = { ...r };
    for (const k of serialColKeys) {
      const raw = copy[k];
      if (typeof raw === "number") {
        const converted = excelSerialToIsoDate(raw);
        if (converted) {
          copy[k] = converted;
          changed = true;
        }
      } else if (typeof raw === "string") {
        const cleaned = raw.replace(/,/g, "").trim();
        if (/^\d{5}(\.\d+)?$/.test(cleaned)) {
          const converted = excelSerialToIsoDate(Number(cleaned));
          if (converted) {
            copy[k] = converted;
            changed = true;
          }
        }
      }
    }
    return changed ? copy : r;
  });

  return { columns: nextCols, rows: nextRows };
}

const HEADER_KEYWORD_RE =
  /^(date|dt|month|year|sl\.?\s*no|s\.?\s*no|sr\.?\s*no|item|part|material|supplier|vendor|party|name|desc|description|qty|quantity|rate|price|amount|total|cost|gst|bill|invoice|remark|remarks|status|opening|closing|issue|receipt|stock|min|max|reorder|unit|uom|kg|mts|prod|type|category|code|id)$/i;

function scoreHeaderCandidate(
  row: (string | number | boolean | Date | null | undefined)[]
): { score: number; filled: number; textCount: number; valueLikeCount: number } {
  let filled = 0;
  let textCount = 0;
  let valueLikeCount = 0;
  let score = 0;

  for (const cell of row) {
    if (cell === null || cell === undefined) continue;
    if (cell instanceof Date) {
      filled++;
      valueLikeCount++;
      score -= 2.5;
      continue;
    }
    if (typeof cell === "number" || typeof cell === "boolean") {
      filled++;
      valueLikeCount++;
      score -= 2;
      continue;
    }
    const s = String(cell).trim();
    if (!s) continue;
    filled++;

    if (/^-?[\d,]+(\.\d+)?%?$/.test(s)) {
      valueLikeCount++;
      score -= 2;
    } else if (toIsoDateStr(s)) {
      valueLikeCount++;
      score -= 2.5;
    } else if (s.length > 48) {
      score -= 1;
    } else if (/[a-zA-Z]/.test(s)) {
      textCount++;
      score += 2;
      const tokens = s.split(/[\s_/()-]+/).filter(Boolean);
      if (HEADER_KEYWORD_RE.test(s) || tokens.some((t) => HEADER_KEYWORD_RE.test(t))) {
        score += 1.5;
      }
    } else {
      score += 0.5;
    }
  }

  if (filled === 1) score -= 4;
  return { score, filled, textCount, valueLikeCount };
}

/**
 * Normalize a 2D spreadsheet matrix, detecting real table headers even when
 * banner/title rows occupy top rows or when the sheet starts directly with data rows.
 */
export function normalizeBannerMatrix(
  rawMatrix: (string | number | boolean | Date | null | undefined)[][]
): { columns: ColumnDef[]; rows: SheetRow[] } {
  const nonEmptyRows = rawMatrix.filter((r) =>
    r.some((v) => String(v ?? "").trim() !== "")
  );
  if (nonEmptyRows.length === 0) {
    return {
      columns: [
        { key: "col_0", label: "COL A", type: "char", width: 130 },
        { key: "col_1", label: "COL B", type: "char", width: 130 },
      ],
      rows: [],
    };
  }

  let hdrIdx = 0;
  const scanLimit = Math.min(8, nonEmptyRows.length - 1);
  let bestStats = scoreHeaderCandidate(nonEmptyRows[0]);
  for (let i = 1; i <= scanLimit; i++) {
    const stats = scoreHeaderCandidate(nonEmptyRows[i]);
    if (stats.filled >= 2 && stats.score > bestStats.score) {
      bestStats = stats;
      hdrIdx = i;
    }
  }

  // If even the best candidate looks like pure data (e.g. dates/numbers on row 0) and there
  // are no clearly text-heavy header rows above it, treat row 0 as data and synthesize COL A..
  const looksHeaderless =
    nonEmptyRows.length >= 1 &&
    (bestStats.textCount === 0 ||
      (bestStats.score <= 0 && bestStats.valueLikeCount >= 2));

  const headerRow = looksHeaderless ? [] : nonEmptyRows[hdrIdx] || [];
  const dataMatrix = looksHeaderless ? nonEmptyRows : nonEmptyRows.slice(hdrIdx + 1);
  const maxCols = Math.max(
    2,
    headerRow.length,
    ...dataMatrix.map((r) => r.length)
  );

  const usedKeys = new Set<string>();
  const rawColumns: ColumnDef[] = Array.from({ length: maxCols }, (_, i) => {
    const label = String(headerRow[i] ?? "").trim() || `COL ${colIdxToLetters(i)}`;
    let key = label
      .toLowerCase()
      .replace(/[^a-z0-9]+/g, "_")
      .replace(/^_+|_+$/g, "");
    if (!key || usedKeys.has(key)) key = `col_${i}`;
    usedKeys.add(key);
    return {
      key,
      label,
      type: "char",
      width: Math.max(115, Math.min(220, label.length * 8 + 46)),
    };
  });

  const rawRows: SheetRow[] = dataMatrix.map((arr) =>
    Object.fromEntries(
      rawColumns.map((c, idx) => {
        const raw = arr[idx] ?? "";
        if (raw instanceof Date && !Number.isNaN(raw.getTime())) {
          return [c.key, raw.toISOString().slice(0, 10)];
        }
        if (typeof raw === "number" || typeof raw === "boolean") return [c.key, raw];
        const s = String(raw).trim();
        if (!s) return [c.key, ""];
        if (!/^0\d+$/.test(s) && /^-?[\d,]+(\.\d+)?$/.test(s)) {
          const n = Number(s.replace(/,/g, ""));
          if (Number.isFinite(n)) return [c.key, n];
        }
        return [c.key, s];
      })
    )
  );

  const fixedDates = normalizeExistingDateCols(rawColumns, rawRows);
  const typedColumns = inferColumnTypes(fixedDates.columns, fixedDates.rows);
  return { columns: typedColumns, rows: fixedDates.rows };
}

function coerceCellForTargetCol(
  raw: string | number | boolean | undefined,
  col: ColumnDef | undefined
): string | number | boolean {
  if (raw === undefined || raw === null) return "";
  if (typeof raw === "number" || typeof raw === "boolean") return raw;
  const s = String(raw).trim();
  if (!s) return "";
  if (col?.type === "date") {
    const iso = toIsoDateStr(s);
    if (iso) return iso;
  }
  if (col?.type === "num" && !/^0\d+$/.test(s) && /^-?[\d,]+(\.\d+)?$/.test(s)) {
    const n = Number(s.replace(/,/g, ""));
    if (Number.isFinite(n)) return n;
  }
  return s;
}

/**
 * Apply a saved/built-in column layout to an existing sheet tab.
 * When `restoreCurrentHeadersAsFirstRow` is true, the current mistaken column headers
 * (e.g. from a headerless Excel import) are pushed back down as Data Row 1.
 */
export function applyLayoutToTab(params: {
  currentColumns: ColumnDef[];
  currentRows: SheetRow[];
  layoutColumns: ColumnDef[];
  restoreCurrentHeadersAsFirstRow?: boolean;
}): { columns: ColumnDef[]; rows: SheetRow[] } {
  const curVis = params.currentColumns.filter((c) => !c.virtual);
  const layoutVis = params.layoutColumns.filter((c) => !c.virtual);
  const virtualCols = params.layoutColumns.filter((c) => c.virtual);

  const usedKeys = new Set<string>();
  const targetCols: ColumnDef[] = layoutVis.map((c, idx) => {
    let key = c.key || `col_${idx}`;
    if (usedKeys.has(key)) key = `col_${idx}`;
    usedKeys.add(key);
    return { ...c, key, virtual: false };
  });

  // Keep any trailing columns if the existing sheet has more columns than the layout
  for (let i = targetCols.length; i < curVis.length; i++) {
    let key = curVis[i].key || `extra_${i}`;
    if (usedKeys.has(key)) key = `extra_${i}`;
    usedKeys.add(key);
    targetCols.push({ ...curVis[i], key, virtual: false });
  }

  const mappedRows: SheetRow[] = [];

  if (params.restoreCurrentHeadersAsFirstRow && curVis.length > 0) {
    const firstRow: SheetRow = {};
    targetCols.forEach((tCol, idx) => {
      const oldLabel = curVis[idx]?.label ?? "";
      firstRow[tCol.key] = coerceCellForTargetCol(oldLabel, tCol);
    });
    if (Object.values(firstRow).some((v) => String(v ?? "").trim() !== "")) {
      mappedRows.push(firstRow);
    }
  }

  for (const oldRow of params.currentRows) {
    const nextRow: SheetRow = {};
    targetCols.forEach((tCol, idx) => {
      const oldCol = curVis[idx];
      const val = oldCol ? oldRow[oldCol.key] : "";
      nextRow[tCol.key] = coerceCellForTargetCol(val, tCol);
    });
    mappedRows.push(nextRow);
  }

  const fixedDates = normalizeExistingDateCols(targetCols, mappedRows);
  return {
    columns: [...fixedDates.columns, ...virtualCols.map((c) => ({ ...c }))],
    rows: fixedDates.rows,
  };
}

/**
 * Promote data row at `rowIdx0` (0-based) to become the sheet's headers,
 * discarding banner rows above it and keeping rows below it as data.
 */
export function promoteRowToHeaders(
  currentColumns: ColumnDef[],
  currentRows: SheetRow[],
  rowIdx0: number
): { columns: ColumnDef[]; rows: SheetRow[] } {
  const visCols = currentColumns.filter((c) => !c.virtual);
  if (rowIdx0 < 0 || rowIdx0 >= currentRows.length) {
    return { columns: currentColumns, rows: currentRows };
  }
  const headerRow = currentRows[rowIdx0];
  const matrix: (string | number | boolean)[][] = [
    visCols.map((c) => headerRow[c.key] ?? ""),
    ...currentRows.slice(rowIdx0 + 1).map((r) => visCols.map((c) => r[c.key] ?? "")),
  ];
  return normalizeBannerMatrix(matrix);
}

export function findDateCol(columns: ColumnDef[]): ColumnDef | null {
  return (
    columns.find((c) => !c.virtual && c.type === "date") ||
    columns.find((c) => !c.virtual && /date/i.test(c.label)) ||
    null
  );
}

export function getAvailableYears(columns: ColumnDef[], rows: SheetRow[]): string[] {
  const dc = findDateCol(columns);
  if (!dc) return [];
  const years = new Set<string>();
  for (const r of rows) {
    const iso = toIsoDateStr(r[dc.key]);
    if (iso) years.add(iso.slice(0, 4));
  }
  return [...years].sort();
}

export function filterRowsByScope(
  rows: SheetRow[],
  columns: ColumnDef[],
  scope: StudioScope,
  year: string
): { row: SheetRow; rowIdx: number }[] {
  const dc = findDateCol(columns);
  const indexed = rows.map((row, rowIdx) => ({ row, rowIdx }));
  if (scope !== "year" || !year || year === "all" || !dc) return indexed;
  return indexed.filter(({ row }) => {
    const iso = toIsoDateStr(row[dc.key]);
    return iso ? iso.startsWith(year) : false;
  });
}

export function findCriticalColumn(columns: ColumnDef[]): ColumnDef | null {
  return (
    columns.find(
      (c) =>
        !c.virtual &&
        /critical\s*stock|min\s*stock|reorder\s*level|safety\s*stock/i.test(c.label)
    ) || null
  );
}

export function findStockValueColumn(
  columns: ColumnDef[],
  critCol: ColumnDef | null
): ColumnDef | null {
  return (
    columns.find(
      (c) =>
        !c.virtual &&
        c.key !== critCol?.key &&
        /closing|balance|in\s*stock|current\s*stock|on\s*hand|\bstock\b|\bqty\b/i.test(
          c.label
        )
    ) || null
  );
}

export function findPrimaryLabelCol(
  columns: ColumnDef[],
  rows: SheetRow[]
): ColumnDef | null {
  const vis = columns.filter((c) => !c.virtual);
  const named = vis.find((c) =>
    /material|item|product|spare|description|vendor|name|category/i.test(c.label)
  );
  if (named) return named;
  return (
    vis.find(
      (c) =>
        c.type === "char" &&
        rows.some((r) => String(r[c.key] ?? "").trim() !== "")
    ) ||
    vis[0] ||
    null
  );
}

export function isHighCostCol(col: ColumnDef): boolean {
  return /cost|gst|amt|amount|rate|price|bill|expense/i.test(col.label);
}

export function defaultCritRuleForCol(
  col: ColumnDef,
  rows: SheetRow[]
): { op: CritOp; threshold: number } {
  const nums = rows
    .map((r) => parseSheetNum(r[col.key]))
    .filter((p) => !p.blank)
    .map((p) => p.num);
  const avg = nums.length
    ? nums.reduce((s, n) => s + n, 0) / nums.length
    : 0;
  if (isHighCostCol(col)) {
    const threshold =
      avg >= 100
        ? Math.round(avg / 50) * 50
        : Math.max(10, Math.round(avg));
    return { op: ">", threshold: threshold || 100 };
  }
  const lowThresh =
    avg > 20 ? Math.max(5, Math.round(avg * 0.35)) : 5;
  return { op: "<", threshold: lowThresh };
}

export function computeColumnStats(
  rows: SheetRow[],
  columns: ColumnDef[],
  colKey: string,
  scope: StudioScope,
  year: string
): ColumnStats | null {
  const scoped = filterRowsByScope(rows, columns, scope, year);
  const entries: { val: number; rowNo: number }[] = [];
  for (const { row, rowIdx } of scoped) {
    const p = parseSheetNum(row[colKey]);
    if (!p.blank) entries.push({ val: p.num, rowNo: rowIdx + 1 });
  }
  if (!entries.length) return null;

  let total = 0;
  let min = entries[0].val;
  let max = entries[0].val;

  for (const e of entries) {
    total += e.val;
    if (e.val < min) min = e.val;
    if (e.val > max) max = e.val;
  }

  const minRows = entries.filter((e) => e.val === min).map((e) => e.rowNo);
  const maxRows = entries.filter((e) => e.val === max).map((e) => e.rowNo);

  return {
    count: entries.length,
    total,
    min,
    max,
    avg: total / entries.length,
    minRow: minRows[0] ?? 1,
    maxRow: maxRows[0] ?? 1,
    minRows,
    maxRows,
  };
}

export function getUniqueValueCounts(
  rows: SheetRow[],
  columns: ColumnDef[],
  colKey: string,
  scope: StudioScope,
  year: string
): [string, number][] {
  const scoped = filterRowsByScope(rows, columns, scope, year);
  const counts = new Map<string, number>();
  for (const { row } of scoped) {
    const raw = String(row[colKey] ?? "").trim();
    if (!raw) continue;
    counts.set(raw, (counts.get(raw) || 0) + 1);
  }
  return [...counts.entries()].sort((a, b) => b[1] - a[1] || a[0].localeCompare(b[0]));
}

export function doesRowMatchMark(
  row: SheetRow,
  columns: ColumnDef[],
  mark: MarkedHighlight | null
): boolean {
  if (!mark) return false;
  if (mark.scope === "year" && mark.year && mark.year !== "all") {
    const dc = findDateCol(columns);
    if (dc) {
      const iso = toIsoDateStr(row[dc.key]);
      if (!iso || !iso.startsWith(mark.year)) return false;
    }
  }
  if (mark.matchVal === "__ALL__") {
    return String(row[mark.colKey] ?? "").trim() !== "";
  }
  return String(row[mark.colKey] ?? "").trim() === mark.matchVal;
}

export function evaluateCriticalCells(params: {
  columns: ColumnDef[];
  rows: SheetRow[];
  dropCards: DropCard[];
}): {
  criticalColKeys: Set<string>;
  criticalCellMap: Map<string, "low" | "high">;
  criticalRows: Set<number>;
  buyItems: BuyStockItem[];
  cardHitMap: Map<string, number>;
  stockBanner: StockBannerState | null;
} {
  const { columns, rows, dropCards } = params;
  const criticalColKeys = new Set<string>();
  const criticalCellMap = new Map<string, "low" | "high">();
  const criticalRows = new Set<number>();
  const buyItems: BuyStockItem[] = [];
  const cardHitMap = new Map<string, number>();
  const labelCol = findPrimaryLabelCol(columns, rows);

  // 1) Automatic sheet critical-stock detection if a CRITICAL STOCK column exists
  const critCol = findCriticalColumn(columns);
  const stockCol = findStockValueColumn(columns, critCol);
  let sheetLowCount = 0;

  if (critCol && stockCol) {
    rows.forEach((r, idx) => {
      const curP = parseSheetNum(r[stockCol.key]);
      const critP = parseSheetNum(r[critCol.key]);
      if (!curP.blank && !critP.blank && curP.num < critP.num) {
        sheetLowCount++;
        criticalColKeys.add(stockCol.key);
        criticalCellMap.set(`${idx}:${stockCol.key}`, "low");
        criticalRows.add(idx);
        const label =
          (labelCol ? String(r[labelCol.key] ?? "").trim() : "") ||
          `Row ${idx + 1}`;
        buyItems.push({
          id: `sheet:${idx}:${stockCol.key}`,
          rowIdx: idx,
          label,
          colKey: stockCol.key,
          colLabel: stockCol.label,
          curVal: curP.num,
          op: "<",
          threshold: critP.num,
          orderQty: Math.max(1, Math.ceil(critP.num - curP.num)),
          isLow: true,
        });
      }
    });
  }

  // 2) Dropped card Critical Alert rules (supports both Custom # and CRITICAL STOCK Col mode)
  const seenKeys = new Set<string>(buyItems.map((b) => `${b.rowIdx}:${b.colKey}`));
  const flaggedCardCols = new Set<string>();
  let cardHitCount = 0;

  for (const card of dropCards) {
    if (!card.critEnabled) continue;
    const col = columns.find((c) => c.key === card.colKey);
    if (!col || col.type !== "num") continue;
    const isLow = card.critOp === "<" || card.critOp === "<=";
    const scoped = filterRowsByScope(rows, columns, card.scope, card.year);
    let hitsThisCard = 0;

    for (const { row, rowIdx } of scoped) {
      const p = parseSheetNum(row[card.colKey]);
      if (p.blank) continue;

      let th = card.critThreshold;
      if (card.critMode === "col" && card.critColKey) {
        const refP = parseSheetNum(row[card.critColKey]);
        if (refP.blank) continue;
        th = refP.num;
      }

      const v = p.num;
      const hit =
        (card.critOp === "<" && v < th) ||
        (card.critOp === "<=" && v <= th) ||
        (card.critOp === ">" && v > th) ||
        (card.critOp === ">=" && v >= th);
      if (!hit) continue;

      hitsThisCard++;
      cardHitCount++;
      flaggedCardCols.add(col.label);
      criticalColKeys.add(col.key);
      criticalCellMap.set(`${rowIdx}:${col.key}`, isLow ? "low" : "high");
      criticalRows.add(rowIdx);

      const dedupKey = `${rowIdx}:${col.key}`;
      if (!seenKeys.has(dedupKey)) {
        seenKeys.add(dedupKey);
        const label =
          (labelCol ? String(row[labelCol.key] ?? "").trim() : "") ||
          `Row ${rowIdx + 1}`;
        buyItems.push({
          id: `card:${card.id}:${rowIdx}`,
          rowIdx,
          label,
          colKey: col.key,
          colLabel: col.label,
          curVal: v,
          op: card.critOp,
          threshold: th,
          orderQty: isLow ? Math.max(1, Math.ceil(th - v)) : 0,
          isLow,
        });
      }
    }
    cardHitMap.set(card.id, hitsThisCard);
  }

  let stockBanner: StockBannerState | null = null;
  if (sheetLowCount > 0 && critCol && stockCol) {
    stockBanner = {
      kind: "sheet_crit",
      lowCount: sheetLowCount,
      stockCol,
      critCol,
    };
  } else if (cardHitCount > 0) {
    stockBanner = {
      kind: "card_crit",
      hitCount: cardHitCount,
      colLabels: [...flaggedCardCols],
    };
  }

  return {
    criticalColKeys,
    criticalCellMap,
    criticalRows,
    buyItems,
    cardHitMap,
    stockBanner,
  };
}

function normalizeSimilarKey(raw: string): string {
  const words = raw
    .toLowerCase()
    .replace(/[^a-z0-9\s]/g, " ")
    .trim()
    .split(/\s+/)
    .filter(Boolean)
    .map((w) => (w.length > 4 && w.endsWith("s") ? w.slice(0, -1) : w));
  return words.join("");
}

export function autoCollideSimilarValues(
  rows: SheetRow[],
  colKey: string
): {
  rows: SheetRow[];
  mergedCount: number;
  groups: { variants: string[]; target: string }[];
} {
  const freq = new Map<string, number>();
  const buckets = new Map<string, Set<string>>();

  for (const r of rows) {
    const val = String(r[colKey] ?? "").trim();
    if (!val) continue;
    freq.set(val, (freq.get(val) || 0) + 1);
    const sig = normalizeSimilarKey(val);
    if (!sig) continue;
    if (!buckets.has(sig)) buckets.set(sig, new Set());
    buckets.get(sig)!.add(val);
  }

  const remap = new Map<string, string>();
  const groups: { variants: string[]; target: string }[] = [];

  const cleanLabelScore = (s: string) => {
    let score = 0;
    if (/^[A-Z]/.test(s)) score += 4;
    if (!/[-_]/.test(s)) score += 3;
    if (!/\s{2,}/.test(s)) score += 2;
    score += (s.match(/[A-Z]/g) || []).length * 0.2;
    return score;
  };

  for (const set of buckets.values()) {
    if (set.size <= 1) continue;
    const sorted = [...set].sort(
      (a, b) =>
        (freq.get(b) || 0) - (freq.get(a) || 0) ||
        cleanLabelScore(b) - cleanLabelScore(a) ||
        a.length - b.length
    );
    const target = sorted[0];
    const variants = sorted.slice(1);
    for (const v of variants) remap.set(v, target);
    groups.push({ variants, target });
  }

  if (remap.size === 0) {
    return { rows, mergedCount: 0, groups: [] };
  }

  let mergedCount = 0;
  const nextRows = rows.map((r) => {
    const cur = String(r[colKey] ?? "").trim();
    const target = remap.get(cur);
    if (!target) return r;
    mergedCount++;
    return { ...r, [colKey]: target };
  });

  return { rows: nextRows, mergedCount, groups };
}

export function formatStatVal(val: number): string {
  if (!Number.isFinite(val)) return "—";
  if (Math.abs(val) >= 1000) {
    return val.toLocaleString("en-IN", { maximumFractionDigits: 2 });
  }
  return Number.isInteger(val) ? String(val) : val.toFixed(2);
}
