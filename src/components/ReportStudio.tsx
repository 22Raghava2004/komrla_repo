"use client";

import React, { useMemo, useState } from "react";
import {
  getDefaultSpanKeys,
  MinimalGraphSection,
  type GraphAxisSlot,
} from "@/components/MinimalGraphSection";
import { parseSheetNum } from "@/lib/formulaEngine";
import {
  computeColumnStats,
  defaultCritRuleForCol,
  doesRowMatchMark,
  findCriticalColumn,
  findDateCol,
  formatStatVal,
  getAvailableYears,
  getUniqueValueCounts,
  isHighCostCol,
  type CritMode,
  type CritOp,
  type DropCard,
  type MarkedHighlight,
  type StudioMetricKey,
  type StudioScope,
} from "@/lib/studioEngine";
import type {
  ColumnDataType,
  ColumnDef,
  MinimalGraphState,
  SheetRow,
  SheetTabDTO,
} from "@/types/sheet";

const TYPE_BADGES: Record<ColumnDataType, string> = {
  char: "Aa",
  num: "#",
  date: "D",
  time: "T",
  boolean: "☑",
  span: "↔",
};

const METRIC_LABELS: Record<StudioMetricKey, string> = {
  total: "Total",
  min: "Min",
  max: "Max",
  avg: "Average",
  critical: "Critical Check",
  uniqueList: "Unique Items",
  count: "Row Count",
};

export interface GraphAxisPickTarget {
  graphId: string;
  slot: GraphAxisSlot;
}

interface ReportStudioProps {
  tab: SheetTabDTO;
  rows: SheetRow[];
  dropCards: DropCard[];
  setDropCards: React.Dispatch<React.SetStateAction<DropCard[]>>;
  markedHighlight: MarkedHighlight | null;
  setMarkedHighlight: React.Dispatch<React.SetStateAction<MarkedHighlight | null>>;
  markedCols: string[];
  setMarkedCols: React.Dispatch<React.SetStateAction<string[]>>;
  minimalGraphs?: MinimalGraphState[];
  setMinimalGraphs?: React.Dispatch<React.SetStateAction<MinimalGraphState[]>>;
  pickingGraphAxis?: GraphAxisPickTarget | null;
  setPickingGraphAxis?: React.Dispatch<React.SetStateAction<GraphAxisPickTarget | null>>;
  pinnedRowIdx?: number | null;
  reportSaveStatus?: string;
  googleFileId?: string | null;
  lookerStudioUrl?: string;
  canEditWb?: boolean;
  onOpenLookerModal?: () => void;
  cardHitMap: Map<string, number>;
  criticalRowsCount: number;
  hasStockBuyHits: boolean;
  onJumpToRow: (rowIdx0: number) => void;
  onOpenMergeModal: (defaultColKey?: string) => void;
  onOpenBuyModal: () => void;
  onPrintReport: () => void;
}

export function createConfiguredDropCard(
  col: ColumnDef,
  columns: ColumnDef[],
  rows: SheetRow[]
): DropCard {
  const critCol = findCriticalColumn(columns);
  const defCrit = defaultCritRuleForCol(col, rows);
  const isCostUpper = isHighCostCol(col);
  return {
    id: `card_${Date.now()}_${Math.random().toString(36).slice(2, 6)}`,
    colKey: col.key,
    configuring: true,
    scope: "full",
    year: "all",
    selectedMetrics: [],
    critEnabled: false,
    critOp: isCostUpper ? ">" : defCrit.op,
    critMode: critCol && !isCostUpper ? "col" : "fixed",
    critColKey: critCol ? critCol.key : "",
    critThreshold: defCrit.threshold,
  };
}

export function ReportStudio({
  tab,
  rows,
  dropCards,
  setDropCards,
  markedHighlight,
  setMarkedHighlight,
  markedCols,
  setMarkedCols,
  minimalGraphs = [],
  setMinimalGraphs,
  pickingGraphAxis = null,
  setPickingGraphAxis,
  pinnedRowIdx = null,
  reportSaveStatus,
  googleFileId,
  lookerStudioUrl,
  canEditWb = false,
  onOpenLookerModal,
  cardHitMap,
  criticalRowsCount,
  hasStockBuyHits,
  onJumpToRow,
  onOpenMergeModal,
  onOpenBuyModal,
  onPrintReport,
}: ReportStudioProps) {
  const [dragOver, setDragOver] = useState(false);
  const [markedDragOver, setMarkedDragOver] = useState(false);

  const visibleCols = useMemo(
    () => tab.columns.filter((c) => !c.virtual),
    [tab.columns]
  );
  const dateCol = useMemo(() => findDateCol(visibleCols), [visibleCols]);
  const years = useMemo(
    () => getAvailableYears(visibleCols, rows),
    [visibleCols, rows]
  );
  const critCol = useMemo(() => findCriticalColumn(visibleCols), [visibleCols]);

  const addMinimalGraph = () => {
    if (!setMinimalGraphs) return;
    const numCol =
      visibleCols.find((c) => c.type === "num" && !/sl|serial/i.test(c.label)) ||
      visibleCols.find((c) => c.type === "num");
    const catCol =
      visibleCols.find((c) => c.type === "char") ||
      visibleCols.find((c) => c.type === "date") ||
      visibleCols[0];
    const spanPair = getDefaultSpanKeys(visibleCols);
    const nextGraph: MinimalGraphState = {
      id: `graph_${Date.now()}_${Math.random().toString(36).slice(2, 5)}`,
      open: true,
      xKey: catCol?.key || "",
      yKey: numCol?.key || "__count__",
      spanStartKey: spanPair.startKey,
      spanEndKey: spanPair.endKey,
      spanLabelKey: catCol?.key || "",
      chartType: "bar",
      groupMode: "rows",
      spanView: "range_xy",
      filters: [],
    };
    setMinimalGraphs((prev) => [...prev, nextGraph]);
  };

  const addDroppedCol = (colKey: string) => {
    const col = visibleCols.find((c) => c.key === colKey);
    if (!col) return;
    setDropCards((prev) => [...prev, createConfiguredDropCard(col, visibleCols, rows)]);
  };

  const updateCard = (cardId: string, updater: (c: DropCard) => DropCard) => {
    setDropCards((prev) => prev.map((c) => (c.id === cardId ? updater(c) : c)));
  };

  const removeDropCard = (card: DropCard) => {
    const nextCards = dropCards.filter((c) => c.id !== card.id);
    setDropCards(nextCards);
    if (
      markedHighlight &&
      markedHighlight.colKey === card.colKey &&
      !nextCards.some(
        (c) => c.colKey === card.colKey && c.selectedMetrics.includes("uniqueList")
      )
    ) {
      setMarkedHighlight(null);
      setMarkedCols([]);
    }
  };

  const pickMetrics = (cardId: string, keys: StudioMetricKey[]) => {
    const targetCard = dropCards.find((c) => c.id === cardId);
    const nextCards = dropCards.map((c) =>
      c.id === cardId
        ? {
            ...c,
            selectedMetrics: keys,
            critEnabled: keys.includes("critical") ? true : c.critEnabled,
            configuring: false,
          }
        : c
    );
    setDropCards(nextCards);
    if (
      targetCard &&
      markedHighlight &&
      markedHighlight.colKey === targetCard.colKey &&
      !keys.includes("uniqueList") &&
      !nextCards.some(
        (c) => c.colKey === targetCard.colKey && c.selectedMetrics.includes("uniqueList")
      )
    ) {
      setMarkedHighlight(null);
      setMarkedCols([]);
    }
  };

  const addMarkedCol = (colKey: string) => {
    const col = visibleCols.find((c) => c.key === colKey);
    if (!col) return;
    setMarkedCols((prev) => (prev.includes(colKey) ? prev : [...prev, colKey]));
  };

  // Compute separate MARKED REPORT summary strictly for user-dropped columns
  const markedReport = useMemo(() => {
    if (!markedHighlight) return null;
    const matching: { row: SheetRow; rowIdx: number }[] = [];
    rows.forEach((row, rowIdx) => {
      if (doesRowMatchMark(row, visibleCols, markedHighlight)) {
        matching.push({ row, rowIdx });
      }
    });

    const summaries = markedCols
      .map((colKey) => {
        const c = visibleCols.find((col) => col.key === colKey);
        if (!c) return null;
        const isNumCol = c.type === "num" && !/\bdate\b/i.test(c.label);
        if (!isNumCol) {
          const entries = matching
            .map(({ row, rowIdx }) => ({
              val: String(row[c.key] ?? "").trim(),
              rowNum: rowIdx + 1,
            }))
            .filter((e) => e.val !== "");
          return {
            col: c,
            isNum: false as const,
            entries,
          };
        }

        let count = 0;
        let total = 0;
        let min = Infinity;
        let max = -Infinity;
        let minRow = -1;
        let maxRow = -1;
        for (const { row, rowIdx } of matching) {
          const p = parseSheetNum(row[c.key]);
          if (p.blank) continue;
          count++;
          total += p.num;
          if (p.num < min) {
            min = p.num;
            minRow = rowIdx + 1;
          }
          if (p.num > max) {
            max = p.num;
            maxRow = rowIdx + 1;
          }
        }
        return {
          col: c,
          isNum: true as const,
          count,
          total,
          avg: count ? total / count : 0,
          min: count ? min : 0,
          max: count ? max : 0,
          minRow,
          maxRow,
        };
      })
      .filter((x): x is NonNullable<typeof x> => Boolean(x));

    return {
      matchCount: matching.length,
      matching,
      summaries,
    };
  }, [markedHighlight, rows, visibleCols, markedCols]);

  const toggleMarkItem = (
    col: ColumnDef,
    matchVal: string,
    scope: StudioScope,
    year: string
  ) => {
    if (
      markedHighlight &&
      markedHighlight.colKey === col.key &&
      markedHighlight.matchVal === matchVal &&
      markedHighlight.scope === scope &&
      markedHighlight.year === year
    ) {
      setMarkedHighlight(null);
      return;
    }
    const nextMark: MarkedHighlight = {
      colKey: col.key,
      matchVal,
      scope,
      year,
      cardLabel: col.label,
    };
    setMarkedHighlight(nextMark);
    const firstIdx = rows.findIndex((r) => doesRowMatchMark(r, visibleCols, nextMark));
    if (firstIdx >= 0) onJumpToRow(firstIdx);
  };

  const renderRowJumpLinks = (rowNums: number[]) => {
    if (!rowNums.length) return null;
    return (
      <span className="inline-flex flex-wrap items-center gap-1">
        {rowNums.slice(0, 3).map((rn) => (
          <button
            key={rn}
            onClick={() => onJumpToRow(rn - 1)}
            title={`Jump to Row ${rn} in sheet`}
            className="px-1.5 py-0.5 rounded bg-[var(--primary)]/10 text-[var(--primary)] font-mono font-semibold text-[10px] hover:underline cursor-pointer"
          >
            Row {rn}
          </button>
        ))}
        {rowNums.length > 3 && (
          <span className="text-[10px] text-[var(--muted-foreground)]">
            +{rowNums.length - 3} more
          </span>
        )}
      </span>
    );
  };

  const renderClickableUniqueRows = (
    col: ColumnDef,
    items: [string, number][],
    totalCount: number,
    scope: StudioScope,
    year: string
  ) => {
    if (!items.length) {
      return <div className="text-[11px] text-[var(--muted-foreground)] py-1">No items</div>;
    }
    const isAllActive = Boolean(
      markedHighlight &&
        markedHighlight.colKey === col.key &&
        markedHighlight.matchVal === "__ALL__" &&
        markedHighlight.scope === scope &&
        markedHighlight.year === year
    );
    return (
      <div className="space-y-1 max-h-56 overflow-y-auto pr-0.5">
        <button
          onClick={() => toggleMarkItem(col, "__ALL__", scope, year)}
          title={`Mark all ${totalCount} rows & open report`}
          className={`w-full flex items-center justify-between gap-2 text-[11px] px-2.5 py-1.5 rounded-lg border cursor-pointer transition text-left ${
            isAllActive
              ? "bg-[var(--primary)] text-[var(--primary-foreground)] border-[var(--primary)] font-semibold shadow-sm"
              : "bg-[var(--background)] border-[var(--border)] font-semibold hover:border-[var(--primary)]"
          }`}
        >
          <span>All{scope === "year" && year !== "all" ? ` (${year})` : ""}</span>
          <span
            className={`font-mono text-[10px] shrink-0 ${
              isAllActive ? "opacity-90" : "text-[var(--muted-foreground)]"
            }`}
          >
            {totalCount} row{totalCount === 1 ? "" : "s"}
          </span>
        </button>

        {items.map(([lbl, cnt]) => {
          const isActive = Boolean(
            markedHighlight &&
              markedHighlight.colKey === col.key &&
              markedHighlight.matchVal === lbl &&
              markedHighlight.scope === scope &&
              markedHighlight.year === year
          );
          return (
            <button
              key={lbl}
              onClick={() => toggleMarkItem(col, lbl, scope, year)}
              title="Click to mark in sheet & open report"
              className={`w-full flex items-center justify-between gap-2 text-[11px] px-2.5 py-1.5 rounded-lg border cursor-pointer transition text-left ${
                isActive
                  ? "bg-[var(--primary)] text-[var(--primary-foreground)] border-[var(--primary)] font-semibold shadow-sm"
                  : "bg-[var(--card)] border-[var(--border)] hover:border-[var(--primary)]"
              }`}
            >
              <span className="truncate">{lbl}</span>
              <span
                className={`font-mono text-[10px] shrink-0 ${
                  isActive ? "opacity-90" : "text-[var(--muted-foreground)]"
                }`}
              >
                {cnt} row{cnt === 1 ? "" : "s"}
              </span>
            </button>
          );
        })}
      </div>
    );
  };

  return (
    <aside
      id="report-pane"
      onDragOver={(e) => {
        e.preventDefault();
        setDragOver(true);
      }}
      onDragLeave={(e) => {
        if (!e.currentTarget.contains(e.relatedTarget as Node)) {
          setDragOver(false);
        }
      }}
      onDrop={(e) => {
        e.preventDefault();
        setDragOver(false);
        const colKey = e.dataTransfer.getData("text/plain");
        if (colKey) addDroppedCol(colKey);
      }}
      className="flex-1 min-w-0 flex flex-col gap-2.5 text-xs"
    >
      <div className="liquid-card rounded-[28px] p-4 space-y-3 flex-1 flex flex-col">
        {/* Report Studio Top Header */}
        <div className="flex flex-wrap items-center justify-between gap-2 border-b border-[var(--border)] pb-2.5">
          <div className="flex flex-wrap items-center gap-2 min-w-0">
            <h2 className="font-semibold text-sm">Report Studio</h2>
            {dropCards.length > 0 && (
              <span className="text-[11px] px-2 py-0.5 rounded-full bg-[var(--background)] border border-[var(--border)] text-[var(--muted-foreground)]">
                {dropCards.length} card{dropCards.length === 1 ? "" : "s"}
              </span>
            )}
            {reportSaveStatus &&
              (dropCards.length > 0 ||
                markedHighlight ||
                markedCols.length > 0 ||
                minimalGraphs.length > 0) && (
              <span className="text-[11px] px-2 py-0.5 rounded-full bg-[var(--success)]/10 border border-[var(--success)]/30 text-[var(--success)] font-medium truncate max-w-[240px]">
                {reportSaveStatus}
              </span>
            )}
          </div>
          <div className="flex flex-wrap items-center gap-1.5 no-print">
            {criticalRowsCount > 0 && (
              <button
                onClick={onOpenBuyModal}
                className="px-2.5 py-1 rounded-lg border border-[var(--error)]/40 text-[var(--error)] font-medium cursor-pointer"
              >
                ⚠ Flagged ({criticalRowsCount})
              </button>
            )}
            {setMinimalGraphs && (
              <button
                type="button"
                onClick={addMinimalGraph}
                title="Create a new graph (add as many graphs as you need)"
                className="px-2.5 py-1 rounded-lg border border-[var(--primary)]/40 bg-[var(--primary)]/10 text-[var(--primary)] hover:bg-[var(--primary)]/20 text-xs font-semibold cursor-pointer"
              >
                {minimalGraphs.length > 0
                  ? `📊 + Add Graph (${minimalGraphs.length})`
                  : "📊 + Graph"}
              </button>
            )}
            <button
              type="button"
              onClick={onPrintReport}
              title="Download this report (filters row, cards row & graphs) as clean landscape PDF"
              className="px-2.5 py-1 rounded-lg border border-[var(--border)] font-semibold hover:border-[var(--primary)] cursor-pointer"
            >
              ⬇ Download PDF
            </button>
            {(dropCards.length > 0 || markedHighlight || minimalGraphs.length > 0) && (
              <button
                onClick={() => {
                  setDropCards([]);
                  setMarkedHighlight(null);
                  setMarkedCols([]);
                  setPickingGraphAxis?.(null);
                  setMinimalGraphs?.([]);
                }}
                className="px-2.5 py-1 rounded-lg border border-[var(--border)] text-[var(--muted-foreground)] hover:text-[var(--error)] cursor-pointer"
              >
                Clear
              </button>
            )}
          </div>
        </div>

        {/* Empty State vs Cards Stage */}
        {dropCards.length === 0 && !markedHighlight && minimalGraphs.length === 0 ? (
          <div
            className={`flex-1 min-h-[380px] rounded-2xl border-2 border-dashed flex flex-col items-center justify-center text-center p-6 space-y-2 transition-colors ${
              dragOver
                ? "drop-zone-active"
                : "border-[var(--border)] bg-white/30 text-[var(--muted-foreground)]"
            }`}
          >
            <div className="w-10 h-10 rounded-full liquid-pill flex items-center justify-center text-base text-[var(--foreground)]">
              <svg className="w-4 h-4" viewBox="0 0 24 24" fill="none" stroke="currentColor" strokeWidth="2" strokeLinecap="round" strokeLinejoin="round">
                <path d="M12 5v14M5 12l7 7 7-7" />
              </svg>
            </div>
            <div className="text-sm font-semibold text-[var(--foreground)]">
              Drop a Column Here
            </div>
            <p className="text-xs text-[var(--muted-foreground)] max-w-xs leading-relaxed">
              Drag any column header from the sheet and drop it here to see{" "}
              <strong>Total</strong>, <strong>Min</strong>, <strong>Max</strong> (with Row #),{" "}
              <strong>Average</strong>, or <strong>Critical Alert</strong>.
            </p>
          </div>
        ) : (
          <div className="flex-1 overflow-y-auto space-y-3">
            {minimalGraphs.length > 0 &&
              setMinimalGraphs &&
              minimalGraphs.map((g, gIdx) => {
                const gid = g.id || `graph_${gIdx + 1}`;
                return (
                  <MinimalGraphSection
                    key={gid}
                    graphNumber={gIdx + 1}
                    visibleCols={visibleCols}
                    rows={rows}
                    graph={g}
                    onChangeGraph={(next) => {
                      if (!next) {
                        setPickingGraphAxis?.((cur) =>
                          cur?.graphId === gid ? null : cur
                        );
                        setMinimalGraphs((prev) =>
                          prev.filter((item, i) => (item.id || `graph_${i + 1}`) !== gid)
                        );
                      } else {
                        setMinimalGraphs((prev) =>
                          prev.map((item, i) =>
                            (item.id || `graph_${i + 1}`) === gid ? next : item
                          )
                        );
                      }
                    }}
                    pickingAxis={
                      pickingGraphAxis?.graphId === gid ? pickingGraphAxis.slot : null
                    }
                    setPickingAxis={(slot) =>
                      setPickingGraphAxis?.(slot ? { graphId: gid, slot } : null)
                    }
                    pinnedRowIdx={pinnedRowIdx}
                    onMarkItem={(m) => setMarkedHighlight(m)}
                    onJumpToRow={onJumpToRow}
                    onOpenMergeModal={onOpenMergeModal}
                  />
                );
              })}

            {/* Separate MARKED REPORT Card at Top — Drop & Check only what you need */}
            {markedHighlight && markedReport && (
              <div
                data-pdf-section="marked"
                onDragOver={(e) => {
                  e.preventDefault();
                  e.stopPropagation();
                  setMarkedDragOver(true);
                }}
                onDragLeave={(e) => {
                  e.stopPropagation();
                  if (!e.currentTarget.contains(e.relatedTarget as Node)) {
                    setMarkedDragOver(false);
                  }
                }}
                onDrop={(e) => {
                  e.preventDefault();
                  e.stopPropagation();
                  setMarkedDragOver(false);
                  const colKey = e.dataTransfer.getData("text/plain");
                  if (colKey) addMarkedCol(colKey);
                }}
                className={`rounded-xl border-2 p-3 space-y-2.5 transition-colors ${
                  markedDragOver
                    ? "border-[var(--primary)] bg-[var(--primary)]/15"
                    : "border-[var(--primary)] bg-[var(--primary)]/5"
                }`}
              >
                <div className="flex flex-wrap items-center justify-between gap-2">
                  <div className="flex items-center gap-2 min-w-0 flex-wrap">
                    <span className="px-2 py-0.5 rounded-full bg-[var(--primary)] text-[var(--primary-foreground)] text-[10px] font-bold">
                      MARKED REPORT
                    </span>
                    <span className="font-semibold text-xs truncate">
                      {markedHighlight.matchVal === "__ALL__"
                        ? `All${markedHighlight.scope === "year" && markedHighlight.year !== "all" ? ` (${markedHighlight.year})` : ""}`
                        : markedHighlight.matchVal}
                    </span>
                    <span className="text-[11px] text-[var(--muted-foreground)]">
                      ({markedReport.matchCount} row{markedReport.matchCount === 1 ? "" : "s"} in{" "}
                      {markedHighlight.cardLabel})
                    </span>
                  </div>
                  <div className="flex items-center gap-1.5 no-print">
                    {markedCols.length > 0 && (
                      <button
                        onClick={() => setMarkedCols([])}
                        className="px-2 py-0.5 rounded border border-[var(--border)] bg-[var(--card)] text-[11px] hover:border-[var(--error)] hover:text-[var(--error)] cursor-pointer"
                        title="Remove all columns used in Marked Report"
                      >
                        ✕ All Columns
                      </button>
                    )}
                    <button
                      onClick={() => {
                        setMarkedHighlight(null);
                        setMarkedCols([]);
                      }}
                      className="px-2 py-0.5 rounded border border-[var(--border)] bg-[var(--card)] text-[11px] hover:border-[var(--error)] hover:text-[var(--error)] cursor-pointer"
                    >
                      Clear Mark ✕
                    </button>
                  </div>
                </div>

                {markedReport.summaries.length === 0 ? (
                  <div
                    className={`rounded-lg border-2 border-dashed p-4 text-center space-y-1 transition-colors ${
                      markedDragOver
                        ? "border-[var(--primary)] bg-[var(--card)]"
                        : "border-[var(--primary)]/40 bg-[var(--card)]/70"
                    }`}
                  >
                    <div className="font-semibold text-xs">
                      ⇣ Drop any column here for{" "}
                      {markedHighlight.matchVal === "__ALL__" ? "All Rows" : markedHighlight.matchVal}
                    </div>
                    <p className="text-[11px] text-[var(--muted-foreground)]">
                      Drag columns like Cost, Production, or Qty into this box to see Total, Avg, Min &amp; Max.
                    </p>
                  </div>
                ) : (
                  <div className="space-y-2">
                    {markedReport.summaries.some((s) => s.isNum) && (
                      <div className="border border-[var(--border)] rounded-lg overflow-hidden bg-[var(--card)]">
                        <table className="w-full text-left border-collapse text-xs">
                          <thead className="bg-[var(--background)] border-b border-[var(--border)] text-[10px] uppercase text-[var(--muted-foreground)]">
                            <tr>
                              <th className="px-2.5 py-1.5">Column</th>
                              <th className="px-2.5 py-1.5 text-right">Total</th>
                              <th className="px-2.5 py-1.5 text-right">Avg</th>
                              <th className="px-2.5 py-1.5 text-right">Min (Click Row)</th>
                              <th className="px-2.5 py-1.5 text-right">Max (Click Row)</th>
                              <th className="px-2 py-1.5 text-center w-8 no-print">✕</th>
                            </tr>
                          </thead>
                          <tbody className="divide-y divide-[var(--border)]">
                            {markedReport.summaries
                              .filter((s) => s.isNum)
                              .map((s) => (
                                <tr key={s.col.key}>
                                  <td className="px-2.5 py-1.5 font-medium">{s.col.label}</td>
                                  <td className="px-2.5 py-1.5 text-right font-mono font-bold">
                                    {s.count ? formatStatVal(s.total) : "—"}
                                  </td>
                                  <td className="px-2.5 py-1.5 text-right font-mono">
                                    {s.count ? formatStatVal(s.avg) : "—"}
                                  </td>
                                  <td className="px-2.5 py-1.5 text-right font-mono">
                                    {s.count && s.minRow > 0 ? (
                                      <button
                                        onClick={() => onJumpToRow(s.minRow - 1)}
                                        title={`Jump to Row ${s.minRow}`}
                                        className="inline-flex items-center gap-1 px-1.5 py-0.5 rounded hover:bg-[var(--primary)]/10 text-[var(--primary)] font-semibold cursor-pointer"
                                      >
                                        {formatStatVal(s.min)}{" "}
                                        <span className="text-[10px] opacity-75">R{s.minRow}</span>
                                      </button>
                                    ) : (
                                      "—"
                                    )}
                                  </td>
                                  <td className="px-2.5 py-1.5 text-right font-mono">
                                    {s.count && s.maxRow > 0 ? (
                                      <button
                                        onClick={() => onJumpToRow(s.maxRow - 1)}
                                        title={`Jump to Row ${s.maxRow}`}
                                        className="inline-flex items-center gap-1 px-1.5 py-0.5 rounded hover:bg-[var(--primary)]/10 text-[var(--primary)] font-semibold cursor-pointer"
                                      >
                                        {formatStatVal(s.max)}{" "}
                                        <span className="text-[10px] opacity-75">R{s.maxRow}</span>
                                      </button>
                                    ) : (
                                      "—"
                                    )}
                                  </td>
                                  <td className="px-2 py-1.5 text-center no-print">
                                    <button
                                      onClick={() =>
                                        setMarkedCols((prev) => prev.filter((k) => k !== s.col.key))
                                      }
                                      title={`Remove ${s.col.label} from Marked Report`}
                                      className="px-1.5 py-0.5 rounded text-[var(--muted-foreground)] hover:bg-[var(--error)]/10 hover:text-[var(--error)] font-bold cursor-pointer"
                                    >
                                      ✕
                                    </button>
                                  </td>
                                </tr>
                              ))}
                          </tbody>
                        </table>
                      </div>
                    )}

                    {markedReport.summaries
                      .filter((s) => !s.isNum)
                      .map((item) => (
                        <div
                          key={item.col.key}
                          className="rounded-lg border border-[var(--border)] bg-[var(--card)] p-2.5 space-y-1.5"
                        >
                          <div className="flex items-center justify-between gap-2">
                            <span className="font-semibold text-xs">{item.col.label}</span>
                            <button
                              onClick={() =>
                                setMarkedCols((prev) => prev.filter((k) => k !== item.col.key))
                              }
                              title="Remove column"
                              className="text-[var(--muted-foreground)] hover:text-[var(--error)] font-bold cursor-pointer no-print"
                            >
                              ✕
                            </button>
                          </div>
                          <div className="flex flex-wrap gap-1.5 text-[11px]">
                            {item.entries.length === 0 ? (
                              <span className="text-[var(--muted-foreground)]">No values</span>
                            ) : (
                              item.entries.slice(0, 12).map((ent, idx2) => (
                                <button
                                  key={`${ent.rowNum}-${idx2}`}
                                  onClick={() => onJumpToRow(ent.rowNum - 1)}
                                  className="px-2 py-0.5 rounded border border-[var(--border)] bg-[var(--background)] hover:border-[var(--primary)] cursor-pointer"
                                >
                                  {ent.val}{" "}
                                  <span className="font-mono text-[10px] text-[var(--primary)]">
                                    R{ent.rowNum}
                                  </span>
                                </button>
                              ))
                            )}
                          </div>
                        </div>
                      ))}

                    <div
                      className={`rounded border border-dashed px-2.5 py-1.5 text-center text-[11px] ${
                        markedDragOver
                          ? "border-[var(--primary)] text-[var(--primary)] font-semibold"
                          : "border-[var(--border)] text-[var(--muted-foreground)]"
                      }`}
                    >
                      + Drag another column into Marked Report
                    </div>
                  </div>
                )}
              </div>
            )}

            {/* Report Cards Row (All dropped cards arranged side-by-side in a clean row) */}
            <div
              data-pdf-section="cards"
              className="grid grid-cols-1 md:grid-cols-2 xl:grid-cols-3 gap-2.5"
            >
              {dropCards.map((card) => {
                if ((card as { kind?: string }).kind === "graph") return null;
                const col = visibleCols.find((c) => c.key === card.colKey);
                if (!col) return null;
                const isNum = col.type === "num";
                const hasDates = Boolean(dateCol) && years.length > 0;

                // Inline Drop-Time Chooser (1-click instant compute)
                if (card.configuring || !card.selectedMetrics.length) {
                  const numOpts: { k: StudioMetricKey; label: string }[] = [
                    { k: "total", label: "Total" },
                    { k: "min", label: "Min" },
                    { k: "max", label: "Max" },
                    { k: "avg", label: "Average" },
                    { k: "critical", label: "Critical Alert" },
                  ];
                  const catOpts: { k: StudioMetricKey; label: string }[] = [
                    { k: "uniqueList", label: "Unique Items (All)" },
                    { k: "count", label: "Row Count" },
                  ];
                  const opts = isNum ? numOpts : catOpts;
                  const allKeys: StudioMetricKey[] = isNum
                    ? ["total", "min", "max", "avg"]
                    : ["uniqueList", "count"];

                  return (
                    <div
                      key={card.id}
                      className="rounded-xl border-2 border-dashed border-[var(--primary)]/60 bg-[var(--background)]/75 p-3 space-y-2.5"
                    >
                      <div className="flex items-center justify-between gap-2">
                        <div className="flex items-center gap-1.5 min-w-0">
                          <span className="px-1.5 py-0.5 rounded bg-[var(--card)] border border-[var(--border)] text-[10px] font-mono text-[var(--muted-foreground)]">
                            {TYPE_BADGES[col.type] || "Aa"}
                          </span>
                          <span className="font-semibold text-xs truncate">{col.label}</span>
                        </div>
                        <button
                          onClick={() => removeDropCard(card)}
                          className="px-1.5 py-0.5 rounded text-xs text-[var(--muted-foreground)] hover:text-[var(--error)] cursor-pointer"
                          title="Cancel"
                        >
                          ✕
                        </button>
                      </div>

                      <div className="flex flex-wrap items-center gap-1.5 text-[11px]">
                        <button
                          onClick={() =>
                            updateCard(card.id, (c) => ({ ...c, scope: "full", year: "all" }))
                          }
                          className={`px-2.5 py-1 rounded-md border font-medium cursor-pointer ${
                            card.scope === "full"
                              ? "bg-[var(--primary)] text-[var(--primary-foreground)] border-[var(--primary)]"
                              : "bg-[var(--card)] border-[var(--border)] hover:border-[var(--primary)]"
                          }`}
                        >
                          Full
                        </button>
                        <button
                          disabled={!hasDates}
                          onClick={() =>
                            updateCard(card.id, (c) => ({ ...c, scope: "year" }))
                          }
                          title={hasDates ? "Break down year by year" : "No date column in this sheet"}
                          className={`px-2.5 py-1 rounded-md border font-medium ${
                            !hasDates
                              ? "opacity-40 cursor-not-allowed bg-[var(--card)] border-[var(--border)]"
                              : card.scope === "year"
                              ? "bg-[var(--primary)] text-[var(--primary-foreground)] border-[var(--primary)] cursor-pointer"
                              : "bg-[var(--card)] border-[var(--border)] hover:border-[var(--primary)] cursor-pointer"
                          }`}
                        >
                          Year-wise
                        </button>
                        {card.scope === "year" && hasDates && (
                          <select
                            value={card.year}
                            onChange={(e) =>
                              updateCard(card.id, (c) => ({ ...c, year: e.target.value }))
                            }
                            className="px-2 py-1 rounded-md border border-[var(--border)] bg-[var(--card)] cursor-pointer"
                          >
                            <option value="all">All Years</option>
                            {years.map((y) => (
                              <option key={y} value={y}>
                                Only {y}
                              </option>
                            ))}
                          </select>
                        )}
                      </div>

                      <div className="flex flex-wrap gap-1.5">
                        {opts.map((o) => (
                          <button
                            key={o.k}
                            onClick={() => pickMetrics(card.id, [o.k])}
                            className={`px-2.5 py-1.5 rounded-lg border text-xs font-medium cursor-pointer transition ${
                              o.k === "critical"
                                ? "border-[var(--error)]/50 text-[var(--error)] bg-[var(--card)] hover:bg-[var(--error)]/10"
                                : "border-[var(--border)] bg-[var(--card)] hover:border-[var(--primary)] hover:text-[var(--primary)]"
                            }`}
                          >
                            {o.label}
                          </button>
                        ))}
                        <button
                          onClick={() => pickMetrics(card.id, allKeys)}
                          className="px-2.5 py-1.5 rounded-lg border border-[var(--primary)]/50 bg-[var(--primary)]/10 text-[var(--primary)] text-xs font-semibold cursor-pointer hover:bg-[var(--primary)]/20"
                        >
                          All {allKeys.length}
                        </button>
                      </div>
                    </div>
                  );
                }

                // Configured Card Body
                const nonCritical = card.selectedMetrics.filter((m) => m !== "critical");
                const chosenTitle = card.selectedMetrics
                  .map((m) => METRIC_LABELS[m] || m)
                  .join(" + ");
                const scopeLabel =
                  card.scope === "year"
                    ? card.year === "all"
                      ? "Year-wise"
                      : `Year ${card.year}`
                    : "Full";
                const showCriticalBox =
                  isNum &&
                  (card.selectedMetrics.includes("critical") || card.critEnabled);
                const cardHits = cardHitMap.get(card.id) || 0;
                const isAlertRed = card.critEnabled && cardHits > 0;
                const isUpperOp = card.critOp === ">" || card.critOp === ">=";

                const singleStats = isNum
                  ? computeColumnStats(rows, visibleCols, col.key, card.scope, card.year)
                  : null;
                const uniqueAll = !isNum
                  ? getUniqueValueCounts(rows, visibleCols, col.key, card.scope, card.year)
                  : [];
                const uniqueTotal = uniqueAll.reduce((s, [, n]) => s + n, 0);

                return (
                  <div
                    key={card.id}
                    data-pdf-card="1"
                    className={`rounded-xl border p-3 space-y-2 transition ${
                      isAlertRed
                        ? "border-[var(--error)] bg-[var(--error)]/5"
                        : "border-[var(--border)] bg-[var(--background)]/60"
                    }`}
                  >
                    <div className="flex items-center justify-between gap-2">
                      <div className="flex items-center gap-1.5 min-w-0 flex-wrap">
                        <span className="px-1.5 py-0.5 rounded bg-[var(--card)] border border-[var(--border)] text-[10px] font-mono text-[var(--muted-foreground)]">
                          {TYPE_BADGES[col.type] || "Aa"}
                        </span>
                        <span className="font-semibold text-xs truncate">{col.label}</span>
                        <span className="px-1.5 py-0.5 rounded bg-[var(--primary)]/10 text-[var(--primary)] text-[10px] font-medium">
                          {scopeLabel} • {chosenTitle}
                        </span>
                      </div>
                      <div className="flex items-center gap-1 shrink-0 no-print">
                        <button
                          onClick={() =>
                            updateCard(card.id, (c) => ({ ...c, configuring: true }))
                          }
                          className="px-1.5 py-0.5 rounded border border-[var(--border)] bg-[var(--card)] text-[10px] font-medium hover:border-[var(--primary)] cursor-pointer"
                        >
                          Change
                        </button>
                        <button
                          onClick={() => removeDropCard(card)}
                          className="px-1.5 py-0.5 rounded text-xs text-[var(--muted-foreground)] hover:text-[var(--error)] cursor-pointer"
                          title="Remove card"
                        >
                          ✕
                        </button>
                      </div>
                    </div>

                    {/* Year-wise Breakdown Table or Full Summary */}
                    {card.scope === "year" && card.year === "all" && hasDates ? (
                      isNum && nonCritical.length > 0 ? (
                        <div className="border border-[var(--border)] rounded-lg overflow-hidden bg-[var(--card)]">
                          <table className="w-full text-left border-collapse text-xs">
                            <thead className="bg-[var(--background)] border-b border-[var(--border)] text-[10px] uppercase text-[var(--muted-foreground)]">
                              <tr>
                                <th className="px-2.5 py-1.5">Year</th>
                                {nonCritical.map((m) => (
                                  <th key={m} className="px-2.5 py-1.5 text-right">
                                    {METRIC_LABELS[m]}
                                  </th>
                                ))}
                              </tr>
                            </thead>
                            <tbody className="divide-y divide-[var(--border)]">
                              {years.map((yr) => {
                                const st = computeColumnStats(
                                  rows,
                                  visibleCols,
                                  col.key,
                                  "year",
                                  yr
                                );
                                if (!st) return null;
                                return (
                                  <tr key={yr}>
                                    <td className="px-2.5 py-1.5 font-mono font-semibold">
                                      {yr}
                                    </td>
                                    {nonCritical.map((m) => {
                                      const val =
                                        m === "total"
                                          ? st.total
                                          : m === "min"
                                          ? st.min
                                          : m === "max"
                                          ? st.max
                                          : st.avg;
                                      const rLinks =
                                        m === "min"
                                          ? st.minRows
                                          : m === "max"
                                          ? st.maxRows
                                          : [];
                                      return (
                                        <td
                                          key={m}
                                          className="px-2.5 py-1.5 text-right font-mono font-bold"
                                        >
                                          <div>{formatStatVal(val)}</div>
                                          {rLinks.length > 0 && (
                                            <div className="text-[10px] font-normal mt-0.5">
                                              {renderRowJumpLinks(rLinks)}
                                            </div>
                                          )}
                                        </td>
                                      );
                                    })}
                                  </tr>
                                );
                              })}
                            </tbody>
                          </table>
                        </div>
                      ) : !isNum && nonCritical.length > 0 ? (
                        <div className="space-y-2">
                          {years.map((yr) => {
                            const itemsYr = getUniqueValueCounts(
                              rows,
                              visibleCols,
                              col.key,
                              "year",
                              yr
                            );
                            const yrTot = itemsYr.reduce((s, [, n]) => s + n, 0);
                            return (
                              <div
                                key={yr}
                                className="rounded-lg border border-[var(--border)] bg-[var(--background)]/50 p-2 space-y-1.5"
                              >
                                <div className="flex items-center justify-between text-[11px] font-semibold">
                                  <span className="font-mono">{yr}</span>
                                  <span className="text-[var(--muted-foreground)]">
                                    {itemsYr.length} unique • {yrTot} rows
                                  </span>
                                </div>
                                {nonCritical.includes("uniqueList") &&
                                  renderClickableUniqueRows(col, itemsYr, yrTot, "year", yr)}
                              </div>
                            );
                          })}
                        </div>
                      ) : null
                    ) : isNum && nonCritical.length > 0 && singleStats ? (
                      <div
                        className={`grid ${
                          nonCritical.length === 1 ? "grid-cols-1" : "grid-cols-2"
                        } gap-2`}
                      >
                        {nonCritical.map((m) => {
                          const val =
                            m === "total"
                              ? singleStats.total
                              : m === "min"
                              ? singleStats.min
                              : m === "max"
                              ? singleStats.max
                              : singleStats.avg;
                          return (
                            <div
                              key={m}
                              className="rounded-lg border border-[var(--border)] bg-[var(--card)] px-3 py-2"
                            >
                              <div className="text-[10px] uppercase tracking-wide text-[var(--muted-foreground)] font-medium">
                                {scopeLabel} {METRIC_LABELS[m]}
                              </div>
                              <div className="text-lg font-bold font-mono mt-0.5 text-[var(--foreground)]">
                                {formatStatVal(val)}
                              </div>
                              <div className="text-[10px] text-[var(--muted-foreground)] mt-0.5 flex flex-wrap items-center gap-1">
                                {m === "min"
                                  ? renderRowJumpLinks(singleStats.minRows)
                                  : m === "max"
                                  ? renderRowJumpLinks(singleStats.maxRows)
                                  : `${singleStats.count} rows`}
                              </div>
                            </div>
                          );
                        })}
                      </div>
                    ) : !isNum && nonCritical.length > 0 ? (
                      <div className="space-y-2">
                        {nonCritical.includes("count") && (
                          <div className="rounded-lg border border-[var(--border)] bg-[var(--card)] px-3 py-2">
                            <div className="text-[10px] uppercase tracking-wide text-[var(--muted-foreground)] font-medium">
                              {scopeLabel} Row Count
                            </div>
                            <div className="text-lg font-bold font-mono mt-0.5">
                              {uniqueTotal}
                            </div>
                          </div>
                        )}
                        {nonCritical.includes("uniqueList") && (
                          <div className="space-y-1.5">
                            <div className="flex items-center justify-between text-[11px] text-[var(--muted-foreground)]">
                              <span>
                                <strong>{uniqueAll.length}</strong> unique ({uniqueTotal} rows)
                              </span>
                              <div className="flex items-center gap-2">
                                {col.type === "char" && (
                                  <button
                                    onClick={() => onOpenMergeModal(col.key)}
                                    className="text-[var(--link)] hover:underline font-medium cursor-pointer"
                                  >
                                    Merge Variants
                                  </button>
                                )}
                              </div>
                            </div>
                            {renderClickableUniqueRows(
                              col,
                              uniqueAll,
                              uniqueTotal,
                              card.scope,
                              card.year
                            )}
                          </div>
                        )}
                      </div>
                    ) : null}

                    {/* Critical Alert Rule Footer */}
                    {showCriticalBox && (
                      <div className="pt-2 border-t border-[var(--border)] space-y-1.5 text-[11px]">
                        <div className="flex flex-wrap items-center justify-between gap-2">
                          <label
                            className={`inline-flex items-center gap-1.5 cursor-pointer select-none font-medium ${
                              isAlertRed ? "text-[var(--error)]" : "text-[var(--success)]"
                            }`}
                          >
                            <input
                              type="checkbox"
                              checked={card.critEnabled}
                              onChange={(e) =>
                                updateCard(card.id, (c) => ({
                                  ...c,
                                  critEnabled: e.target.checked,
                                }))
                              }
                              className="rounded cursor-pointer accent-[var(--error)]"
                            />
                            <span>Critical Alert</span>
                          </label>
                          <div className="flex flex-wrap items-center gap-1">
                            <select
                              value={card.critOp}
                              onChange={(e) =>
                                updateCard(card.id, (c) => ({
                                  ...c,
                                  critOp: e.target.value as CritOp,
                                }))
                              }
                              className="px-1.5 py-0.5 rounded border border-[var(--border)] bg-[var(--card)] text-[11px] font-mono cursor-pointer"
                            >
                              <option value="<">&lt; Below</option>
                              <option value="<=">&le; At/Below</option>
                              <option value=">">&gt; Above</option>
                              <option value=">=">&ge; At/Above</option>
                            </select>
                            {critCol && (
                              <select
                                value={card.critMode}
                                onChange={(e) =>
                                  updateCard(card.id, (c) => ({
                                    ...c,
                                    critMode: e.target.value as CritMode,
                                    critColKey: critCol.key,
                                  }))
                                }
                                className="px-1.5 py-0.5 rounded border border-[var(--border)] bg-[var(--card)] text-[11px] cursor-pointer"
                              >
                                <option value="col">{critCol.label} (Col)</option>
                                <option value="fixed">Custom #</option>
                              </select>
                            )}
                            {(card.critMode === "fixed" || !critCol) && (
                              <input
                                type="number"
                                step="any"
                                value={card.critThreshold}
                                onChange={(e) =>
                                  updateCard(card.id, (c) => ({
                                    ...c,
                                    critThreshold: Number(e.target.value) || 0,
                                  }))
                                }
                                className="w-20 px-1.5 py-0.5 rounded border border-[var(--border)] bg-[var(--card)] font-mono text-[11px]"
                              />
                            )}
                          </div>
                        </div>

                        {card.critEnabled &&
                          (isAlertRed ? (
                            <div className="flex items-center justify-between gap-2 px-2 py-1 rounded bg-[var(--error)]/10 border border-[var(--error)]/40 text-[var(--error)]">
                              <span className="font-semibold">
                                {cardHits} row(s) {isUpperOp ? "above" : "below"}{" "}
                                {card.critMode === "col" && critCol
                                  ? critCol.label
                                  : card.critThreshold}{" "}
                                (red on sheet)
                              </span>
                              <button
                                onClick={onOpenBuyModal}
                                className="underline font-bold cursor-pointer"
                              >
                                {hasStockBuyHits ? "Want to buy?" : "View rows"}
                              </button>
                            </div>
                          ) : (
                            <div className="px-2 py-1 rounded bg-[var(--success)]/10 border border-[var(--success)]/30 text-[var(--success)]">
                              0 rows match ({card.critOp}{" "}
                              {card.critMode === "col" && critCol
                                ? critCol.label
                                : card.critThreshold}
                              )
                            </div>
                          ))}
                      </div>
                    )}
                  </div>
                );
              })}
            </div>

            <div
              className={`rounded-lg border border-dashed px-3 py-2 text-center text-[11px] transition-colors ${
                dragOver
                  ? "drop-zone-active font-semibold"
                  : "border-[var(--border)] text-[var(--muted-foreground)]"
              }`}
            >
              + Drag another column header here
            </div>
          </div>
        )}

        {/* Bottom ("Last") of Report: Go to Looker Studio for More Analysis */}
        {googleFileId && (
          <div className="mt-2 pt-3 border-t border-[var(--border)] flex flex-wrap items-center justify-between gap-2 no-print">
            <div className="text-[11px] text-[var(--muted-foreground)]">
              <strong className="text-[var(--foreground)]">Need deeper BI charts?</strong>{" "}
              {lookerStudioUrl
                ? "Linked Looker Studio report is ready."
                : "Auto-connect this Google Sheet in Looker Studio."}
            </div>
            <div className="inline-flex items-center rounded-full liquid-pill overflow-hidden">
              <a
                href={
                  lookerStudioUrl?.trim() ||
                  `https://lookerstudio.google.com/reporting/create?ds.ds0.connector=googleSheets&ds.ds0.spreadsheetId=${encodeURIComponent(
                    googleFileId
                  )}`
                }
                target="_blank"
                rel="noopener noreferrer"
                title={
                  lookerStudioUrl
                    ? "Jump to saved Looker Studio analysis report"
                    : "Open Looker Studio connected to this Google Sheet"
                }
                className="px-3.5 py-1.5 text-[11px] font-semibold text-[var(--link)] hover:bg-[var(--primary)]/10 inline-flex items-center gap-1.5"
              >
                <span>Go to Looker Studio for More Analysis</span>
                <span>↗</span>
              </a>
              {canEditWb && onOpenLookerModal && (
                <button
                  type="button"
                  onClick={onOpenLookerModal}
                  title="Set or edit saved Looker Studio Report URL"
                  className="px-2.5 py-1.5 border-l border-[var(--border)] text-[11px] text-[var(--muted-foreground)] hover:text-[var(--foreground)] cursor-pointer"
                >
                  🔗
                </button>
              )}
            </div>
          </div>
        )}
      </div>
    </aside>
  );
}
