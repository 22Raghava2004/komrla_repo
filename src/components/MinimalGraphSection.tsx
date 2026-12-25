"use client";

import React, { useEffect, useMemo, useState } from "react";
import { parseSheetNum } from "@/lib/formulaEngine";
import {
  findDateCol,
  findPrimaryLabelCol,
  formatStatVal,
  getAvailableYears,
  getUniqueValueCounts,
  toIsoDateStr,
  type MarkedHighlight,
} from "@/lib/studioEngine";
import type {
  ColumnDef,
  GraphFilterCard,
  MinimalGraphState,
  SheetRow,
} from "@/types/sheet";

export type GraphAxisSlot = "x" | "y" | "start" | "end" | "label";

export function getDefaultSpanKeys(columns: ColumnDef[]): {
  startKey: string;
  endKey: string;
} {
  const dateCols = columns.filter((c) => !c.virtual && c.type === "date");
  if (dateCols.length < 2) {
    return { startKey: dateCols[0]?.key || "", endKey: "" };
  }
  const startC =
    dateCols.find((c) => /fixed|order|start|from/i.test(`${c.key} ${c.label}`)) ||
    dateCols[0];
  const endC =
    dateCols.find(
      (c) => c !== startC && /removed|deliver|end|to/i.test(`${c.key} ${c.label}`)
    ) || dateCols[1];
  return { startKey: startC.key, endKey: endC.key };
}

function computeRowSpan(
  row: SheetRow,
  startKey: string,
  endKey: string
): { startIso: string; endIso: string; days: number } | null {
  if (!startKey || !endKey) return null;
  const sIso = toIsoDateStr(row[startKey]);
  const eIso = toIsoDateStr(row[endKey]);
  if (!sIso || !eIso) return null;
  const ms = Date.parse(eIso) - Date.parse(sIso);
  if (!Number.isFinite(ms)) return null;
  return { startIso: sIso, endIso: eIso, days: Math.round(ms / 86400000) };
}

function resolveAxisCandidates(
  slot: GraphAxisSlot,
  visibleCols: ColumnDef[],
  hasSpanPair: boolean,
  query: string
): { key: string; label: string }[] {
  const q = query.trim().toLowerCase();
  let pool: { key: string; label: string }[] = visibleCols.map((c) => ({
    key: c.key,
    label: c.label,
  }));

  if (slot === "y") {
    const nums = visibleCols
      .filter((c) => c.type === "num")
      .map((c) => ({ key: c.key, label: c.label }));
    const others = visibleCols
      .filter((c) => c.type !== "num")
      .map((c) => ({ key: c.key, label: c.label }));
    pool = [
      ...nums,
      ...(hasSpanPair ? [{ key: "__span__", label: "Span (Days)" }] : []),
      { key: "__count__", label: "Row Count" },
      ...others,
    ];
  } else if (slot === "start" || slot === "end") {
    const dates = visibleCols
      .filter((c) => c.type === "date")
      .map((c) => ({ key: c.key, label: c.label }));
    const others = visibleCols
      .filter((c) => c.type !== "date")
      .map((c) => ({ key: c.key, label: c.label }));
    pool = [...dates, ...others];
  }

  if (!q) return pool.slice(0, 7);
  const starts = pool.filter((c) => c.label.toLowerCase().startsWith(q));
  const includes = pool.filter(
    (c) =>
      !c.label.toLowerCase().startsWith(q) &&
      (c.label.toLowerCase().includes(q) || c.key.toLowerCase().includes(q))
  );
  return [...starts, ...includes].slice(0, 7);
}

function AxisDropOrTypeInput({
  slot,
  prefix,
  displayLabel,
  placeholder,
  visibleCols,
  hasSpanPair,
  isArmed,
  onToggleArm,
  onSelectCol,
}: {
  slot: GraphAxisSlot;
  prefix: string;
  displayLabel: string;
  placeholder: string;
  visibleCols: ColumnDef[];
  hasSpanPair: boolean;
  isArmed: boolean;
  onToggleArm: () => void;
  onSelectCol: (colKey: string) => void;
}) {
  const [editing, setEditing] = useState(false);
  const [query, setQuery] = useState(displayLabel);

  useEffect(() => {
    if (!editing) setQuery(displayLabel);
  }, [displayLabel, editing]);

  const matches = useMemo(
    () =>
      resolveAxisCandidates(
        slot,
        visibleCols,
        hasSpanPair,
        editing ? query : ""
      ),
    [slot, visibleCols, hasSpanPair, editing, query]
  );

  return (
    <div className="relative">
      <div
        onDragOver={(e) => {
          e.preventDefault();
          e.stopPropagation();
        }}
        onDrop={(e) => {
          e.preventDefault();
          e.stopPropagation();
          const colKey = e.dataTransfer.getData("text/plain");
          if (colKey) {
            onSelectCol(colKey);
            setEditing(false);
          }
        }}
        className={`inline-flex items-center gap-1 px-2 py-1 rounded-lg border transition ${
          isArmed
            ? "border-[var(--primary)] ring-2 ring-[var(--primary)]/30 bg-[var(--primary)]/10"
            : "border-dashed border-[var(--border)] bg-[var(--card)]"
        }`}
      >
        <button
          type="button"
          onClick={onToggleArm}
          title="Click then pick a sheet header, or drag/type column name"
          className="text-[var(--muted-foreground)] hover:text-[var(--primary)] font-semibold cursor-pointer"
        >
          {prefix}:
        </button>
        <input
          type="text"
          value={editing ? query : displayLabel}
          onFocus={(e) => {
            setEditing(true);
            setQuery("");
            e.currentTarget.select();
          }}
          onChange={(e) => {
            setEditing(true);
            setQuery(e.target.value);
          }}
          onKeyDown={(e) => {
            if (e.key === "Enter" || e.key === "Tab") {
              if (matches.length > 0) {
                if (e.key === "Enter") e.preventDefault();
                onSelectCol(matches[0].key);
                setEditing(false);
                e.currentTarget.blur();
              }
            } else if (e.key === "Escape") {
              setEditing(false);
              setQuery(displayLabel);
              e.currentTarget.blur();
            }
          }}
          onBlur={() => {
            setTimeout(() => {
              setEditing(false);
              setQuery(displayLabel);
            }, 140);
          }}
          placeholder={placeholder}
          className="w-24 bg-transparent font-semibold text-[11px] focus:outline-none"
        />
      </div>
      {editing && query.trim().length > 0 && (
        <div className="absolute left-0 top-full mt-1 z-30 bg-[var(--card)] border border-[var(--border)] rounded-lg shadow-lg p-1.5 flex flex-wrap gap-1 min-w-[200px]">
          {matches.length === 0 ? (
            <span className="text-[10px] text-[var(--muted-foreground)] px-1">
              No matching column
            </span>
          ) : (
            matches.map((m, idx) => (
              <button
                key={m.key}
                type="button"
                onMouseDown={(e) => {
                  e.preventDefault();
                  onSelectCol(m.key);
                  setEditing(false);
                }}
                className={`px-2 py-0.5 rounded border text-[10px] font-medium cursor-pointer ${
                  idx === 0
                    ? "border-[var(--primary)] bg-[var(--primary)]/15 text-[var(--primary)] font-semibold"
                    : "border-[var(--border)] bg-[var(--background)] hover:border-[var(--primary)]"
                }`}
              >
                {m.label}
              </button>
            ))
          )}
        </div>
      )}
    </div>
  );
}

interface PlotPoint {
  label: string;
  value: number;
  title: string;
  rowIdx0?: number;
  isPinned?: boolean;
  isMax?: boolean;
  isMin?: boolean;
  onClick?: () => void;
}

function SvgBarPlot({
  points,
  xAxisTitle,
  yAxisTitle,
}: {
  points: PlotPoint[];
  xAxisTitle: string;
  yAxisTitle: string;
}) {
  if (points.length === 0) {
    return (
      <div className="py-6 text-center text-[11px] text-[var(--muted-foreground)]">
        No matching rows to plot.
      </div>
    );
  }
  const padL = 64,
    padR = 56,
    padT = 26,
    padB = 56,
    H = 216;
  const W = Math.max(540, padL + padR + points.length * 48);
  const plotW = W - padL - padR,
    plotH = H - padT - padB;
  const maxVal = Math.max(...points.map((d) => Math.max(0, d.value)), 1);
  const avgVal = points.reduce((s, d) => s + Math.max(0, d.value), 0) / points.length;
  const avgY = padT + plotH - (avgVal / maxVal) * plotH;
  const step = plotW / points.length;
  const barW = Math.max(14, Math.min(28, step * 0.56));

  return (
    <div className="w-full overflow-x-auto pb-1">
      <svg
        viewBox={`0 0 ${W} ${H}`}
        className="h-52 select-none"
        style={{ width: points.length > 10 ? `${W}px` : "100%", minWidth: "100%" }}
      >
        <text
          x={12}
          y={padT + plotH / 2}
          textAnchor="middle"
          fontSize="8.5"
          fontWeight="700"
          fill="currentColor"
          opacity={0.72}
          transform={`rotate(-90 12 ${padT + plotH / 2})`}
        >
          Y: {yAxisTitle.slice(0, 22)}
        </text>
        <text
          x={padL + plotW / 2}
          y={H - 5}
          textAnchor="middle"
          fontSize="8.5"
          fontWeight="700"
          fill="currentColor"
          opacity={0.72}
        >
          X: {xAxisTitle.slice(0, 34)}
        </text>
        <line
          x1={padL}
          y1={padT + plotH / 2}
          x2={W - padR}
          y2={padT + plotH / 2}
          stroke="currentColor"
          strokeOpacity={0.1}
          strokeDasharray="3 3"
        />
        <line
          x1={padL}
          y1={avgY}
          x2={W - padR}
          y2={avgY}
          stroke="currentColor"
          strokeOpacity={0.45}
          strokeDasharray="4 3"
        />
        <text
          x={W - padR + 5}
          y={avgY + 3}
          textAnchor="start"
          fontSize="8"
          fontWeight="600"
          fill="currentColor"
          opacity={0.7}
        >
          Avg {formatStatVal(avgVal)}
        </text>
        <line
          x1={padL}
          y1={padT + plotH}
          x2={W - padR}
          y2={padT + plotH}
          stroke="currentColor"
          strokeOpacity={0.48}
          strokeWidth={1.5}
        />
        <line
          x1={padL}
          y1={padT - 4}
          x2={padL}
          y2={padT + plotH}
          stroke="currentColor"
          strokeOpacity={0.48}
          strokeWidth={1.5}
        />
        <text x={padL - 6} y={padT + 8} textAnchor="end" fontSize="9" fill="currentColor" opacity={0.55}>
          {formatStatVal(maxVal)}
        </text>
        <text
          x={padL - 6}
          y={padT + plotH / 2 + 3}
          textAnchor="end"
          fontSize="8.5"
          fill="currentColor"
          opacity={0.45}
        >
          {formatStatVal(maxVal / 2)}
        </text>
        <text x={padL - 6} y={padT + plotH} textAnchor="end" fontSize="9" fill="currentColor" opacity={0.55}>
          0
        </text>
        {points.map((d, i) => {
          const bh = Math.max(3, (Math.max(0, d.value) / maxVal) * plotH);
          const x = padL + i * step + (step - barW) / 2;
          const y = padT + plotH - bh;
          const fill = d.isPinned
            ? "#d97706"
            : d.isMax
            ? "#059669"
            : d.isMin
            ? "#8b5cf6"
            : "#3b82f6";
          return (
            <g
              key={`${d.label}_${i}`}
              onClick={d.onClick}
              style={{ cursor: d.onClick ? "pointer" : "default" }}
            >
              <title>{d.title}</title>
              <rect
                x={x}
                y={y}
                width={barW}
                height={bh}
                rx={6}
                fill={fill}
                fillOpacity={d.isPinned ? 1 : 0.9}
                stroke={d.isPinned ? "var(--foreground)" : "none"}
                strokeWidth={d.isPinned ? 1.6 : 0}
              />
              <text
                x={x + barW / 2}
                y={padT + plotH + 13}
                textAnchor="middle"
                fontSize="8.5"
                fontWeight={d.isPinned ? "700" : "400"}
                fill="currentColor"
                opacity={d.isPinned ? 1 : 0.72}
              >
                {d.label.slice(0, 9)}
              </text>
              <text
                x={x + barW / 2}
                y={Math.max(12, y - 5)}
                textAnchor="middle"
                fontSize="8"
                fontWeight="600"
                fill="currentColor"
                opacity={d.isPinned || d.isMax || d.isMin || points.length <= 16 ? 0.95 : 0.7}
              >
                {formatStatVal(d.value)}
              </text>
            </g>
          );
        })}
      </svg>
    </div>
  );
}

function SvgLinePlot({
  points,
  xAxisTitle,
  yAxisTitle,
}: {
  points: PlotPoint[];
  xAxisTitle: string;
  yAxisTitle: string;
}) {
  if (points.length < 2) {
    return (
      <SvgBarPlot
        points={points}
        xAxisTitle={xAxisTitle}
        yAxisTitle={yAxisTitle}
      />
    );
  }
  const padL = 64,
    padR = 56,
    padT = 24,
    padB = 56,
    H = 216;
  const W = Math.max(540, padL + padR + points.length * 48);
  const plotW = W - padL - padR,
    plotH = H - padT - padB;
  const maxVal = Math.max(...points.map((d) => Math.max(0, d.value)), 1);
  const avgVal = points.reduce((s, d) => s + Math.max(0, d.value), 0) / points.length;
  const avgY = padT + plotH - (avgVal / maxVal) * plotH;
  const pts = points.map((d, i) => ({
    ...d,
    x: padL + (i / Math.max(1, points.length - 1)) * plotW,
    y: padT + plotH - (Math.max(0, d.value) / maxVal) * plotH,
  }));
  const linePath = pts
    .map((p, i) => `${i === 0 ? "M" : "L"}${p.x.toFixed(1)},${p.y.toFixed(1)}`)
    .join(" ");
  const areaPath = `${linePath} L${pts[pts.length - 1].x.toFixed(1)},${(
    padT + plotH
  ).toFixed(1)} L${pts[0].x.toFixed(1)},${(padT + plotH).toFixed(1)} Z`;

  return (
    <div className="w-full overflow-x-auto pb-1">
      <svg
        viewBox={`0 0 ${W} ${H}`}
        className="h-52 select-none"
        style={{ width: points.length > 10 ? `${W}px` : "100%", minWidth: "100%" }}
      >
        <text
          x={12}
          y={padT + plotH / 2}
          textAnchor="middle"
          fontSize="8.5"
          fontWeight="700"
          fill="currentColor"
          opacity={0.72}
          transform={`rotate(-90 12 ${padT + plotH / 2})`}
        >
          Y: {yAxisTitle.slice(0, 22)}
        </text>
        <text
          x={padL + plotW / 2}
          y={H - 5}
          textAnchor="middle"
          fontSize="8.5"
          fontWeight="700"
          fill="currentColor"
          opacity={0.72}
        >
          X: {xAxisTitle.slice(0, 34)}
        </text>
        <line
          x1={padL}
          y1={padT + plotH / 2}
          x2={W - padR}
          y2={padT + plotH / 2}
          stroke="currentColor"
          strokeOpacity={0.1}
          strokeDasharray="3 3"
        />
        <line
          x1={padL}
          y1={avgY}
          x2={W - padR}
          y2={avgY}
          stroke="currentColor"
          strokeOpacity={0.45}
          strokeDasharray="4 3"
        />
        <text
          x={W - padR + 5}
          y={avgY + 3}
          textAnchor="start"
          fontSize="8"
          fontWeight="600"
          fill="currentColor"
          opacity={0.7}
        >
          Avg {formatStatVal(avgVal)}
        </text>
        <line
          x1={padL}
          y1={padT + plotH}
          x2={W - padR}
          y2={padT + plotH}
          stroke="currentColor"
          strokeOpacity={0.48}
          strokeWidth={1.5}
        />
        <line
          x1={padL}
          y1={padT - 4}
          x2={padL}
          y2={padT + plotH}
          stroke="currentColor"
          strokeOpacity={0.48}
          strokeWidth={1.5}
        />
        <text x={padL - 6} y={padT + 8} textAnchor="end" fontSize="9" fill="currentColor" opacity={0.55}>
          {formatStatVal(maxVal)}
        </text>
        <text
          x={padL - 6}
          y={padT + plotH / 2 + 3}
          textAnchor="end"
          fontSize="8.5"
          fill="currentColor"
          opacity={0.45}
        >
          {formatStatVal(maxVal / 2)}
        </text>
        <text x={padL - 6} y={padT + plotH} textAnchor="end" fontSize="9" fill="currentColor" opacity={0.55}>
          0
        </text>
        <path d={areaPath} fill="#3b82f6" fillOpacity={0.12} />
        <path
          d={linePath}
          fill="none"
          stroke="#3b82f6"
          strokeWidth={2.5}
          strokeLinecap="round"
          strokeLinejoin="round"
        />
        {pts.map((p, idx) => (
          <g
            key={`${p.label}_${idx}`}
            onClick={p.onClick}
            style={{ cursor: p.onClick ? "pointer" : "default" }}
          >
            <title>{p.title}</title>
            <circle
              cx={p.x}
              cy={p.y}
              r={p.isPinned ? 6 : p.isMax || p.isMin ? 5 : 4}
              fill={
                p.isPinned
                  ? "#d97706"
                  : p.isMax
                  ? "#059669"
                  : p.isMin
                  ? "#8b5cf6"
                  : "#3b82f6"
              }
              stroke="#ffffff"
              strokeWidth={1.6}
            />
            <text
              x={p.x}
              y={padT + plotH + 14}
              textAnchor="middle"
              fontSize="8.5"
              fontWeight={p.isPinned ? "700" : "400"}
              fill="currentColor"
              opacity={p.isPinned ? 1 : 0.72}
            >
              {p.label.slice(0, 9)}
            </text>
          </g>
        ))}
      </svg>
    </div>
  );
}

interface SpanBarItem {
  rowIdx0: number;
  label: string;
  startIso: string;
  endIso: string;
  days: number;
  yVal: number;
  isMax?: boolean;
  isMin?: boolean;
  extra?: string;
}

/**
 * Equal-Width From->To Date Range on X-axis (with Days shown) vs Production/Metric on Y-axis.
 */
function SvgRangeVsYChart({
  spans,
  pinnedRowIdx,
  yAxisTitle,
  xAxisTitle,
  onJumpToRow,
}: {
  spans: SpanBarItem[];
  pinnedRowIdx: number | null;
  yAxisTitle: string;
  xAxisTitle: string;
  onJumpToRow: (rowIdx0: number) => void;
}) {
  if (spans.length === 0) {
    return (
      <div className="py-6 text-center text-[11px] text-[var(--muted-foreground)]">
        Pick From Date, To Date &amp; Y column (or adjust filters) to plot date-range spans.
      </div>
    );
  }
  const padL = 64,
    padR = 58,
    padT = 26,
    padB = 64,
    H = 242;
  const W = Math.max(560, padL + padR + spans.length * 76);
  const plotW = W - padL - padR,
    plotH = H - padT - padB;
  const maxVal = Math.max(...spans.map((s) => Math.max(0, s.yVal)), 1);
  const avgVal = spans.reduce((s, d) => s + Math.max(0, d.yVal), 0) / spans.length;
  const avgY = padT + plotH - (avgVal / maxVal) * plotH;
  const step = plotW / spans.length;
  const barW = 26;

  const fmtShort = (iso: string) => {
    const m = iso.match(/^(\d{4})-(\d{2})-(\d{2})/);
    return m ? `${m[3]}/${m[2]}/${m[1].slice(2)}` : iso.slice(0, 8);
  };

  return (
    <div className="w-full overflow-x-auto pb-1">
      <svg
        viewBox={`0 0 ${W} ${H}`}
        className="h-60 select-none"
        style={{ width: spans.length > 6 ? `${W}px` : "100%", minWidth: "100%" }}
      >
        <text
          x={12}
          y={padT + plotH / 2}
          textAnchor="middle"
          fontSize="8.5"
          fontWeight="700"
          fill="currentColor"
          opacity={0.72}
          transform={`rotate(-90 12 ${padT + plotH / 2})`}
        >
          Y: {yAxisTitle.slice(0, 22)}
        </text>
        <text
          x={padL + plotW / 2}
          y={H - 5}
          textAnchor="middle"
          fontSize="8.5"
          fontWeight="700"
          fill="currentColor"
          opacity={0.72}
        >
          X: {xAxisTitle.slice(0, 42)} (Uniform Bar Width)
        </text>
        <text x={padL - 6} y={padT + 8} textAnchor="end" fontSize="9" fill="currentColor" opacity={0.6}>
          {formatStatVal(maxVal)}
        </text>
        <text
          x={padL - 6}
          y={padT + plotH / 2 + 3}
          textAnchor="end"
          fontSize="8.5"
          fill="currentColor"
          opacity={0.45}
        >
          {formatStatVal(maxVal / 2)}
        </text>
        <text x={padL - 6} y={padT + plotH} textAnchor="end" fontSize="9" fill="currentColor" opacity={0.6}>
          0
        </text>
        <line
          x1={padL}
          y1={padT + plotH / 2}
          x2={W - padR}
          y2={padT + plotH / 2}
          stroke="currentColor"
          strokeOpacity={0.1}
          strokeDasharray="3 3"
        />
        <line
          x1={padL}
          y1={avgY}
          x2={W - padR}
          y2={avgY}
          stroke="currentColor"
          strokeOpacity={0.45}
          strokeDasharray="4 3"
        />
        <text
          x={W - padR + 5}
          y={avgY + 3}
          textAnchor="start"
          fontSize="8"
          fontWeight="600"
          fill="currentColor"
          opacity={0.7}
        >
          Avg {formatStatVal(avgVal)}
        </text>
        <line x1={padL} y1={padT - 4} x2={padL} y2={padT + plotH} stroke="currentColor" strokeOpacity={0.48} strokeWidth={1.5} />
        <line
          x1={padL}
          y1={padT + plotH}
          x2={W - padR}
          y2={padT + plotH}
          stroke="currentColor"
          strokeOpacity={0.48}
          strokeWidth={1.5}
        />
        {spans.map((it, idx) => {
          const bh = Math.max(4, (Math.max(0, it.yVal) / maxVal) * plotH);
          const x = padL + idx * step + (step - barW) / 2;
          const y = padT + plotH - bh;
          const isPinned = pinnedRowIdx === it.rowIdx0;
          const fill = isPinned
            ? "#d97706"
            : it.isMax
            ? "#059669"
            : it.isMin
            ? "#8b5cf6"
            : "#3b82f6";
          const dateRangeTxt = `${fmtShort(it.startIso)}→${fmtShort(it.endIso)}`;
          return (
            <g
              key={`${it.rowIdx0}_${idx}`}
              onClick={() => onJumpToRow(it.rowIdx0)}
              style={{ cursor: "pointer" }}
            >
              <title>
                {`Row ${it.rowIdx0 + 1} • ${it.label}: ${it.startIso} → ${it.endIso} (${it.days} days) • ${yAxisTitle}: ${formatStatVal(it.yVal)} — click to highlight / unhighlight`}
              </title>
              <rect
                x={x}
                y={y}
                width={barW}
                height={bh}
                rx={5}
                fill={fill}
                fillOpacity={isPinned ? 1 : 0.9}
                stroke={isPinned ? "var(--foreground)" : "none"}
                strokeWidth={isPinned ? 1.6 : 0}
              />
              <text
                x={x + barW / 2}
                y={Math.max(12, y - 5)}
                textAnchor="middle"
                fontSize="8.5"
                fontWeight="700"
                fill="currentColor"
              >
                {formatStatVal(it.yVal)}
                {it.isMax ? "★" : it.isMin ? "▼" : ""}
              </text>
              <text
                x={x + barW / 2}
                y={padT + plotH + 13}
                textAnchor="middle"
                fontSize="7.5"
                fontWeight="600"
                fill="currentColor"
                opacity={isPinned ? 1 : 0.85}
              >
                {dateRangeTxt}
              </text>
              <text
                x={x + barW / 2}
                y={padT + plotH + 24}
                textAnchor="middle"
                fontSize="7.5"
                fontWeight="700"
                fill="var(--primary)"
              >
                {it.days}d • R{it.rowIdx0 + 1}
              </text>
              <text
                x={x + barW / 2}
                y={padT + plotH + 35}
                textAnchor="middle"
                fontSize="7"
                fill="currentColor"
                opacity={0.62}
              >
                {it.label.slice(0, 11)}
              </text>
            </g>
          );
        })}
      </svg>
    </div>
  );
}

function SvgTimespanPlot({
  spans,
  pinnedRowIdx,
  maxDays,
  minDays,
  swapAxes = false,
  onJumpToRow,
}: {
  spans: SpanBarItem[];
  pinnedRowIdx: number | null;
  maxDays: number;
  minDays: number;
  swapAxes?: boolean;
  onJumpToRow: (rowIdx0: number) => void;
}) {
  if (spans.length === 0) {
    return (
      <div className="py-6 text-center text-[11px] text-[var(--muted-foreground)]">
        Pick Start &amp; End date columns (or adjust filters) to plot timespans.
      </div>
    );
  }
  const items = spans;
  const minMs = Math.min(...items.map((s) => Date.parse(s.startIso)));
  const maxMs = Math.max(...items.map((s) => Date.parse(s.endIso)));
  const rangeMs = Math.max(86400000, maxMs - minMs);
  const minIso = new Date(minMs).toISOString().slice(0, 10);
  const midIso = new Date(minMs + rangeMs / 2).toISOString().slice(0, 10);
  const maxIso = new Date(maxMs).toISOString().slice(0, 10);

  if (swapAxes) {
    // Swapped X/Y: X = Rows / Labels, Y = Time (Start -> End bottom to top)
    const padL = 68,
      padR = 16,
      padT = 18,
      padB = 46,
      H = 225;
    const W = Math.max(520, padL + padR + items.length * 46);
    const plotW = W - padL - padR,
      plotH = H - padT - padB;
    const step = plotW / items.length;
    const barW = Math.max(12, Math.min(28, step * 0.62));
    return (
      <div className="w-full overflow-x-auto pb-1">
        <svg
          viewBox={`0 0 ${W} ${H}`}
          className="h-56 select-none"
          style={{ width: items.length > 10 ? `${W}px` : "100%", minWidth: "100%" }}
        >
          <text x={padL - 6} y={padT + 8} textAnchor="end" fontSize="8" fill="currentColor" opacity={0.65}>
            {maxIso}
          </text>
          <text x={padL - 6} y={padT + plotH / 2 + 3} textAnchor="end" fontSize="8" fill="currentColor" opacity={0.5}>
            {midIso}
          </text>
          <text x={padL - 6} y={padT + plotH} textAnchor="end" fontSize="8" fill="currentColor" opacity={0.65}>
            {minIso}
          </text>
          <line
            x1={padL}
            y1={padT + plotH / 2}
            x2={W - padR}
            y2={padT + plotH / 2}
            stroke="currentColor"
            strokeOpacity={0.08}
            strokeDasharray="3 3"
          />
          <line x1={padL} y1={padT} x2={padL} y2={padT + plotH} stroke="currentColor" strokeOpacity={0.2} />
          <line x1={padL} y1={padT + plotH} x2={W - padR} y2={padT + plotH} stroke="currentColor" strokeOpacity={0.2} />
          {items.map((it, idx) => {
            const x = padL + idx * step + (step - barW) / 2;
            const startFrac = (Date.parse(it.startIso) - minMs) / rangeMs;
            const endFrac = (Date.parse(it.endIso) - minMs) / rangeMs;
            const yStart = padT + plotH - startFrac * plotH;
            const yEnd = padT + plotH - endFrac * plotH;
            const barH = Math.max(8, yStart - yEnd);
            const barTop = Math.min(yStart - 8, yEnd);
            const isPinned = pinnedRowIdx === it.rowIdx0;
            const isMax = maxDays > 0 && it.days === maxDays;
            const isMin = it.days === minDays && maxDays !== minDays;
            const barFill = isPinned
              ? "#d97706"
              : isMax
              ? "#059669"
              : isMin
              ? "#8b5cf6"
              : "#3b82f6";
            return (
              <g
                key={`${it.rowIdx0}_${idx}`}
                onClick={() => onJumpToRow(it.rowIdx0)}
                style={{ cursor: "pointer" }}
              >
                <title>
                  {`Row ${it.rowIdx0 + 1} • ${it.label}: ${it.startIso} → ${it.endIso} (${it.days} days)${
                    it.extra ? ` • ${it.extra}` : ""
                  } — click to highlight / unhighlight`}
                </title>
                <rect
                  x={x}
                  y={padT}
                  width={barW}
                  height={plotH}
                  rx={4}
                  fill={isPinned ? "var(--primary)" : "currentColor"}
                  fillOpacity={isPinned ? 0.14 : 0.04}
                />
                <rect
                  x={x}
                  y={barTop}
                  width={barW}
                  height={barH}
                  rx={4}
                  fill={barFill}
                  fillOpacity={isPinned ? 1 : 0.9}
                  stroke={isPinned ? "var(--foreground)" : "none"}
                  strokeWidth={isPinned ? 1.5 : 0}
                />
                <text
                  x={x + barW / 2}
                  y={Math.max(padT + 8, barTop - 3)}
                  textAnchor="middle"
                  fontSize="8"
                  fontWeight="600"
                  fill="currentColor"
                  opacity={0.9}
                >
                  {it.days}d{isMax ? "★" : isMin ? "▼" : ""}
                </text>
                <text
                  x={x + barW / 2}
                  y={padT + plotH + 14}
                  textAnchor="middle"
                  fontSize="8.5"
                  fontWeight={isPinned ? "700" : "400"}
                  fill="currentColor"
                  opacity={isPinned ? 1 : 0.78}
                >
                  {`R${it.rowIdx0 + 1}`.slice(0, 7)}
                </text>
                <text
                  x={x + barW / 2}
                  y={padT + plotH + 25}
                  textAnchor="middle"
                  fontSize="7.5"
                  fill="currentColor"
                  opacity={0.62}
                >
                  {it.label.slice(0, 8)}
                </text>
              </g>
            );
          })}
        </svg>
      </div>
    );
  }

  const W = 560,
    labelW = 122,
    padR = 52,
    rowH = 22,
    topPad = 24;
  const plotW = W - labelW - padR;
  const H = topPad + items.length * rowH + 10;

  return (
    <div className="w-full max-h-[340px] overflow-y-auto pr-1">
      <svg viewBox={`0 0 ${W} ${H}`} className="w-full select-none" style={{ minHeight: Math.min(H, 140) }}>
        <text x={labelW} y={13} textAnchor="start" fontSize="8.5" fill="currentColor" opacity={0.6}>
          {minIso}
        </text>
        <text
          x={labelW + plotW / 2}
          y={13}
          textAnchor="middle"
          fontSize="8.5"
          fill="currentColor"
          opacity={0.5}
        >
          {midIso}
        </text>
        <text
          x={labelW + plotW}
          y={13}
          textAnchor="end"
          fontSize="8.5"
          fill="currentColor"
          opacity={0.6}
        >
          {maxIso}
        </text>
        <line
          x1={labelW}
          y1={18}
          x2={labelW + plotW}
          y2={18}
          stroke="currentColor"
          strokeOpacity={0.18}
        />
        <line
          x1={labelW + plotW / 2}
          y1={18}
          x2={labelW + plotW / 2}
          y2={H - 6}
          stroke="currentColor"
          strokeOpacity={0.08}
          strokeDasharray="3 3"
        />
        {items.map((it, idx) => {
          const y = topPad + idx * rowH;
          const x1 = labelW + ((Date.parse(it.startIso) - minMs) / rangeMs) * plotW;
          const x2 = labelW + ((Date.parse(it.endIso) - minMs) / rangeMs) * plotW;
          const bw = Math.max(8, x2 - x1);
          const isPinned = pinnedRowIdx === it.rowIdx0;
          const isMax = maxDays > 0 && it.days === maxDays;
          const isMin = it.days === minDays && maxDays !== minDays;
          const barFill = isPinned
            ? "#d97706"
            : isMax
            ? "#059669"
            : isMin
            ? "#8b5cf6"
            : "#3b82f6";
          return (
            <g
              key={`${it.rowIdx0}_${idx}`}
              onClick={() => onJumpToRow(it.rowIdx0)}
              style={{ cursor: "pointer" }}
            >
              <title>
                {`Row ${it.rowIdx0 + 1} • ${it.label}: ${it.startIso} → ${it.endIso} (${it.days} days)${
                  it.extra ? ` • ${it.extra}` : ""
                } — click to highlight / unhighlight`}
              </title>
              <text
                x={labelW - 6}
                y={y + 12}
                textAnchor="end"
                fontSize="9"
                fontWeight={isPinned ? "700" : "400"}
                fill="currentColor"
                opacity={isPinned ? 1 : 0.82}
              >
                {`R${it.rowIdx0 + 1} ${it.label}`.slice(0, 17)}
              </text>
              <rect
                x={labelW}
                y={y + 3}
                width={plotW}
                height={12}
                rx={4}
                fill={isPinned ? "var(--primary)" : "currentColor"}
                fillOpacity={isPinned ? 0.14 : 0.04}
              />
              <rect
                x={x1}
                y={y + 3}
                width={bw}
                height={12}
                rx={4}
                fill={barFill}
                fillOpacity={isPinned ? 1 : 0.88}
                stroke={isPinned ? "var(--foreground)" : "none"}
                strokeWidth={isPinned ? 1.4 : 0}
              />
              <text
                x={Math.min(W - 4, x1 + bw + 5)}
                y={y + 12}
                textAnchor="start"
                fontSize="8.5"
                fontWeight="600"
                fill="currentColor"
                opacity={0.9}
              >
                {it.days}d{isMax ? " ★" : isMin ? " ▼" : ""}
              </text>
            </g>
          );
        })}
      </svg>
    </div>
  );
}

export function MinimalGraphSection({
  graphNumber,
  visibleCols,
  rows,
  graph,
  onChangeGraph,
  pickingAxis,
  setPickingAxis,
  pinnedRowIdx = null,
  onMarkItem,
  onJumpToRow,
  onOpenMergeModal,
}: {
  graphNumber?: number;
  visibleCols: ColumnDef[];
  rows: SheetRow[];
  graph: MinimalGraphState;
  onChangeGraph: (next: MinimalGraphState | null) => void;
  pickingAxis: GraphAxisSlot | null;
  setPickingAxis: (slot: GraphAxisSlot | null) => void;
  pinnedRowIdx?: number | null;
  onMarkItem: (mark: MarkedHighlight | null) => void;
  onJumpToRow: (rowIdx0: number) => void;
  onOpenMergeModal: (colKey?: string) => void;
}) {
  const [filterDropActive, setFilterDropActive] = useState(false);

  const numCols = useMemo(
    () => visibleCols.filter((c) => c.type === "num"),
    [visibleCols]
  );
  const dateCol = useMemo(() => findDateCol(visibleCols), [visibleCols]);
  const years = useMemo(
    () => getAvailableYears(visibleCols, rows),
    [visibleCols, rows]
  );
  const spanPair = useMemo(() => getDefaultSpanKeys(visibleCols), [visibleCols]);
  const hasSpanPair = Boolean(spanPair.startKey && spanPair.endKey);
  const primaryLblCol = useMemo(
    () => findPrimaryLabelCol(visibleCols, rows) || visibleCols[0],
    [visibleCols, rows]
  );

  const xCol = visibleCols.find((c) => c.key === graph.xKey);
  const yKey = graph.yKey || "";
  const yCol =
    numCols.find((c) => c.key === yKey) ||
    (yKey && yKey !== "__count__" && yKey !== "__span__"
      ? visibleCols.find((c) => c.key === yKey)
      : undefined);
  const yLabel =
    !yKey
      ? ""
      : yKey === "__count__"
      ? "Row Count"
      : yKey === "__span__"
      ? "Span (Days)"
      : yCol?.label || "";

  const spanStartKey = graph.spanStartKey || "";
  const spanEndKey = graph.spanEndKey || "";
  const spanStartCol = visibleCols.find((c) => c.key === spanStartKey);
  const spanEndCol = visibleCols.find((c) => c.key === spanEndKey);
  const spanLabelCol =
    visibleCols.find((c) => c.key === graph.spanLabelKey) || primaryLblCol;

  const filters = useMemo(
    () =>
      (graph.filters || []).filter((f) =>
        visibleCols.some((c) => c.key === f.colKey)
      ),
    [graph.filters, visibleCols]
  );

  const rowMatchesFilter = (row: SheetRow, f: GraphFilterCard): boolean => {
    if (f.scope === "year" && f.yearFilter !== "all" && dateCol) {
      const iso = toIsoDateStr(row[dateCol.key]);
      if (!iso || !iso.startsWith(f.yearFilter)) return false;
    }
    if (f.selectedVals.length > 0) {
      const disp = String(row[f.colKey] ?? "").trim();
      if (!f.selectedVals.includes(disp)) return false;
    }
    return true;
  };

  const indexedFiltered = useMemo(
    () =>
      rows
        .map((row, idx0) => ({ row, idx0 }))
        .filter(({ row }) => filters.every((f) => rowMatchesFilter(row, f))),
    // eslint-disable-next-line react-hooks/exhaustive-deps
    [rows, filters, dateCol]
  );

  const chartType = graph.chartType || "bar";
  const groupMode =
    graph.groupMode === "monthly" && dateCol ? "monthly" : "rows";
  const spanSort = graph.spanSort === "longest" ? "longest" : "sheet";
  const spanView = graph.spanView === "gantt" ? "gantt" : "range_xy";

  const spanItems = useMemo<SpanBarItem[]>(() => {
    if (chartType !== "timespan" || !spanStartCol || !spanEndCol) return [];
    if (spanView === "range_xy" && !yKey) return [];
    const out: SpanBarItem[] = [];
    for (const { row, idx0 } of indexedFiltered) {
      const sp = computeRowSpan(row, spanStartCol?.key || "", spanEndCol?.key || "");
      if (!sp) continue;
      const lbl = spanLabelCol
        ? String(row[spanLabelCol.key] ?? "").trim() || `Row ${idx0 + 1}`
        : `Row ${idx0 + 1}`;
      let yVal = sp.days;
      if (yKey === "__count__") yVal = 1;
      else if (yKey !== "__span__" && yCol) {
        const parsed = parseSheetNum(row[yCol.key]);
        if (parsed.blank) continue;
        yVal = parsed.num;
      }
      out.push({
        rowIdx0: idx0,
        label: lbl,
        ...sp,
        yVal: Math.round(yVal * 100) / 100,
        extra: yCol ? `${formatStatVal(yVal)} ${yCol.label}` : undefined,
      });
    }
    const peakY = out.length ? Math.max(...out.map((s) => s.yVal)) : 0;
    const minY = out.length ? Math.min(...out.map((s) => s.yVal)) : 0;
    for (const item of out) {
      item.isMax = peakY > minY && item.yVal === peakY;
      item.isMin = peakY > minY && item.yVal === minY;
    }
    if (spanSort === "longest") {
      out.sort((a, b) => b.days - a.days || a.rowIdx0 - b.rowIdx0);
    }
    return out;
  }, [chartType, spanView, spanSort, indexedFiltered, spanStartCol, spanEndCol, spanLabelCol, yKey, yCol]);

  const maxSpanItem = useMemo(() => {
    if (spanItems.length === 0) return null;
    if (spanView === "range_xy") {
      return spanItems.reduce((best, cur) => (cur.yVal > best.yVal ? cur : best), spanItems[0]);
    }
    return spanItems.reduce((best, cur) => (cur.days > best.days ? cur : best), spanItems[0]);
  }, [spanItems, spanView]);

  const minSpanItem = useMemo(() => {
    if (spanItems.length === 0) return null;
    if (spanView === "range_xy") {
      return spanItems.reduce((best, cur) => (cur.yVal < best.yVal ? cur : best), spanItems[0]);
    }
    return spanItems.reduce((best, cur) => (cur.days < best.days ? cur : best), spanItems[0]);
  }, [spanItems, spanView]);

  const xyPoints = useMemo<PlotPoint[]>(() => {
    if (chartType === "timespan" || !xCol || !yKey) return [];

    const valForRow = (row: SheetRow): number | null => {
      if (yKey === "__count__") return 1;
      if (yKey === "__span__") {
        const sp = computeRowSpan(row, spanPair.startKey, spanPair.endKey);
        return sp ? sp.days : null;
      }
      if (yCol) {
        const parsed = parseSheetNum(row[yCol.key]);
        return parsed.blank ? null : parsed.num;
      }
      return 1;
    };

    if (groupMode === "monthly" && dateCol) {
      const monthBuckets = new Map<string, { total: number; firstIdx: number }>();
      for (const { row, idx0 } of indexedFiltered) {
        const v = valForRow(row);
        if (v === null) continue;
        const iso = toIsoDateStr(row[dateCol.key]);
        const ym = iso ? iso.slice(0, 7) : "Unknown";
        const cur = monthBuckets.get(ym);
        if (!cur) monthBuckets.set(ym, { total: v, firstIdx: idx0 });
        else cur.total += v;
      }
      const sorted = [...monthBuckets.entries()].sort((a, b) => a[0].localeCompare(b[0]));
      const peak = sorted.length ? Math.max(...sorted.map(([, b]) => b.total)) : 0;
      const trough = sorted.length ? Math.min(...sorted.map(([, b]) => b.total)) : 0;
      return sorted.map(([ym, bucket]) => ({
        label: ym,
        value: Math.round(bucket.total * 100) / 100,
        rowIdx0: bucket.firstIdx,
        isPinned: pinnedRowIdx === bucket.firstIdx,
        isMax:
          peak > trough &&
          Math.round(bucket.total * 100) / 100 === Math.round(peak * 100) / 100,
        isMin:
          peak > trough &&
          Math.round(bucket.total * 100) / 100 === Math.round(trough * 100) / 100,
        title: `${ym}: ${formatStatVal(bucket.total)} — click to jump/toggle row highlight`,
        onClick: () => onJumpToRow(bucket.firstIdx),
      }));
    }

    const rowPts: PlotPoint[] = [];
    for (const { row, idx0 } of indexedFiltered) {
      const v = valForRow(row);
      if (v === null) continue;
      const xLbl = String(row[xCol.key] ?? "").trim() || `Row ${idx0 + 1}`;
      rowPts.push({
        label: `R${idx0 + 1} ${xLbl.slice(0, 6)}`,
        value: Math.round(v * 100) / 100,
        rowIdx0: idx0,
        isPinned: pinnedRowIdx === idx0,
        title: `Row ${idx0 + 1} (${xLbl}): ${formatStatVal(v)} — click to highlight / unhighlight`,
        onClick: () => onJumpToRow(idx0),
      });
    }
    const peak = rowPts.length ? Math.max(...rowPts.map((p) => p.value)) : 0;
    const trough = rowPts.length ? Math.min(...rowPts.map((p) => p.value)) : 0;
    return rowPts.map((p) => ({
      ...p,
      isMax: peak > trough && p.value === peak,
      isMin: peak > trough && p.value === trough,
    }));
  }, [
    chartType,
    groupMode,
    dateCol,
    xCol,
    yKey,
    yCol,
    indexedFiltered,
    spanPair,
    pinnedRowIdx,
    onJumpToRow,
  ]);

  // Compute exact numeric Max & Min row badges whenever a digit column is on X or Y (or Timespan duration)
  const axisMinMaxBadges = useMemo(() => {
    const badges: {
      id: string;
      kind: "max" | "min";
      axisTag: string;
      rowIdx0: number;
      label: string;
    }[] = [];

    if (chartType === "timespan") {
      if (!spanStartCol || !spanEndCol || (spanView === "range_xy" && !yKey)) {
        return badges;
      }
      if (maxSpanItem) {
        badges.push({
          id: "span_max",
          kind: "max",
          axisTag: spanView === "range_xy" ? yLabel : "Span",
          rowIdx0: maxSpanItem.rowIdx0,
          label: `R${maxSpanItem.rowIdx0 + 1} (${
            spanView === "range_xy"
              ? formatStatVal(maxSpanItem.yVal)
              : `${maxSpanItem.days}d`
          })`,
        });
      }
      if (minSpanItem && spanItems.length > 0 && minSpanItem.rowIdx0 !== maxSpanItem?.rowIdx0) {
        badges.push({
          id: "span_min",
          kind: "min",
          axisTag: spanView === "range_xy" ? yLabel : "Span",
          rowIdx0: minSpanItem.rowIdx0,
          label: `R${minSpanItem.rowIdx0 + 1} (${
            spanView === "range_xy"
              ? formatStatVal(minSpanItem.yVal)
              : `${minSpanItem.days}d`
          })`,
        });
      }
      return badges;
    }

    if (yCol?.type === "num" || yKey === "__span__") {
      let bestMax: { rowIdx0: number; val: number } | null = null;
      let bestMin: { rowIdx0: number; val: number } | null = null;
      for (const { row, idx0 } of indexedFiltered) {
        let v: number | null = null;
        if (yKey === "__span__") {
          const sp = computeRowSpan(row, spanPair.startKey, spanPair.endKey);
          v = sp ? sp.days : null;
        } else if (yCol) {
          const parsed = parseSheetNum(row[yCol.key]);
          v = parsed.blank ? null : parsed.num;
        }
        if (v === null) continue;
        if (!bestMax || v > bestMax.val) bestMax = { rowIdx0: idx0, val: v };
        if (!bestMin || v < bestMin.val) bestMin = { rowIdx0: idx0, val: v };
      }
      if (bestMax) {
        badges.push({
          id: "y_max",
          kind: "max",
          axisTag: yCol?.label || "Span",
          rowIdx0: bestMax.rowIdx0,
          label: `R${bestMax.rowIdx0 + 1} (${formatStatVal(bestMax.val)}${yKey === "__span__" ? "d" : ""})`,
        });
      }
      if (bestMin) {
        badges.push({
          id: "y_min",
          kind: "min",
          axisTag: yCol?.label || "Span",
          rowIdx0: bestMin.rowIdx0,
          label: `R${bestMin.rowIdx0 + 1} (${formatStatVal(bestMin.val)}${yKey === "__span__" ? "d" : ""})`,
        });
      }
    }

    if (xCol?.type === "num" && xCol.key !== yCol?.key) {
      let bestXMax: { rowIdx0: number; val: number } | null = null;
      let bestXMin: { rowIdx0: number; val: number } | null = null;
      for (const { row, idx0 } of indexedFiltered) {
        const parsed = parseSheetNum(row[xCol.key]);
        if (parsed.blank) continue;
        if (!bestXMax || parsed.num > bestXMax.val) bestXMax = { rowIdx0: idx0, val: parsed.num };
        if (!bestXMin || parsed.num < bestXMin.val) bestXMin = { rowIdx0: idx0, val: parsed.num };
      }
      if (bestXMax) {
        badges.push({
          id: "x_max",
          kind: "max",
          axisTag: `X: ${xCol.label}`,
          rowIdx0: bestXMax.rowIdx0,
          label: `R${bestXMax.rowIdx0 + 1} (${formatStatVal(bestXMax.val)})`,
        });
      }
      if (bestXMin) {
        badges.push({
          id: "x_min",
          kind: "min",
          axisTag: `X: ${xCol.label}`,
          rowIdx0: bestXMin.rowIdx0,
          label: `R${bestXMin.rowIdx0 + 1} (${formatStatVal(bestXMin.val)})`,
        });
      }
    }

    // Fallback plot peak/min if neither axis was explicitly numeric (e.g. Count)
    if (badges.length === 0 && xyPoints.length > 0 && xCol && yKey) {
      let best: { rowIdx0: number; val: number } | null = null;
      let lowest: { rowIdx0: number; val: number } | null = null;
      for (const p of xyPoints) {
        if (p.rowIdx0 === undefined) continue;
        if (!best || p.value > best.val) best = { rowIdx0: p.rowIdx0, val: p.value };
        if (!lowest || p.value < lowest.val) lowest = { rowIdx0: p.rowIdx0, val: p.value };
      }
      if (best) {
        badges.push({
          id: "plot_max",
          kind: "max",
          axisTag: yLabel,
          rowIdx0: best.rowIdx0,
          label: `R${best.rowIdx0 + 1} (${formatStatVal(best.val)})`,
        });
      }
      if (lowest && lowest.rowIdx0 !== best?.rowIdx0) {
        badges.push({
          id: "plot_min",
          kind: "min",
          axisTag: yLabel,
          rowIdx0: lowest.rowIdx0,
          label: `R${lowest.rowIdx0 + 1} (${formatStatVal(lowest.val)})`,
        });
      }
    }

    return badges;
  }, [chartType, spanItems.length, maxSpanItem, minSpanItem, yCol, yKey, yLabel, xCol, indexedFiltered, spanPair, xyPoints]);

  const hasRequiredAxes =
    chartType === "timespan"
      ? Boolean(spanStartCol && spanEndCol && (spanView !== "range_xy" || yKey))
      : Boolean(xCol && yKey);

  const summaryBadge = !hasRequiredAxes
    ? "Pick axes"
    : chartType === "timespan"
    ? `Avg ${
        spanItems.length
          ? Math.round(
              spanItems.reduce((s, it) => s + it.days, 0) / spanItems.length
            )
          : 0
      }d • ${spanItems.length} spans`
    : `${formatStatVal(xyPoints.reduce((s, p) => s + p.value, 0))} • ${
        indexedFiltered.length
      } rows`;

  const updateAxisCol = (slot: GraphAxisSlot, colKey: string) => {
    setPickingAxis(null);
    if (slot === "x") onChangeGraph({ ...graph, xKey: colKey });
    else if (slot === "y") onChangeGraph({ ...graph, yKey: colKey });
    else if (slot === "start") onChangeGraph({ ...graph, spanStartKey: colKey });
    else if (slot === "end") onChangeGraph({ ...graph, spanEndKey: colKey });
    else if (slot === "label") onChangeGraph({ ...graph, spanLabelKey: colKey });
  };

  const addFilterColumn = (colKey: string) => {
    const col = visibleCols.find((c) => c.key === colKey);
    if (!col) return;
    if (filters.some((f) => f.colKey === colKey)) return;
    onChangeGraph({
      ...graph,
      filters: [
        ...filters,
        {
          id: `flt_${Date.now()}_${Math.random().toString(36).slice(2, 5)}`,
          colKey,
          scope: "full",
          yearFilter: "all",
          searchQuery: "",
          selectedVals: [],
        },
      ],
    });
  };

  const updateFilter = (
    filterId: string,
    updater: (f: GraphFilterCard) => GraphFilterCard
  ) => {
    onChangeGraph({
      ...graph,
      filters: filters.map((f) => (f.id === filterId ? updater(f) : f)),
    });
  };

  const removeFilter = (filterId: string) => {
    onChangeGraph({
      ...graph,
      filters: filters.filter((f) => f.id !== filterId),
    });
  };

  const totalNumericText = !hasRequiredAxes
    ? "—"
    : chartType === "timespan"
    ? `${
        spanView === "range_xy"
          ? formatStatVal(spanItems.reduce((s, it) => s + it.yVal, 0))
          : `${Math.round(
              spanItems.length
                ? spanItems.reduce((s, it) => s + it.days, 0) / spanItems.length
                : 0
            )}d avg`
      }`
    : formatStatVal(xyPoints.reduce((s, p) => s + p.value, 0));

  const primaryMaxBadge = axisMinMaxBadges.find((b) => b.kind === "max") || null;
  const primaryMinBadge = axisMinMaxBadges.find((b) => b.kind === "min") || null;

  return (
    <div
      data-pdf-section="graph"
      data-pdf-graph-title={
        chartType === "timespan"
          ? `${graphNumber ? `GRAPH ${graphNumber}` : "GRAPH"}: ${spanStartCol?.label || "From"} → ${spanEndCol?.label || "To"} × ${yLabel || "Metric"} (${summaryBadge})`
          : `${graphNumber ? `GRAPH ${graphNumber}` : "GRAPH"}: ${xCol?.label || "X"} × ${yLabel || "Y"} (${summaryBadge})`
      }
      className="rounded-2xl border border-[var(--border)] bg-[var(--card)] p-3.5 space-y-3 shadow-sm"
    >
      {/* Top Bento KPI Tiles + Chart Type + Close */}
      <div className="grid grid-cols-2 sm:grid-cols-4 gap-2 text-xs">
        <div className="rounded-xl bg-[var(--background)]/80 border border-[var(--border)] p-2.5">
          <div className="text-[10px] text-[var(--muted-foreground)] uppercase font-semibold">
            {graphNumber ? `Graph ${graphNumber}` : "Graph"} • Total ({indexedFiltered.length} rows)
          </div>
          <div className="text-base font-bold font-mono mt-0.5 truncate">
            {totalNumericText}
          </div>
        </div>

        <button
          type="button"
          disabled={!primaryMaxBadge}
          onClick={() => primaryMaxBadge && onJumpToRow(primaryMaxBadge.rowIdx0)}
          title={
            primaryMaxBadge
              ? `Maximum ${primaryMaxBadge.axisTag} — click to highlight / unhighlight Row ${primaryMaxBadge.rowIdx0 + 1}`
              : "Select axes to see Max row"
          }
          className={`text-left rounded-xl border p-2.5 transition ${
            primaryMaxBadge
              ? pinnedRowIdx === primaryMaxBadge.rowIdx0
                ? "border-[var(--foreground)] bg-[var(--warn)]/20 ring-1 ring-[var(--warn)] cursor-pointer"
                : "bg-[var(--success)]/10 border-[var(--success)]/35 hover:border-[var(--success)] cursor-pointer"
              : "bg-[var(--background)]/50 border-[var(--border)] opacity-60"
          }`}
        >
          <div className="text-[10px] text-[var(--success)] uppercase font-semibold">
            Max (Click Row)
          </div>
          <div className="text-sm font-bold font-mono mt-0.5 truncate">
            {primaryMaxBadge ? primaryMaxBadge.label : "—"}
          </div>
        </button>

        <button
          type="button"
          disabled={!primaryMinBadge}
          onClick={() => primaryMinBadge && onJumpToRow(primaryMinBadge.rowIdx0)}
          title={
            primaryMinBadge
              ? `Minimum ${primaryMinBadge.axisTag} — click to highlight / unhighlight Row ${primaryMinBadge.rowIdx0 + 1}`
              : "Select axes to see Min row"
          }
          className={`text-left rounded-xl border p-2.5 transition ${
            primaryMinBadge
              ? pinnedRowIdx === primaryMinBadge.rowIdx0
                ? "border-[var(--foreground)] bg-[var(--warn)]/20 ring-1 ring-[var(--warn)] cursor-pointer"
                : "bg-[var(--chart-4)]/10 border-[var(--chart-4)]/35 hover:border-[var(--chart-4)] cursor-pointer"
              : "bg-[var(--background)]/50 border-[var(--border)] opacity-60"
          }`}
        >
          <div className="text-[10px] uppercase font-semibold" style={{ color: "var(--chart-4)" }}>
            Min (Click Row)
          </div>
          <div className="text-sm font-bold font-mono mt-0.5 truncate">
            {primaryMinBadge ? primaryMinBadge.label : "—"}
          </div>
        </button>

        <div className="rounded-xl bg-[var(--background)]/80 border border-[var(--border)] p-2 flex flex-col justify-between no-print">
          <div className="flex items-center justify-between text-[10px] text-[var(--muted-foreground)] uppercase font-semibold">
            <span>Chart Type</span>
            <button
              type="button"
              onClick={() => {
                setPickingAxis(null);
                onChangeGraph(null);
              }}
              title="Close graph"
              className="px-1 text-xs text-[var(--muted-foreground)] hover:text-[var(--error)] cursor-pointer"
            >
              ✕
            </button>
          </div>
          <div className="flex gap-1 text-[10px] mt-1">
            {(["bar", "line", "timespan"] as const).map((mode) => (
              <button
                key={mode}
                type="button"
                onClick={() => onChangeGraph({ ...graph, chartType: mode })}
                className={`flex-1 py-1 rounded-md font-semibold cursor-pointer capitalize ${
                  chartType === mode
                    ? "bg-[var(--primary)] text-[var(--primary-foreground)]"
                    : "bg-[var(--card)] border border-[var(--border)]"
                }`}
              >
                {mode === "timespan" ? "Span" : mode}
              </button>
            ))}
          </div>
        </div>
      </div>

      {/* Axis Inputs Row (Empty until typed / dragged / picked) */}
      <div className="flex flex-wrap items-center justify-between gap-2">
        <div className="flex flex-wrap items-center gap-1.5 text-[11px] min-w-0">
          {chartType === "timespan" ? (
            <>
              <AxisDropOrTypeInput
                slot="start"
                prefix="From"
                displayLabel={spanStartCol?.label || ""}
                placeholder="Type from date..."
                visibleCols={visibleCols}
                hasSpanPair={hasSpanPair}
                isArmed={pickingAxis === "start"}
                onToggleArm={() =>
                  setPickingAxis(pickingAxis === "start" ? null : "start")
                }
                onSelectCol={(k) => updateAxisCol("start", k)}
              />
              <span className="text-[var(--muted-foreground)]">→</span>
              <AxisDropOrTypeInput
                slot="end"
                prefix="To"
                displayLabel={spanEndCol?.label || ""}
                placeholder="Type to date..."
                visibleCols={visibleCols}
                hasSpanPair={hasSpanPair}
                isArmed={pickingAxis === "end"}
                onToggleArm={() =>
                  setPickingAxis(pickingAxis === "end" ? null : "end")
                }
                onSelectCol={(k) => updateAxisCol("end", k)}
              />
              <span className="text-[var(--muted-foreground)]">×</span>
              <AxisDropOrTypeInput
                slot="y"
                prefix="Y"
                displayLabel={yLabel}
                placeholder="Type Y metric..."
                visibleCols={visibleCols}
                hasSpanPair={hasSpanPair}
                isArmed={pickingAxis === "y"}
                onToggleArm={() =>
                  setPickingAxis(pickingAxis === "y" ? null : "y")
                }
                onSelectCol={(k) => updateAxisCol("y", k)}
              />
            </>
          ) : (
            <>
              <AxisDropOrTypeInput
                slot="x"
                prefix="X"
                displayLabel={xCol?.label || ""}
                placeholder="Type X col..."
                visibleCols={visibleCols}
                hasSpanPair={hasSpanPair}
                isArmed={pickingAxis === "x"}
                onToggleArm={() =>
                  setPickingAxis(pickingAxis === "x" ? null : "x")
                }
                onSelectCol={(k) => updateAxisCol("x", k)}
              />
              <span className="text-[var(--muted-foreground)]">×</span>
              <AxisDropOrTypeInput
                slot="y"
                prefix="Y"
                displayLabel={yLabel}
                placeholder="Type Y metric..."
                visibleCols={visibleCols}
                hasSpanPair={hasSpanPair}
                isArmed={pickingAxis === "y"}
                onToggleArm={() =>
                  setPickingAxis(pickingAxis === "y" ? null : "y")
                }
                onSelectCol={(k) => updateAxisCol("y", k)}
              />
            </>
          )}
        </div>
        {axisMinMaxBadges.length > 2 && (
          <div data-pdf-graph-badges="1" className="flex flex-wrap items-center gap-1 no-print">
            {axisMinMaxBadges.slice(2).map((b) => (
              <button
                key={b.id}
                type="button"
                onClick={() => onJumpToRow(b.rowIdx0)}
                className="px-2 py-0.5 rounded border border-[var(--border)] bg-[var(--background)] text-[10px] font-semibold cursor-pointer hover:border-[var(--primary)]"
              >
                {b.kind === "max" ? "★ Max" : "▼ Min"} ({b.axisTag}): {b.label}
              </button>
            ))}
          </div>
        )}
      </div>

      {pickingAxis && (
        <div className="text-[11px] text-[var(--primary)] font-medium px-1">
          ⇣ Click any column header on the left sheet to assign{" "}
          <strong>{pickingAxis.toUpperCase()}</strong> (or drag/type above)
        </div>
      )}

      {/* Plot View Options Bar (100% Row Coverage — Grouped / All Rows / Monthly / Longest + Jump to Max) */}
      <div className="flex flex-wrap items-center justify-between gap-2 text-[10px] px-0.5 no-print">
        <div className="flex flex-wrap items-center gap-1">
          {chartType === "timespan" ? (
            <>
              <span className="text-[var(--muted-foreground)] mr-1">Mode:</span>
              <button
                type="button"
                onClick={() => onChangeGraph({ ...graph, spanView: "range_xy" })}
                title="Uniform-width From → To Date bars on X-axis vs Production/Metric on Y-axis"
                className={`px-2 py-0.5 rounded border cursor-pointer ${
                  spanView === "range_xy"
                    ? "border-[var(--primary)] bg-[var(--primary)]/15 text-[var(--primary)] font-semibold"
                    : "border-[var(--border)] bg-[var(--card)]"
                }`}
              >
                From→To × Y (Same Width)
              </button>
              <button
                type="button"
                onClick={() => onChangeGraph({ ...graph, spanView: "gantt" })}
                className={`px-2 py-0.5 rounded border cursor-pointer ${
                  spanView === "gantt"
                    ? "border-[var(--primary)] bg-[var(--primary)]/15 text-[var(--primary)] font-semibold"
                    : "border-[var(--border)] bg-[var(--card)]"
                }`}
              >
                Timeline Gantt
              </button>
              <button
                type="button"
                onClick={() =>
                  onChangeGraph({
                    ...graph,
                    spanSort: spanSort === "longest" ? "sheet" : "longest",
                  })
                }
                title="Toggle sorting spans by longest duration first vs sheet row order"
                className={`px-2 py-0.5 rounded border cursor-pointer ${
                  spanSort === "longest"
                    ? "border-[var(--primary)] bg-[var(--primary)]/15 text-[var(--primary)] font-semibold"
                    : "border-[var(--border)] bg-[var(--card)] hover:border-[var(--primary)]"
                }`}
              >
                Longest First
              </button>
              {spanView === "gantt" && (
                <button
                  type="button"
                  onClick={() =>
                    onChangeGraph({ ...graph, spanSwapAxes: !graph.spanSwapAxes })
                  }
                  title="Interchange Timespan X & Y axes (Horizontal Timeline ↔ Vertical Timeline)"
                  className={`px-2 py-0.5 rounded border cursor-pointer ${
                    graph.spanSwapAxes
                      ? "border-[var(--primary)] bg-[var(--primary)]/15 text-[var(--primary)] font-semibold"
                      : "border-[var(--border)] bg-[var(--card)] hover:border-[var(--primary)]"
                  }`}
                >
                  ⇄ Swap X/Y Axes
                </button>
              )}
            </>
          ) : (
            <>
              <span className="text-[var(--muted-foreground)] mr-1">View:</span>
              <button
                type="button"
                onClick={() => onChangeGraph({ ...graph, groupMode: "rows" })}
                className={`px-2 py-0.5 rounded border cursor-pointer ${
                  groupMode === "rows"
                    ? "border-[var(--primary)] bg-[var(--primary)]/15 text-[var(--primary)] font-semibold"
                    : "border-[var(--border)] bg-[var(--card)]"
                }`}
              >
                All Rows ({indexedFiltered.length})
              </button>
              {dateCol && (
                <button
                  type="button"
                  onClick={() => onChangeGraph({ ...graph, groupMode: "monthly" })}
                  className={`px-2 py-0.5 rounded border cursor-pointer ${
                    groupMode === "monthly"
                      ? "border-[var(--primary)] bg-[var(--primary)]/15 text-[var(--primary)] font-semibold"
                      : "border-[var(--border)] bg-[var(--card)]"
                  }`}
                >
                  Monthly
                </button>
              )}
            </>
          )}
        </div>
        {axisMinMaxBadges.length > 0 && (
          <div data-pdf-graph-badges="1" className="flex flex-wrap items-center gap-1">
            {axisMinMaxBadges.map((b) => {
              const isPinned = pinnedRowIdx === b.rowIdx0;
              return (
                <button
                  key={b.id}
                  type="button"
                  onClick={() => onJumpToRow(b.rowIdx0)}
                  title={`${b.kind === "max" ? "Maximum" : "Minimum"} ${b.axisTag} — click to highlight / unhighlight Row ${b.rowIdx0 + 1}`}
                  className={`px-2 py-0.5 rounded border font-semibold cursor-pointer ${
                    isPinned
                      ? "border-[var(--foreground)] bg-[var(--warn)]/25"
                      : b.kind === "max"
                      ? "border-[var(--chart-3)]/50 bg-[var(--chart-3)]/10 hover:bg-[var(--chart-3)]/20"
                      : "border-[var(--chart-4)]/50 bg-[var(--chart-4)]/10 hover:bg-[var(--chart-4)]/20"
                  }`}
                >
                  {b.kind === "max" ? "★ Max" : "▼ Min"} ({b.axisTag}): {b.label} ↗
                </button>
              );
            })}
          </div>
        )}
      </div>

      {/* Plot Box */}
      <div
        data-pdf-graph-svg="1"
        className="rounded-lg border border-[var(--border)] bg-[var(--card)] p-2.5"
      >
        {!hasRequiredAxes ? (
          <div className="py-8 text-center text-[11px] text-[var(--muted-foreground)]">
            {chartType === "timespan"
              ? "Type, drag, or click From Date, To Date, and Y column names above to plot this graph."
              : "Type, drag, or click X and Y column names above to plot this graph."}
          </div>
        ) : chartType === "timespan" ? (
          spanView === "gantt" ? (
            <SvgTimespanPlot
              spans={spanItems}
              pinnedRowIdx={pinnedRowIdx}
              maxDays={maxSpanItem?.days ?? 0}
              minDays={minSpanItem?.days ?? 0}
              swapAxes={Boolean(graph.spanSwapAxes)}
              onJumpToRow={onJumpToRow}
            />
          ) : (
            <SvgRangeVsYChart
              spans={spanItems}
              pinnedRowIdx={pinnedRowIdx}
              yAxisTitle={yLabel}
              xAxisTitle={`${spanStartCol?.label || "From"} → ${spanEndCol?.label || "To"}`}
              onJumpToRow={onJumpToRow}
            />
          )
        ) : chartType === "line" ? (
          <SvgLinePlot
            points={xyPoints}
            xAxisTitle={groupMode === "monthly" ? "Month" : xCol?.label || "X"}
            yAxisTitle={yLabel}
          />
        ) : (
          <SvgBarPlot
            points={xyPoints}
            xAxisTitle={groupMode === "monthly" ? "Month" : xCol?.label || "X"}
            yAxisTitle={yLabel}
          />
        )}
      </div>

      {/* Multi-Column Simultaneous Filter Row (F1, F2, ... side-by-side) */}
      {filters.length > 0 && (
        <div
          data-pdf-filters-row="1"
          className="grid grid-cols-1 sm:grid-cols-2 lg:grid-cols-3 gap-2"
        >
          {filters.map((fc, fIdx) => {
            const filterCol = visibleCols.find((c) => c.key === fc.colKey);
            if (!filterCol) return null;
            const otherFilters = filters.filter((o) => o.id !== fc.id);
            const scopedByOthers = rows.filter((r) =>
              otherFilters.every((o) => rowMatchesFilter(r, o))
            );
            const dateScopedRows =
              fc.scope === "year" && fc.yearFilter !== "all" && dateCol
                ? scopedByOthers.filter((r) =>
                    (toIsoDateStr(r[dateCol.key]) || "").startsWith(fc.yearFilter)
                  )
                : scopedByOthers;
            const uniq = getUniqueValueCounts(
              dateScopedRows,
              visibleCols,
              filterCol.key,
              "full",
              "all"
            );
            const fq = (fc.searchQuery || "").trim().toLowerCase();
            const shownItems = fq
              ? uniq.filter(([lbl]) => lbl.toLowerCase().includes(fq))
              : uniq;
            const hasDates = Boolean(dateCol) && years.length > 0;
            const allSelected = fc.selectedVals.length === 0;

            return (
              <div
                key={fc.id}
                data-pdf-filter-card="1"
                data-pdf-filter-title={`F${fIdx + 1} ${filterCol.label}`}
                data-pdf-filter-scope={`${
                  fc.scope === "year" && fc.yearFilter !== "all"
                    ? fc.yearFilter
                    : "Full"
                } • ${
                  fc.selectedVals.length
                    ? fc.selectedVals.join(", ")
                    : `All (${dateScopedRows.length} rows)`
                }`}
                className="rounded-lg border border-[var(--border)] bg-[var(--card)] p-2.5 space-y-2"
              >
                <div className="flex flex-wrap items-center justify-between gap-1.5">
                  <div className="flex items-center gap-1.5 min-w-0 flex-wrap">
                    <span className="px-1.5 py-0.5 rounded bg-[var(--background)] border border-[var(--border)] text-[10px] font-mono text-[var(--muted-foreground)]">
                      F{fIdx + 1}
                    </span>
                    <span className="font-semibold text-xs truncate">
                      {filterCol.label}
                    </span>
                    <span className="px-1.5 py-0.5 rounded bg-[var(--primary)]/10 text-[var(--primary)] text-[10px] font-medium">
                      {fc.scope === "year" && fc.yearFilter !== "all"
                        ? fc.yearFilter
                        : "Full"}{" "}
                      • {fc.selectedVals.length ? `${fc.selectedVals.length} active` : "All"}
                    </span>
                  </div>
                  <div className="flex items-center gap-1.5 shrink-0 no-print">
                    {filterCol.type !== "num" && filterCol.type !== "date" && (
                      <button
                        type="button"
                        onClick={() => onOpenMergeModal(filterCol.key)}
                        className="text-[11px] text-[var(--link)] hover:underline font-medium cursor-pointer"
                      >
                        Merge Variants
                      </button>
                    )}
                    <button
                      type="button"
                      onClick={() => removeFilter(fc.id)}
                      title="Remove filter"
                      className="px-1.5 py-0.5 rounded text-xs text-[var(--muted-foreground)] hover:text-[var(--error)] cursor-pointer"
                    >
                      ✕
                    </button>
                  </div>
                </div>

                <div className="flex flex-wrap items-center gap-1 text-[10px]">
                  <button
                    type="button"
                    onClick={() =>
                      updateFilter(fc.id, (f) => ({
                        ...f,
                        scope: "full",
                        yearFilter: "all",
                      }))
                    }
                    className={`px-2 py-0.5 rounded border cursor-pointer ${
                      fc.scope !== "year"
                        ? "bg-[var(--primary)] text-[var(--primary-foreground)] border-[var(--primary)] font-semibold"
                        : "bg-[var(--background)] border-[var(--border)]"
                    }`}
                  >
                    Full
                  </button>
                  {hasDates && (
                    <>
                      <button
                        type="button"
                        onClick={() =>
                          updateFilter(fc.id, (f) => ({ ...f, scope: "year" }))
                        }
                        className={`px-2 py-0.5 rounded border cursor-pointer ${
                          fc.scope === "year"
                            ? "bg-[var(--primary)] text-[var(--primary-foreground)] border-[var(--primary)] font-semibold"
                            : "bg-[var(--background)] border-[var(--border)]"
                        }`}
                      >
                        Year-wise
                      </button>
                      {fc.scope === "year" && (
                        <>
                          <button
                            type="button"
                            onClick={() =>
                              updateFilter(fc.id, (f) => ({
                                ...f,
                                yearFilter: "all",
                              }))
                            }
                            className={`px-1.5 py-0.5 rounded border cursor-pointer ${
                              fc.yearFilter === "all"
                                ? "border-[var(--primary)] text-[var(--primary)] font-semibold"
                                : "border-[var(--border)] text-[var(--muted-foreground)]"
                            }`}
                          >
                            All
                          </button>
                          {years.map((yr) => (
                            <button
                              key={yr}
                              type="button"
                              onClick={() =>
                                updateFilter(fc.id, (f) => ({
                                  ...f,
                                  yearFilter: yr,
                                }))
                              }
                              className={`px-1.5 py-0.5 rounded border cursor-pointer ${
                                fc.yearFilter === yr
                                  ? "border-[var(--primary)] text-[var(--primary)] font-semibold"
                                  : "border-[var(--border)] text-[var(--muted-foreground)]"
                              }`}
                            >
                              {yr}
                            </button>
                          ))}
                        </>
                      )}
                    </>
                  )}
                </div>

                <div className="space-y-1">
                  <div className="flex items-center justify-between gap-2 text-[10px] text-[var(--muted-foreground)]">
                    <span>
                      <strong>{uniq.length}</strong> unique ({dateScopedRows.length} rows)
                    </span>
                    <input
                      type="text"
                      value={fc.searchQuery || ""}
                      onChange={(e) =>
                        updateFilter(fc.id, (f) => ({
                          ...f,
                          searchQuery: e.target.value,
                        }))
                      }
                      placeholder="Filter items..."
                      className="px-2 py-0.5 rounded border border-[var(--border)] bg-[var(--background)] text-[10px] w-28 focus:outline-none focus:border-[var(--primary)]"
                    />
                  </div>
                  <div className="space-y-1 max-h-36 overflow-y-auto pr-0.5">
                    <button
                      type="button"
                      onClick={() => {
                        updateFilter(fc.id, (f) => ({ ...f, selectedVals: [] }));
                        onMarkItem(null);
                      }}
                      className={`w-full flex items-center justify-between gap-2 text-[11px] px-2 py-1 rounded border cursor-pointer text-left ${
                        allSelected
                          ? "bg-[var(--primary)] text-[var(--primary-foreground)] border-[var(--primary)] font-semibold"
                          : "bg-[var(--background)] border-[var(--border)] font-semibold hover:border-[var(--primary)]"
                      }`}
                    >
                      <span>All</span>
                      <span className="font-mono text-[10px] shrink-0">
                        {dateScopedRows.length} rows
                      </span>
                    </button>
                    {shownItems.map(([lbl, cnt]) => {
                      const active = fc.selectedVals.includes(lbl);
                      return (
                        <button
                          key={lbl}
                          type="button"
                          onClick={() => {
                            const exists = fc.selectedVals.includes(lbl);
                            const nextSel = exists
                              ? fc.selectedVals.filter((v) => v !== lbl)
                              : [...fc.selectedVals, lbl];
                            updateFilter(fc.id, (f) => ({
                              ...f,
                              selectedVals: nextSel,
                            }));
                            if (nextSel.length === 1) {
                              onMarkItem({
                                colKey: filterCol.key,
                                matchVal: nextSel[0],
                                scope: fc.scope === "year" ? "year" : "full",
                                year: fc.yearFilter,
                                cardLabel: filterCol.label,
                              });
                            } else {
                              onMarkItem(null);
                            }
                          }}
                          className={`w-full flex items-center justify-between gap-2 text-[11px] px-2 py-1 rounded border cursor-pointer text-left ${
                            active
                              ? "bg-[var(--primary)] text-[var(--primary-foreground)] border-[var(--primary)] font-semibold"
                              : "bg-[var(--background)]/70 border-[var(--border)] hover:border-[var(--primary)]"
                          }`}
                        >
                          <span className="truncate">{lbl}</span>
                          <span className="font-mono text-[10px] shrink-0">{cnt}</span>
                        </button>
                      );
                    })}
                  </div>
                </div>
              </div>
            );
          })}
        </div>
      )}

      {/* Drop Zone to Add Filter #1, #2, ... */}
      <div
        onDragOver={(e) => {
          e.preventDefault();
          e.stopPropagation();
          setFilterDropActive(true);
        }}
        onDragLeave={(e) => {
          e.stopPropagation();
          setFilterDropActive(false);
        }}
        onDrop={(e) => {
          e.preventDefault();
          e.stopPropagation();
          setFilterDropActive(false);
          const colKey = e.dataTransfer.getData("text/plain");
          if (colKey) addFilterColumn(colKey);
        }}
        className={`rounded-lg border-2 border-dashed px-3 py-2 text-center transition-colors ${
          filterDropActive
            ? "border-[var(--primary)] bg-[var(--primary)]/10"
            : "border-[var(--border)] bg-[var(--card)]/70"
        }`}
      >
        <div className="text-[11px] font-semibold">
          {filters.length === 0
            ? "⇣ Drag & Drop Column(s) Here to Filter This Graph (Full / Year-wise / Merge Variants)"
            : `+ ⇣ Drag & Drop Another Column to Filter by ${filters.length + 1} Columns (Filter #${
                filters.length + 1
              })`}
        </div>
      </div>
    </div>
  );
}
