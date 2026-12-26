"use client";

import React, { useEffect, useState } from "react";
import { toIsoDateStr } from "@/lib/studioEngine";
import type { ColumnDataType, ColumnDef } from "@/types/sheet";

export interface PopoverAnchor {
  left: number;
  top: number;
}

export function ColumnHeadingPopover({
  col,
  anchor,
  canDelete,
  onClose,
  onRename,
  onInsertLeft,
  onInsertRight,
  onDelete,
  onChangeType,
}: {
  col: ColumnDef;
  anchor: PopoverAnchor;
  canDelete: boolean;
  onClose: () => void;
  onRename: (nextLabel: string) => void;
  onInsertLeft: () => void;
  onInsertRight: () => void;
  onDelete: () => void;
  onChangeType: (nextType: ColumnDataType) => void;
}) {
  const [nameDraft, setNameDraft] = useState(col.label);

  useEffect(() => {
    setNameDraft(col.label);
  }, [col.key, col.label]);

  const left =
    typeof window !== "undefined"
      ? Math.min(window.innerWidth - 232, Math.max(8, anchor.left))
      : anchor.left;
  const top =
    typeof window !== "undefined"
      ? Math.min(window.innerHeight - 245, Math.max(8, anchor.top))
      : anchor.top;

  return (
    <>
      <div className="fixed inset-0 z-40" onClick={onClose} />
      <div
        style={{ left, top }}
        className="fixed z-50 w-56 rounded-xl border border-[var(--border)] bg-[var(--card)] p-2.5 shadow-xl space-y-2 text-[11px]"
      >
        <div className="flex items-center justify-between text-[10px] font-bold uppercase text-[var(--muted-foreground)] px-0.5">
          <span>Column Actions</span>
          <button
            type="button"
            onClick={onClose}
            className="text-xs hover:text-[var(--error)] cursor-pointer"
          >
            ✕
          </button>
        </div>

        <form
          onSubmit={(e) => {
            e.preventDefault();
            onRename(nameDraft);
          }}
          className="flex gap-1"
        >
          <input
            autoFocus
            value={nameDraft}
            onChange={(e) => setNameDraft(e.target.value)}
            placeholder="Column name..."
            className="flex-1 min-w-0 px-2 py-1 rounded border border-[var(--border)] bg-[var(--background)] text-[11px] font-semibold focus:outline-none focus:border-[var(--primary)]"
          />
          <button
            type="submit"
            className="px-2 py-1 rounded bg-slate-900 text-white font-semibold cursor-pointer"
          >
            Rename
          </button>
        </form>

        <div className="border-t border-[var(--border)] pt-1.5 space-y-0.5">
          <button
            type="button"
            onClick={onInsertLeft}
            className="w-full text-left px-2 py-1 rounded hover:bg-[var(--background)] cursor-pointer"
          >
            + Insert Column Left
          </button>
          <button
            type="button"
            onClick={onInsertRight}
            className="w-full text-left px-2 py-1 rounded hover:bg-[var(--background)] cursor-pointer"
          >
            + Insert Column Right
          </button>
          {canDelete && (
            <button
              type="button"
              onClick={onDelete}
              className="w-full text-left px-2 py-1 rounded text-[var(--error)] hover:bg-[var(--error)]/10 font-semibold cursor-pointer"
            >
              ✕ Delete Column
            </button>
          )}
        </div>

        <div className="border-t border-[var(--border)] pt-1.5 flex items-center justify-between gap-1 px-0.5">
          <span className="text-[10px] text-[var(--muted-foreground)] font-semibold">
            Type:
          </span>
          <div className="flex gap-1">
            {(
              [
                ["char", "Aa"],
                ["num", "#"],
                ["date", "Date"],
              ] as [ColumnDataType, string][]
            ).map(([t, lbl]) => (
              <button
                key={t}
                type="button"
                onClick={() => onChangeType(t)}
                className={`px-1.5 py-0.5 rounded border text-[10px] cursor-pointer ${
                  col.type === t
                    ? "bg-[var(--primary)] text-[var(--primary-foreground)] border-[var(--primary)] font-semibold"
                    : "bg-[var(--background)] border-[var(--border)] hover:border-[var(--primary)]"
                }`}
              >
                {lbl}
              </button>
            ))}
          </div>
        </div>
      </div>
    </>
  );
}

export function RowHeadingPopover({
  rowNum,
  rowName,
  isPinned,
  canDelete,
  anchor,
  onClose,
  onSaveName,
  onInsertAbove,
  onInsertBelow,
  onDelete,
  onToggleHighlight,
}: {
  rowNum: number;
  rowName: string;
  isPinned: boolean;
  canDelete: boolean;
  anchor: PopoverAnchor;
  onClose: () => void;
  onSaveName: (nextName: string) => void;
  onInsertAbove: () => void;
  onInsertBelow: () => void;
  onDelete: () => void;
  onToggleHighlight: () => void;
}) {
  const [draft, setDraft] = useState(rowName);

  useEffect(() => {
    setDraft(rowName);
  }, [rowNum, rowName]);

  const left =
    typeof window !== "undefined"
      ? Math.min(window.innerWidth - 232, Math.max(8, anchor.left))
      : anchor.left;
  const top =
    typeof window !== "undefined"
      ? Math.min(window.innerHeight - 235, Math.max(8, anchor.top))
      : anchor.top;

  return (
    <>
      <div className="fixed inset-0 z-40" onClick={onClose} />
      <div
        style={{ left, top }}
        className="fixed z-50 w-56 rounded-xl border border-[var(--border)] bg-[var(--card)] p-2.5 shadow-xl space-y-2 text-[11px]"
      >
        <div className="flex items-center justify-between text-[10px] font-bold uppercase text-[var(--muted-foreground)] px-0.5">
          <span>Row {rowNum} Actions</span>
          <button
            type="button"
            onClick={onClose}
            className="text-xs hover:text-[var(--error)] cursor-pointer"
          >
            ✕
          </button>
        </div>

        <form
          onSubmit={(e) => {
            e.preventDefault();
            onSaveName(draft);
          }}
          className="flex gap-1"
        >
          <input
            autoFocus
            value={draft}
            onChange={(e) => setDraft(e.target.value)}
            placeholder="Name this row..."
            className="flex-1 min-w-0 px-2 py-1 rounded border border-[var(--border)] bg-[var(--background)] text-[11px] focus:outline-none focus:border-[var(--primary)]"
          />
          <button
            type="submit"
            className="px-2 py-1 rounded bg-slate-900 text-white font-semibold cursor-pointer"
          >
            Save
          </button>
        </form>

        <div className="border-t border-[var(--border)] pt-1.5 space-y-0.5">
          <button
            type="button"
            onClick={onInsertAbove}
            className="w-full text-left px-2 py-1 rounded hover:bg-[var(--background)] cursor-pointer"
          >
            + Insert Row Above
          </button>
          <button
            type="button"
            onClick={onInsertBelow}
            className="w-full text-left px-2 py-1 rounded hover:bg-[var(--background)] cursor-pointer"
          >
            + Insert Row Below
          </button>
          <button
            type="button"
            onClick={() => {
              onToggleHighlight();
              onClose();
            }}
            className="w-full text-left px-2 py-1 rounded hover:bg-[var(--background)] cursor-pointer"
          >
            {isPinned ? "Unhighlight Row" : "Highlight Row"}
          </button>
          {canDelete && (
            <button
              type="button"
              onClick={onDelete}
              className="w-full text-left px-2 py-1 rounded text-[var(--error)] hover:bg-[var(--error)]/10 font-semibold cursor-pointer"
            >
              ✕ Delete Row
            </button>
          )}
        </div>
      </div>
    </>
  );
}

const MONTH_NAMES = [
  "Jan",
  "Feb",
  "Mar",
  "Apr",
  "May",
  "Jun",
  "Jul",
  "Aug",
  "Sep",
  "Oct",
  "Nov",
  "Dec",
];

export function DateCellCalendarPopover({
  value,
  anchor,
  onPickDate,
}: {
  value: string;
  anchor: PopoverAnchor;
  onPickDate: (iso: string) => void;
}) {
  const normalizedIso = toIsoDateStr(value) || "";

  const [view, setView] = useState<{ year: number; month: number }>(() => {
    const m = normalizedIso.match(/^(\d{4})-(\d{2})-(\d{2})/);
    if (m) return { year: Number(m[1]), month: Number(m[2]) - 1 };
    const now = new Date();
    return { year: now.getFullYear(), month: now.getMonth() };
  });

  useEffect(() => {
    const iso = toIsoDateStr(value) || "";
    const m = iso.match(/^(\d{4})-(\d{2})-(\d{2})/);
    if (m) {
      setView({ year: Number(m[1]), month: Number(m[2]) - 1 });
    }
  }, [value]);

  const firstDay = new Date(view.year, view.month, 1).getDay();
  const daysInMonth = new Date(view.year, view.month + 1, 0).getDate();
  const todayIso = new Date().toISOString().slice(0, 10);

  const left =
    typeof window !== "undefined"
      ? Math.min(window.innerWidth - 236, Math.max(8, anchor.left))
      : anchor.left;
  const top =
    typeof window !== "undefined"
      ? Math.min(window.innerHeight - 252, Math.max(8, anchor.top))
      : anchor.top;

  const shiftMonth = (delta: number) => {
    setView((cur) => {
      let m = cur.month + delta;
      let y = cur.year;
      if (m < 0) {
        m = 11;
        y -= 1;
      } else if (m > 11) {
        m = 0;
        y += 1;
      }
      return { year: y, month: m };
    });
  };

  return (
    <div
      onMouseDown={(e) => e.preventDefault()}
      style={{ left, top }}
      className="fixed z-50 w-56 rounded-xl border border-[var(--border)] bg-[var(--card)] p-2.5 shadow-xl text-xs space-y-2"
    >
      <div className="flex items-center justify-between">
        <button
          type="button"
          onClick={() => shiftMonth(-1)}
          className="px-1.5 py-0.5 rounded hover:bg-[var(--background)] font-bold cursor-pointer"
        >
          ‹
        </button>
        <span className="font-bold text-[var(--foreground)]">
          {MONTH_NAMES[view.month]} {view.year}
        </span>
        <button
          type="button"
          onClick={() => shiftMonth(1)}
          className="px-1.5 py-0.5 rounded hover:bg-[var(--background)] font-bold cursor-pointer"
        >
          ›
        </button>
      </div>

      <div className="grid grid-cols-7 gap-0.5 text-center text-[10px] font-semibold text-[var(--muted-foreground)]">
        <span>Su</span>
        <span>Mo</span>
        <span>Tu</span>
        <span>We</span>
        <span>Th</span>
        <span>Fr</span>
        <span>Sa</span>
      </div>

      <div className="grid grid-cols-7 gap-0.5 text-center">
        {Array.from({ length: firstDay }).map((_, idx) => (
          <span key={`pad_${idx}`} />
        ))}
        {Array.from({ length: daysInMonth }, (_, i) => i + 1).map((d) => {
          const iso = `${view.year}-${String(view.month + 1).padStart(
            2,
            "0"
          )}-${String(d).padStart(2, "0")}`;
          const active = normalizedIso === iso;
          return (
            <button
              key={iso}
              type="button"
              onMouseDown={(e) => {
                e.preventDefault();
                onPickDate(iso);
              }}
              className={`h-6 rounded text-[11px] font-mono cursor-pointer ${
                active
                  ? "bg-[var(--primary)] text-[var(--primary-foreground)] font-bold"
                  : "hover:bg-[var(--primary)]/15 hover:text-[var(--primary)]"
              }`}
            >
              {d}
            </button>
          );
        })}
      </div>

      <div className="flex items-center justify-between pt-1 border-t border-[var(--border)] text-[10px]">
        <button
          type="button"
          onMouseDown={(e) => {
            e.preventDefault();
            onPickDate(todayIso);
          }}
          className="text-[var(--primary)] font-semibold hover:underline cursor-pointer"
        >
          Today
        </button>
        <button
          type="button"
          onMouseDown={(e) => {
            e.preventDefault();
            onPickDate("");
          }}
          className="text-[var(--muted-foreground)] hover:text-[var(--error)] cursor-pointer"
        >
          Clear
        </button>
      </div>
    </div>
  );
}
