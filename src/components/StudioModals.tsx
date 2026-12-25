"use client";

import React, { useEffect, useMemo, useRef, useState } from "react";
import {
  autoCollideSimilarValues,
  formatStatVal,
  type BuyStockItem,
} from "@/lib/studioEngine";
import type { ColumnDef, SheetRow } from "@/types/sheet";

interface MergeNamesModalProps {
  open: boolean;
  columns: ColumnDef[];
  rows: SheetRow[];
  initialColKey?: string;
  undoCount?: number;
  lastUndoSummary?: string;
  onUndoLast?: () => void;
  onClose: () => void;
  onApplyRows: (
    nextRows: SheetRow[],
    summary: string,
    extraSteps?: { prevRows: SheetRow[]; summary: string }[]
  ) => void;
}

export function MergeNamesModal({
  open,
  columns,
  rows,
  initialColKey,
  undoCount = 0,
  lastUndoSummary,
  onUndoLast,
  onClose,
  onApplyRows,
}: MergeNamesModalProps) {
  const textCols = useMemo(
    () => columns.filter((c) => !c.virtual && c.type !== "num"),
    [columns]
  );

  const [colKey, setColKey] = useState("");
  const dragValRef = useRef<string | null>(null);
  const [dragOverVal, setDragOverVal] = useState<string | null>(null);
  const [searchQuery, setSearchQuery] = useState("");
  const [selectedVals, setSelectedVals] = useState<string[]>([]);
  const [mergeTargetName, setMergeTargetName] = useState("");
  const [renamingVal, setRenamingVal] = useState<string | null>(null);
  const [renameDraft, setRenameDraft] = useState("");
  const [notice, setNotice] = useState("");
  const wasOpenRef = useRef(false);
  const prevInitColRef = useRef<string | undefined>(undefined);

  // Only initialize column & clear notices when modal opens or initialColKey explicitly changes
  useEffect(() => {
    if (!open) {
      wasOpenRef.current = false;
      prevInitColRef.current = undefined;
      return;
    }
    if (!wasOpenRef.current || prevInitColRef.current !== initialColKey) {
      wasOpenRef.current = true;
      prevInitColRef.current = initialColKey;
      setNotice("");
      setRenamingVal(null);
      setSearchQuery("");
      setSelectedVals([]);
      setMergeTargetName("");
      if (initialColKey && textCols.some((c) => c.key === initialColKey)) {
        setColKey(initialColKey);
      } else if (textCols.length) {
        const pref =
          textCols.find((c) => /material|item|product|spare|vendor|name/i.test(c.label)) ||
          textCols[0];
        setColKey(pref.key);
      }
    }
  }, [open, initialColKey, textCols]);

  const valueCounts = useMemo(() => {
    if (!colKey) return [] as [string, number][];
    const m = new Map<string, number>();
    for (const r of rows) {
      const v = String(r[colKey] ?? "").trim();
      if (v) m.set(v, (m.get(v) || 0) + 1);
    }
    return [...m.entries()].sort((a, b) => b[1] - a[1] || a[0].localeCompare(b[0]));
  }, [rows, colKey]);

  const filteredCounts = useMemo(() => {
    const q = searchQuery.trim().toLowerCase();
    if (!q) return valueCounts;
    return valueCounts.filter(([val]) => val.toLowerCase().includes(q));
  }, [valueCounts, searchQuery]);

  if (!open) return null;

  const mergeValues = (sources: string[], target: string) => {
    const cleanTarget = target.trim();
    const srcSet = new Set(sources.filter((s) => s && s !== cleanTarget));
    if (!colKey || !cleanTarget || srcSet.size === 0) return;

    let count = 0;
    const nextRows = rows.map((r) => {
      const cur = String(r[colKey] ?? "").trim();
      if (srcSet.has(cur)) {
        count++;
        return { ...r, [colKey]: cleanTarget };
      }
      return r;
    });
    if (count === 0) return;

    const colLabel = columns.find((c) => c.key === colKey)?.label || colKey;
    const srcList = [...srcSet];
    const desc =
      srcList.length === 1
        ? `Merged "${srcList[0]}" → "${cleanTarget}" (${count} rows)`
        : `Merged ${srcList.length} spelling(s) → "${cleanTarget}" (${count} rows)`;
    onApplyRows(nextRows, `${desc} in ${colLabel}`);
    setNotice(`${desc} ✓`);
    setSearchQuery("");
    setSelectedVals([]);
    setMergeTargetName("");
  };

  const handleAutoCollide = () => {
    if (!colKey) return;
    const res = autoCollideSimilarValues(rows, colKey);
    if (res.mergedCount === 0) {
      setNotice(
        "No exact punctuation duplicates found — use Search or click blocks below to merge."
      );
      return;
    }
    const colLabel = columns.find((c) => c.key === colKey)?.label || colKey;
    const extraSteps: { prevRows: SheetRow[]; summary: string }[] = [];
    let curRows = rows;
    for (const grp of res.groups) {
      const variantSet = new Set(grp.variants);
      const summary = `Auto-collided ${grp.variants.length} variant(s) → "${grp.target}" in ${colLabel}`;
      extraSteps.push({ prevRows: curRows, summary });
      curRows = curRows.map((r) => {
        const v = String(r[colKey] ?? "").trim();
        return variantSet.has(v) ? { ...r, [colKey]: grp.target } : r;
      });
    }
    onApplyRows(
      curRows,
      `Auto-collided ${res.groups.length} group(s) (${res.mergedCount} rows) in ${colLabel}`,
      extraSteps
    );
    setNotice(
      `Auto-collided ${res.groups.length} exact group(s) across ${res.mergedCount} rows ✓`
    );
  };

  const toggleSelectedVal = (val: string) => {
    setSelectedVals((prev) => {
      const exists = prev.includes(val);
      const next = exists ? prev.filter((v) => v !== val) : [...prev, val];
      if (!mergeTargetName && next.length > 0) {
        setMergeTargetName(next[0]);
      }
      return next;
    });
  };

  const selectAllFiltered = () => {
    if (!filteredCounts.length) return;
    const nextSet = new Set(selectedVals);
    for (const [val] of filteredCounts) nextSet.add(val);
    setSelectedVals([...nextSet]);
    if (!mergeTargetName) {
      setMergeTargetName(filteredCounts[0][0]);
    }
  };

  return (
    <div className="fixed inset-0 z-50 bg-black/50 flex items-center justify-center p-4">
      <div className="bg-[var(--card)] border border-[var(--border)] rounded-xl max-w-xl w-full p-4 space-y-3 shadow-xl text-xs max-h-[88vh] flex flex-col">
        <div className="flex items-center justify-between border-b border-[var(--border)] pb-2">
          <h3 className="font-semibold text-sm">Merge Variants</h3>
          <div className="flex items-center gap-2 shrink-0">
            {undoCount > 0 && onUndoLast && (
              <button
                onClick={() => {
                  onUndoLast();
                  setNotice(
                    lastUndoSummary
                      ? `Undid: ${lastUndoSummary}`
                      : "Reverted last merge."
                  );
                }}
                title={lastUndoSummary ? `Undo: ${lastUndoSummary}` : "Undo last merge"}
                className="px-2.5 py-1 rounded-lg border border-[var(--warn)]/60 bg-[var(--warn)]/10 text-[var(--warn)] font-semibold hover:bg-[var(--warn)]/20 cursor-pointer"
              >
                ↺ Undo ({undoCount})
              </button>
            )}
            <button
              onClick={onClose}
              className="text-[var(--muted-foreground)] hover:underline cursor-pointer"
            >
              Close
            </button>
          </div>
        </div>

        <div className="flex flex-wrap items-center gap-2">
          <select
            value={colKey}
            onChange={(e) => {
              setColKey(e.target.value);
              setNotice("");
              setSearchQuery("");
              setSelectedVals([]);
              setMergeTargetName("");
            }}
            className="flex-1 min-w-[160px] bg-[var(--background)] border border-[var(--border)] rounded-lg px-2.5 py-1.5"
          >
            {textCols.map((c) => (
              <option key={c.key} value={c.key}>
                {c.label}
              </option>
            ))}
          </select>
          <span className="text-[11px] text-[var(--muted-foreground)]">
            ({valueCounts.length} unique)
          </span>
          <button
            onClick={handleAutoCollide}
            className="px-3 py-1.5 rounded-lg bg-[var(--primary)]/10 border border-[var(--primary)]/40 text-[var(--primary)] font-semibold cursor-pointer hover:bg-[var(--primary)]/20"
            title="Safely collapses exact case/space/plural duplicates"
          >
            ⚡ Auto-Collide Exact
          </button>
        </div>

        {/* Search Bar + Click-to-Select Batch Merge (Zero Checkboxes) */}
        <div className="p-2.5 rounded-lg border border-[var(--border)] bg-[var(--background)]/70 space-y-2">
          <div className="flex flex-wrap items-center gap-1.5">
            <input
              type="text"
              value={searchQuery}
              onChange={(e) => setSearchQuery(e.target.value)}
              placeholder="Search items to select (e.g. rk, hindustan)..."
              className="flex-1 min-w-[160px] px-2.5 py-1.5 rounded-lg border border-[var(--border)] bg-[var(--card)] text-xs focus:outline-none focus:border-[var(--primary)]"
            />
            {filteredCounts.length > 0 && (
              <button
                onClick={selectAllFiltered}
                className="px-2.5 py-1.5 rounded-lg border border-[var(--primary)]/50 bg-[var(--primary)]/10 text-[var(--primary)] font-semibold text-[11px] cursor-pointer hover:bg-[var(--primary)]/20"
              >
                Select All ({filteredCounts.length})
              </button>
            )}
            {searchQuery && (
              <button
                onClick={() => setSearchQuery("")}
                className="px-2 py-1.5 rounded-lg border border-[var(--border)] text-[11px] cursor-pointer"
              >
                Clear
              </button>
            )}
          </div>

          {selectedVals.length >= 1 && (
            <div className="flex flex-wrap items-center gap-1.5 pt-1.5 border-t border-[var(--border)]">
              <span className="font-semibold text-[var(--primary)]">
                {selectedVals.length} selected →
              </span>
              <input
                type="text"
                value={mergeTargetName}
                onChange={(e) => setMergeTargetName(e.target.value)}
                onKeyDown={(e) => {
                  if (e.key === "Enter") mergeValues(selectedVals, mergeTargetName);
                }}
                placeholder="Combined target name..."
                className="flex-1 min-w-[130px] px-2 py-1 rounded border border-[var(--primary)] bg-[var(--card)] text-xs focus:outline-none"
              />
              <button
                onClick={() => mergeValues(selectedVals, mergeTargetName)}
                className="px-3 py-1 rounded-lg bg-[var(--primary)] text-[var(--primary-foreground)] font-semibold cursor-pointer"
              >
                Merge Selected
              </button>
              <button
                onClick={() => {
                  setSelectedVals([]);
                  setMergeTargetName("");
                }}
                className="px-2 py-1 rounded border border-[var(--border)] text-[var(--muted-foreground)] cursor-pointer"
              >
                Clear
              </button>
            </div>
          )}
        </div>

        {notice && (
          <div className="px-2.5 py-1.5 rounded-lg border border-[var(--ok)]/40 bg-[var(--ok)]/10 text-[var(--ok)] font-medium">
            {notice}
          </div>
        )}

        <div className="text-[11px] text-[var(--muted-foreground)]">
          Click any item block below to select/unselect ({filteredCounts.length} shown) — or drag onto another block to merge:
        </div>

        <div className="flex-1 overflow-y-auto space-y-1.5 p-2.5 rounded-lg border border-[var(--border)] bg-[var(--background)]/60 max-h-64">
          {filteredCounts.length === 0 ? (
            <p className="text-[var(--muted-foreground)] p-2">
              No matching values in this column.
            </p>
          ) : (
            filteredCounts.map(([val, count]) =>
              renamingVal === val ? (
                <input
                  key={val}
                  autoFocus
                  value={renameDraft}
                  onChange={(e) => setRenameDraft(e.target.value)}
                  onBlur={() => {
                    const next = renameDraft.trim();
                    setRenamingVal(null);
                    if (next && next !== val) mergeValues([val], next);
                  }}
                  onKeyDown={(e) => {
                    if (e.key === "Enter") (e.target as HTMLInputElement).blur();
                    if (e.key === "Escape") setRenamingVal(null);
                  }}
                  className="w-full px-2.5 py-1.5 rounded border border-[var(--primary)] bg-[var(--card)] text-xs focus:outline-none"
                />
              ) : (
                <div
                  key={val}
                  draggable
                  onClick={() => toggleSelectedVal(val)}
                  onDragStart={(e) => {
                    dragValRef.current = val;
                    e.dataTransfer.setData("text/plain", val);
                    e.dataTransfer.effectAllowed = "move";
                  }}
                  onDragOver={(e) => {
                    e.preventDefault();
                    e.dataTransfer.dropEffect = "move";
                    if (dragValRef.current !== val && dragOverVal !== val) {
                      setDragOverVal(val);
                    }
                  }}
                  onDragLeave={() => {
                    if (dragOverVal === val) setDragOverVal(null);
                  }}
                  onDrop={(e) => {
                    e.preventDefault();
                    e.stopPropagation();
                    const src =
                      e.dataTransfer.getData("text/plain") || dragValRef.current;
                    dragValRef.current = null;
                    setDragOverVal(null);
                    if (src && src !== val) mergeValues([src], val);
                  }}
                  onDragEnd={() => {
                    dragValRef.current = null;
                    setDragOverVal(null);
                  }}
                  className={`flex items-center justify-between gap-2 px-2.5 py-1.5 rounded-lg border cursor-pointer select-none transition-colors ${
                    dragOverVal === val
                      ? "border-dashed border-2 border-[var(--primary)] bg-[var(--primary)]/15"
                      : selectedVals.includes(val)
                      ? "border-2 border-[var(--primary)] bg-[var(--primary)]/15"
                      : "border-[var(--border)] bg-[var(--card)] hover:border-[var(--primary)]/60"
                  }`}
                >
                  <div className="flex items-center gap-2 min-w-0 flex-1">
                    <span className="cursor-grab opacity-50 shrink-0" title="Drag onto target item">
                      ⋮⋮
                    </span>
                    {selectedVals.includes(val) && (
                      <span className="px-1.5 py-0.5 rounded bg-[var(--primary)] text-[var(--primary-foreground)] text-[10px] font-bold shrink-0">
                        Selected
                      </span>
                    )}
                    <span className="font-medium truncate">{val}</span>
                    <span className="text-[var(--muted-foreground)] font-mono shrink-0">
                      ({count})
                    </span>
                  </div>
                  <button
                    onClick={(e) => {
                      e.stopPropagation();
                      setRenamingVal(val);
                      setRenameDraft(val);
                    }}
                    title="Rename value across all rows"
                    className="opacity-65 hover:opacity-100 hover:text-[var(--primary)] cursor-pointer shrink-0 px-1"
                  >
                    ✎
                  </button>
                </div>
              )
            )
          )}
        </div>
      </div>
    </div>
  );
}

interface BuyStockModalProps {
  open: boolean;
  items: BuyStockItem[];
  googleFileId: string | null;
  onClose: () => void;
  onJumpToRow: (rowIdx: number) => void;
}

export function BuyStockModal({
  open,
  items,
  googleFileId,
  onClose,
  onJumpToRow,
}: BuyStockModalProps) {
  const [qtyMap, setQtyMap] = useState<Record<string, number>>({});
  const [copied, setCopied] = useState(false);

  useEffect(() => {
    if (!open) return;
    setCopied(false);
    const next: Record<string, number> = {};
    for (const item of items) next[item.id] = item.orderQty;
    setQtyMap(next);
  }, [open, items]);

  if (!open) return null;

  const copyList = async () => {
    const lines = items.map((it) => {
      const q = qtyMap[it.id] ?? it.orderQty;
      return it.isLow
        ? `BUY: ${it.label} (Row ${it.rowIdx + 1}) | ${it.colLabel}: ${formatStatVal(it.curVal)} ${it.op} ${formatStatVal(it.threshold)} | Order Qty: ${q}`
        : `ALERT: ${it.label} (Row ${it.rowIdx + 1}) | ${it.colLabel}: ${formatStatVal(it.curVal)} ${it.op} ${formatStatVal(it.threshold)}`;
    });
    try {
      await navigator.clipboard.writeText(lines.join("\n"));
      setCopied(true);
      setTimeout(() => setCopied(false), 2000);
    } catch {
      // Ignore clipboard permission errors
    }
  };

  return (
    <div className="fixed inset-0 z-50 bg-black/50 flex items-center justify-center p-4">
      <div className="bg-[var(--card)] border border-[var(--border)] rounded-xl max-w-xl w-full p-4 space-y-3 shadow-xl text-xs max-h-[88vh] flex flex-col">
        <div className="flex items-center justify-between border-b border-[var(--border)] pb-2">
          <div>
            <h3 className="font-semibold text-sm text-[var(--error)]">
              ⚠ Flagged / Critical Items ({items.length})
            </h3>
            <p className="text-[var(--muted-foreground)]">
              Highlighted in red on the sheet. Click any Row # to jump straight to that line.
            </p>
          </div>
          <button
            onClick={onClose}
            className="text-[var(--muted-foreground)] hover:underline cursor-pointer"
          >
            Close
          </button>
        </div>

        <div className="flex-1 overflow-y-auto divide-y divide-[var(--border)] border border-[var(--border)] rounded-lg">
          {items.length === 0 ? (
            <div className="p-3 text-[var(--muted-foreground)]">
              No critical items flagged on this sheet.
            </div>
          ) : (
            items.map((it) => (
              <div
                key={it.id}
                className="p-2.5 flex flex-wrap items-center justify-between gap-2 bg-[var(--background)]/50"
              >
                <div className="min-w-0 flex-1">
                  <div className="flex items-center gap-1.5">
                    <button
                      onClick={() => {
                        onClose();
                        onJumpToRow(it.rowIdx);
                      }}
                      className="px-1.5 py-0.5 rounded bg-[var(--primary)]/15 text-[var(--primary)] font-mono font-bold hover:underline cursor-pointer"
                    >
                      R{it.rowIdx + 1}
                    </button>
                    <span className="font-semibold truncate">{it.label}</span>
                  </div>
                  <div className="text-[var(--muted-foreground)] mt-0.5">
                    {it.colLabel}:{" "}
                    <strong className="text-[var(--error)]">
                      {formatStatVal(it.curVal)}
                    </strong>{" "}
                    ({it.op} {formatStatVal(it.threshold)})
                  </div>
                </div>
                {it.isLow && (
                  <label className="flex items-center gap-1.5">
                    <span className="text-[var(--muted-foreground)]">Order Qty:</span>
                    <input
                      type="number"
                      min={0}
                      value={qtyMap[it.id] ?? it.orderQty}
                      onChange={(e) =>
                        setQtyMap((prev) => ({
                          ...prev,
                          [it.id]: Number(e.target.value) || 0,
                        }))
                      }
                      className="w-20 px-2 py-1 rounded border border-[var(--border)] bg-[var(--card)] font-mono text-xs"
                    />
                  </label>
                )}
              </div>
            ))
          )}
        </div>

        <div className="pt-2 border-t border-[var(--border)] flex flex-wrap items-center justify-between gap-2">
          <button
            onClick={copyList}
            className="px-3 py-1.5 rounded-lg border border-[var(--border)] font-medium cursor-pointer hover:border-[var(--primary)]"
          >
            {copied ? "✓ Copied List" : "Copy Purchase / Alert List"}
          </button>
          <div className="flex items-center gap-2">
            {googleFileId && (
              <a
                href={`https://docs.google.com/spreadsheets/d/${googleFileId}/edit`}
                target="_blank"
                rel="noopener noreferrer"
                className="px-3 py-1.5 rounded-lg bg-[var(--primary)] text-[var(--primary-foreground)] font-medium hover:opacity-90"
              >
                Open Google Sheet to Order ↗
              </a>
            )}
            <button
              onClick={onClose}
              className="px-3 py-1.5 rounded-lg border border-[var(--border)] text-[var(--muted-foreground)] cursor-pointer"
            >
              Done
            </button>
          </div>
        </div>
      </div>
    </div>
  );
}
