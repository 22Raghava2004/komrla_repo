"use client";

import React, { useEffect, useMemo, useState } from "react";
import { BLANK_SHEET_LAYOUT, type SavedLayout } from "@/lib/savedLayouts";
import { toIsoDateStr } from "@/lib/studioEngine";
import type { ColumnDef, SheetRow, SheetTabDTO, StudioReportState } from "@/types/sheet";

function looksLikeDataHeaders(columns: ColumnDef[]): boolean {
  const vis = columns.filter((c) => !c.virtual);
  if (vis.length === 0) return false;
  let valueLike = 0;
  for (const c of vis) {
    const s = c.label.trim();
    if (!s) continue;
    if (/^-?[\d,]+(\.\d+)?$/.test(s) || toIsoDateStr(s)) {
      valueLike++;
    }
  }
  return valueLike >= 2 || (valueLike >= 1 && valueLike * 2 >= vis.length);
}

export function NewTabModal({
  open,
  onClose,
  defaultTabName,
  currentTab,
  savedLayouts,
  creating,
  onCreateTab,
  onDeleteLayout,
}: {
  open: boolean;
  onClose: () => void;
  defaultTabName: string;
  currentTab: SheetTabDTO | null;
  savedLayouts: SavedLayout[];
  creating: boolean;
  onCreateTab: (params: {
    tabName: string;
    columns: ColumnDef[];
    rows: SheetRow[];
    mode: SheetTabDTO["mode"];
    anchorDateCol?: string | null;
    operations: string[];
    studioReport?: StudioReportState;
  }) => Promise<void>;
  onDeleteLayout: (layoutId: string) => void;
}) {
  const [tabName, setTabName] = useState(defaultTabName);
  const [selectedId, setSelectedId] = useState<string>("builtin_blank");

  useEffect(() => {
    if (!open) return;
    setTabName(defaultTabName);
    setSelectedId(currentTab ? "copy_current" : "builtin_blank");
  }, [open, defaultTabName, currentTab]);

  const options = useMemo<SavedLayout[]>(() => {
    const list: SavedLayout[] = [];
    if (currentTab) {
      list.push({
        id: "copy_current",
        name: `Same Layout as "${currentTab.name}"`,
        description: `${currentTab.columns.filter((c) => !c.virtual).length} columns + formulas from active tab`,
        builtIn: true,
        mode: currentTab.mode || "generic",
        anchorDateCol: currentTab.anchorDateCol ?? null,
        columns: currentTab.columns
          .filter((c) => !c.virtual)
          .map((c) => ({ ...c, virtual: false })),
        operations: Array.isArray(currentTab.operations) ? [...currentTab.operations] : [],
      });
    }
    return [...list, ...savedLayouts, BLANK_SHEET_LAYOUT];
  }, [currentTab, savedLayouts]);

  const selectedLayout = options.find((o) => o.id === selectedId) || options[0];

  if (!open) return null;

  return (
    <div className="fixed inset-0 z-50 bg-black/50 flex items-center justify-center p-4 no-print">
      <div className="w-full max-w-xl rounded-2xl border border-[var(--border)] bg-[var(--card)] shadow-2xl overflow-hidden text-xs">
        <div className="px-4 py-3 border-b border-[var(--border)] flex items-center justify-between">
          <div>
            <h3 className="font-semibold text-sm">Add New Tab &amp; Choose Layout</h3>
            <p className="text-[11px] text-[var(--muted-foreground)]">
              Create a new tab from a saved layout, the active tab, or blank columns.
            </p>
          </div>
          <button
            onClick={onClose}
            className="text-[var(--muted-foreground)] hover:text-[var(--foreground)] cursor-pointer text-sm px-1.5"
          >
            ✕
          </button>
        </div>

        <div className="p-4 space-y-3 max-h-[75vh] overflow-y-auto">
          <label className="block space-y-1">
            <span className="font-medium text-[var(--muted-foreground)]">New Tab Name</span>
            <input
              type="text"
              value={tabName}
              onChange={(e) => setTabName(e.target.value)}
              placeholder="e.g. MAY-2026 or Rollers 2026"
              className="w-full px-3 py-2 rounded-lg border border-[var(--border)] bg-[var(--background)] text-xs focus:outline-none focus:border-[var(--primary)]"
            />
          </label>

          <div className="space-y-1.5">
            <div className="font-medium text-[var(--muted-foreground)]">Select Column Layout</div>
            <div className="grid grid-cols-1 sm:grid-cols-2 gap-2">
              {options.map((opt) => {
                const active = opt.id === selectedLayout?.id;
                return (
                  <div
                    key={opt.id}
                    onClick={() => setSelectedId(opt.id)}
                    role="button"
                    tabIndex={0}
                    onKeyDown={(e) => {
                      if (e.key === "Enter" || e.key === " ") setSelectedId(opt.id);
                    }}
                    className={`text-left p-2.5 rounded-xl border transition cursor-pointer flex flex-col justify-between gap-2 ${
                      active
                        ? "border-[var(--primary)] bg-[var(--primary)]/10 ring-1 ring-[var(--primary)]/30"
                        : "border-[var(--border)] bg-[var(--background)]/60 hover:border-[var(--primary)]/60"
                    }`}
                  >
                    <div className="space-y-1.5">
                      <div className="flex items-center justify-between gap-1.5">
                        <span className="font-semibold truncate">{opt.name}</span>
                        <span className="px-1.5 py-0.5 rounded border border-[var(--border)] bg-[var(--card)] text-[10px] shrink-0">
                          {opt.columns.filter((c) => !c.virtual).length} cols
                        </span>
                      </div>
                      {opt.description && (
                        <p className="text-[11px] text-[var(--muted-foreground)] line-clamp-1">
                          {opt.description}
                        </p>
                      )}
                      <div className="flex flex-wrap gap-1">
                        {opt.columns
                          .filter((c) => !c.virtual)
                          .slice(0, 5)
                          .map((c) => (
                            <span
                              key={c.key}
                              className="px-1.5 py-0.5 rounded bg-[var(--card)] border border-[var(--border)] text-[10px] truncate max-w-[90px]"
                            >
                              {c.label}
                            </span>
                          ))}
                        {opt.columns.filter((c) => !c.virtual).length > 5 && (
                          <span className="text-[10px] text-[var(--muted-foreground)] px-1">
                            +{opt.columns.filter((c) => !c.virtual).length - 5} more
                          </span>
                        )}
                      </div>
                    </div>
                    {!opt.builtIn && (
                      <button
                        type="button"
                        onClick={(e) => {
                          e.stopPropagation();
                          onDeleteLayout(opt.id);
                        }}
                        className="w-full py-1 rounded-lg border border-[var(--error)]/30 bg-[var(--error)]/10 text-[var(--error)] font-medium text-[11px] hover:bg-[var(--error)]/20 cursor-pointer"
                      >
                        Cancel Saved Layout
                      </button>
                    )}
                  </div>
                );
              })}
            </div>
          </div>
        </div>

        <div className="px-4 py-3 border-t border-[var(--border)] bg-[var(--background)] flex items-center justify-end gap-2">
          <button
            type="button"
            onClick={onClose}
            className="px-3 py-1.5 rounded-lg border border-[var(--border)] hover:bg-[var(--card)] cursor-pointer"
          >
            Cancel
          </button>
          <button
            type="button"
            disabled={creating || !selectedLayout}
            onClick={async () => {
              if (!selectedLayout) return;
              const visCols = selectedLayout.columns.filter((c) => !c.virtual);
              const emptyRow = Object.fromEntries(visCols.map((c) => [c.key, ""]));
              await onCreateTab({
                tabName: tabName.trim() || defaultTabName,
                columns: visCols.map((c) => ({ ...c })),
                rows: [{ ...emptyRow }, { ...emptyRow }],
                mode: selectedLayout.mode || "generic",
                anchorDateCol: selectedLayout.anchorDateCol ?? null,
                operations: [...(selectedLayout.operations || [])],
                studioReport: selectedLayout.studioReport,
              });
            }}
            className="px-4 py-1.5 rounded-lg bg-[var(--primary)] text-[var(--primary-foreground)] font-semibold cursor-pointer disabled:opacity-50"
          >
            {creating ? "Creating..." : "+ Create Tab"}
          </button>
        </div>
      </div>
    </div>
  );
}

export function SaveLayoutModal({
  open,
  onClose,
  tab,
  saving,
  onSave,
}: {
  open: boolean;
  onClose: () => void;
  tab: SheetTabDTO;
  saving: boolean;
  onSave: (name: string, includeReport: boolean) => Promise<void>;
}) {
  const [name, setName] = useState(`${tab.name} Layout`);
  const [includeReport, setIncludeReport] = useState(true);

  useEffect(() => {
    if (!open) return;
    setName(`${tab.name} Layout`);
    setIncludeReport(Boolean(tab.styles?.studioReport?.dropCards?.length));
  }, [open, tab]);

  if (!open) return null;
  const visCols = tab.columns.filter((c) => !c.virtual);

  return (
    <div className="fixed inset-0 z-50 bg-black/50 flex items-center justify-center p-4 no-print">
      <div className="w-full max-w-md rounded-2xl border border-[var(--border)] bg-[var(--card)] shadow-2xl overflow-hidden text-xs">
        <div className="px-4 py-3 border-b border-[var(--border)] flex items-center justify-between">
          <div>
            <h3 className="font-semibold text-sm">Save Sheet as Reusable Layout</h3>
            <p className="text-[11px] text-[var(--muted-foreground)]">
              Save headers, formulas, and Report Studio setup to reuse on any tab or Excel import.
            </p>
          </div>
          <button
            onClick={onClose}
            className="text-[var(--muted-foreground)] hover:text-[var(--foreground)] cursor-pointer text-sm px-1.5"
          >
            ✕
          </button>
        </div>

        <div className="p-4 space-y-3">
          <label className="block space-y-1">
            <span className="font-medium text-[var(--muted-foreground)]">Layout Name</span>
            <input
              type="text"
              value={name}
              onChange={(e) => setName(e.target.value)}
              placeholder="e.g. Monthly Store Stock Template"
              className="w-full px-3 py-2 rounded-lg border border-[var(--border)] bg-[var(--background)] text-xs focus:outline-none focus:border-[var(--primary)]"
            />
          </label>

          <div className="space-y-1">
            <div className="text-[11px] text-[var(--muted-foreground)]">
              Columns ({visCols.length}):
            </div>
            <div className="flex flex-wrap gap-1 max-h-24 overflow-y-auto p-2 rounded-lg bg-[var(--background)] border border-[var(--border)]">
              {visCols.map((c) => (
                <span
                  key={c.key}
                  className="px-2 py-0.5 rounded bg-[var(--card)] border border-[var(--border)] text-[10px]"
                >
                  {c.label}
                </span>
              ))}
            </div>
          </div>

          <label className="flex items-center gap-2 cursor-pointer select-none">
            <input
              type="checkbox"
              checked={includeReport}
              onChange={(e) => setIncludeReport(e.target.checked)}
              className="rounded border-[var(--border)]"
            />
            <span>Include Report Studio cards &amp; marked columns</span>
          </label>
        </div>

        <div className="px-4 py-3 border-t border-[var(--border)] bg-[var(--background)] flex items-center justify-end gap-2">
          <button
            type="button"
            onClick={onClose}
            className="px-3 py-1.5 rounded-lg border border-[var(--border)] hover:bg-[var(--card)] cursor-pointer"
          >
            Cancel
          </button>
          <button
            type="button"
            disabled={saving || !name.trim()}
            onClick={() => onSave(name.trim(), includeReport)}
            className="px-4 py-1.5 rounded-lg bg-[var(--primary)] text-[var(--primary-foreground)] font-semibold cursor-pointer disabled:opacity-50"
          >
            {saving ? "Saving..." : "Save Layout"}
          </button>
        </div>
      </div>
    </div>
  );
}

export function FixHeadersLayoutModal({
  open,
  onClose,
  tab,
  savedLayouts,
  onApplyLayout,
  onPromoteRow,
  onDeleteLayout,
}: {
  open: boolean;
  onClose: () => void;
  tab: SheetTabDTO;
  savedLayouts: SavedLayout[];
  onApplyLayout: (layout: SavedLayout, restoreHeadersAsFirstRow: boolean) => void;
  onPromoteRow: (rowIdx0: number) => void;
  onDeleteLayout: (layoutId: string) => void;
}) {
  const [modeTab, setModeTab] = useState<"layout" | "promote">("layout");
  const needsHeaderRestore = useMemo(() => looksLikeDataHeaders(tab.columns), [tab.columns]);
  const [restoreHeadersAsRow1, setRestoreHeadersAsRow1] = useState(false);

  useEffect(() => {
    if (!open) return;
    setRestoreHeadersAsRow1(needsHeaderRestore);
    setModeTab("layout");
  }, [open, needsHeaderRestore]);

  if (!open) return null;

  const visCols = tab.columns.filter((c) => !c.virtual);

  return (
    <div className="fixed inset-0 z-50 bg-black/50 flex items-center justify-center p-4 no-print">
      <div className="w-full max-w-2xl rounded-2xl border border-[var(--border)] bg-[var(--card)] shadow-2xl overflow-hidden text-xs">
        <div className="px-4 py-3 border-b border-[var(--border)] flex items-center justify-between">
          <div>
            <h3 className="font-semibold text-sm">Fix Headers &amp; Apply Saved Layout</h3>
            <p className="text-[11px] text-[var(--muted-foreground)]">
              Fix Excel imports where data values became headers, or apply any saved column layout.
            </p>
          </div>
          <button
            onClick={onClose}
            className="text-[var(--muted-foreground)] hover:text-[var(--foreground)] cursor-pointer text-sm px-1.5"
          >
            ✕
          </button>
        </div>

        <div className="px-4 pt-3 flex items-center gap-2 border-b border-[var(--border)]">
          <button
            type="button"
            onClick={() => setModeTab("layout")}
            className={`px-3 py-1.5 text-xs font-medium border-b-2 -mb-px cursor-pointer ${
              modeTab === "layout"
                ? "border-[var(--primary)] text-[var(--primary)]"
                : "border-transparent text-[var(--muted-foreground)]"
            }`}
          >
            Apply Saved Layout ({savedLayouts.length})
          </button>
          <button
            type="button"
            onClick={() => setModeTab("promote")}
            className={`px-3 py-1.5 text-xs font-medium border-b-2 -mb-px cursor-pointer ${
              modeTab === "promote"
                ? "border-[var(--primary)] text-[var(--primary)]"
                : "border-transparent text-[var(--muted-foreground)]"
            }`}
          >
            Use an Existing Row as Headers
          </button>
        </div>

        <div className="p-4 space-y-3 max-h-[70vh] overflow-y-auto">
          {modeTab === "layout" ? (
            <>
              {needsHeaderRestore && (
                <div className="p-2.5 rounded-xl border border-[var(--border)] bg-[var(--background)] space-y-2">
                  <div className="text-[11px] text-[var(--muted-foreground)]">
                    Current column headers:{" "}
                    <span className="font-mono text-[var(--foreground)]">
                      {visCols.slice(0, 6).map((c) => c.label).join(" | ")}
                      {visCols.length > 6 ? " ..." : ""}
                    </span>
                  </div>
                  <label className="flex items-center gap-2 cursor-pointer select-none">
                    <input
                      type="checkbox"
                      checked={restoreHeadersAsRow1}
                      onChange={(e) => setRestoreHeadersAsRow1(e.target.checked)}
                      className="rounded border-[var(--border)]"
                    />
                    <strong>Push current headers down into Row 1 data</strong>
                  </label>
                </div>
              )}

              {savedLayouts.length === 0 ? (
                <div className="p-4 rounded-xl border border-dashed border-[var(--border)] bg-[var(--background)]/60 text-center space-y-1">
                  <div className="font-semibold">No saved layouts yet</div>
                  <p className="text-[11px] text-[var(--muted-foreground)]">
                    Click <strong>Save as Layout</strong> on any sheet tab to save its columns, or switch to{" "}
                    <strong>Use an Existing Row as Headers</strong> above.
                  </p>
                </div>
              ) : (
                <div className="grid grid-cols-1 sm:grid-cols-2 gap-2">
                  {savedLayouts.map((layout) => (
                    <div
                      key={layout.id}
                      className="p-3 rounded-xl border border-[var(--border)] bg-[var(--background)]/70 flex flex-col justify-between gap-2.5"
                    >
                      <div className="space-y-1.5">
                        <div className="flex items-center justify-between gap-1.5">
                          <span className="font-semibold truncate">{layout.name}</span>
                          <span className="px-1.5 py-0.5 rounded bg-[var(--card)] border border-[var(--border)] text-[10px] text-[var(--muted-foreground)] shrink-0">
                            {layout.columns.filter((c) => !c.virtual).length} cols
                          </span>
                        </div>
                        <div className="flex flex-wrap gap-1">
                          {layout.columns
                            .filter((c) => !c.virtual)
                            .slice(0, 6)
                            .map((c) => (
                              <span
                                key={c.key}
                                className="px-1.5 py-0.5 rounded bg-[var(--card)] border border-[var(--border)] text-[10px]"
                              >
                                {c.label}
                              </span>
                            ))}
                        </div>
                      </div>
                      <div className="grid grid-cols-2 gap-1.5 pt-1 border-t border-[var(--border)]">
                        <button
                          type="button"
                          onClick={() => {
                            onApplyLayout(layout, restoreHeadersAsRow1);
                            onClose();
                          }}
                          className="py-1.5 rounded-lg bg-[var(--primary)] text-[var(--primary-foreground)] font-semibold cursor-pointer hover:opacity-90"
                        >
                          Apply Layout
                        </button>
                        <button
                          type="button"
                          onClick={() => onDeleteLayout(layout.id)}
                          className="py-1.5 rounded-lg border border-[var(--error)]/40 bg-[var(--error)]/10 text-[var(--error)] font-semibold cursor-pointer hover:bg-[var(--error)]/20"
                        >
                          Cancel Layout
                        </button>
                      </div>
                    </div>
                  ))}
                </div>
              )}
            </>
          ) : (
            <div className="space-y-2">
              <p className="text-[11px] text-[var(--muted-foreground)]">
                Pick the row below that actually contains your table column names (rows above it will be removed):
              </p>
              <div className="space-y-1.5">
                {tab.rows.slice(0, 10).map((row, idx) => (
                  <button
                    key={idx}
                    type="button"
                    onClick={() => {
                      onPromoteRow(idx);
                      onClose();
                    }}
                    className="w-full text-left p-2.5 rounded-xl border border-[var(--border)] bg-[var(--background)] hover:border-[var(--primary)] cursor-pointer flex items-center justify-between gap-2"
                  >
                    <div className="min-w-0 flex-1 truncate">
                      <span className="font-mono text-[10px] text-[var(--muted-foreground)] mr-2">
                        Row {idx + 1}:
                      </span>
                      <span className="font-medium">
                        {visCols
                          .slice(0, 6)
                          .map((c) => String(row[c.key] ?? ""))
                          .filter(Boolean)
                          .join(" | ") || "(empty row)"}
                      </span>
                    </div>
                    <span className="px-2 py-0.5 rounded border border-[var(--border)] text-[10px] font-semibold shrink-0">
                      Use as Headers
                    </span>
                  </button>
                ))}
                {tab.rows.length === 0 && (
                  <div className="text-[var(--muted-foreground)] py-4 text-center">
                    No rows available to promote.
                  </div>
                )}
              </div>
            </div>
          )}
        </div>

        <div className="px-4 py-3 border-t border-[var(--border)] bg-[var(--background)] flex justify-end">
          <button
            type="button"
            onClick={onClose}
            className="px-3 py-1.5 rounded-lg border border-[var(--border)] hover:bg-[var(--card)] cursor-pointer"
          >
            Close
          </button>
        </div>
      </div>
    </div>
  );
}

export function LookerLinkModal({
  open,
  onClose,
  fileName,
  googleFileId,
  initialUrl,
  saving,
  onSaveUrl,
}: {
  open: boolean;
  onClose: () => void;
  fileName: string;
  googleFileId: string;
  initialUrl?: string;
  saving: boolean;
  onSaveUrl: (nextUrl: string) => Promise<void>;
}) {
  const [urlDraft, setUrlDraft] = useState(initialUrl || "");

  useEffect(() => {
    if (!open) return;
    setUrlDraft(initialUrl || "");
  }, [open, initialUrl]);

  if (!open) return null;

  const autoConnectUrl = `https://lookerstudio.google.com/reporting/create?ds.ds0.connector=googleSheets&ds.ds0.spreadsheetId=${encodeURIComponent(
    googleFileId
  )}`;

  return (
    <div className="fixed inset-0 z-50 bg-black/50 flex items-center justify-center p-4 no-print">
      <div className="w-full max-w-lg rounded-2xl border border-[var(--border)] bg-[var(--card)] shadow-2xl overflow-hidden text-xs">
        <div className="px-4 py-3 border-b border-[var(--border)] flex items-center justify-between">
          <div>
            <h3 className="font-semibold text-sm">Looker Studio Report Link</h3>
            <p className="text-[11px] text-[var(--muted-foreground)]">
              Save an existing Looker Studio analysis report URL for <strong>{fileName}</strong>, or leave blank to auto-connect this sheet.
            </p>
          </div>
          <button
            onClick={onClose}
            className="text-[var(--muted-foreground)] hover:text-[var(--foreground)] cursor-pointer text-sm px-1.5"
          >
            ✕
          </button>
        </div>

        <div className="p-4 space-y-3">
          <label className="block space-y-1">
            <span className="font-medium text-[var(--muted-foreground)]">
              Existing Looker Studio Report URL
            </span>
            <input
              type="url"
              value={urlDraft}
              onChange={(e) => setUrlDraft(e.target.value)}
              placeholder="https://lookerstudio.google.com/reporting/..."
              className="w-full px-3 py-2 rounded-lg border border-[var(--border)] bg-[var(--background)] text-xs focus:outline-none focus:border-[var(--primary)]"
            />
          </label>
          <div className="text-[11px] text-[var(--muted-foreground)] break-all bg-[var(--background)] p-2 rounded-lg border border-[var(--border)]">
            Auto-connect URL: <span className="font-mono">{autoConnectUrl}</span>
          </div>
        </div>

        <div className="px-4 py-3 border-t border-[var(--border)] bg-[var(--background)] flex flex-wrap items-center justify-between gap-2">
          <button
            type="button"
            disabled={saving}
            onClick={() => onSaveUrl("")}
            className="px-3 py-1.5 rounded-lg border border-[var(--border)] text-[var(--muted-foreground)] hover:text-[var(--foreground)] cursor-pointer"
          >
            Reset to Auto-Connect
          </button>
          <div className="flex items-center gap-2">
            <button
              type="button"
              onClick={onClose}
              className="px-3 py-1.5 rounded-lg border border-[var(--border)] hover:bg-[var(--card)] cursor-pointer"
            >
              Cancel
            </button>
            <button
              type="button"
              disabled={saving}
              onClick={() => onSaveUrl(urlDraft.trim())}
              className="px-4 py-1.5 rounded-lg bg-[var(--primary)] text-[var(--primary-foreground)] font-semibold cursor-pointer disabled:opacity-50"
            >
              {saving ? "Saving..." : "Save Link"}
            </button>
          </div>
        </div>
      </div>
    </div>
  );
}
