"use client";

import React, { useCallback, useEffect, useMemo, useRef, useState } from "react";
import { useVirtualizer } from "@tanstack/react-virtual";
import * as XLSX from "xlsx";
import { evaluateOperations, getVisibleColumns } from "@/lib/formulaEngine";
import {
  doesRowMatchMark,
  evaluateCriticalCells,
  normalizeBannerMatrix,
  normalizeExistingDateCols,
  type DropCard,
  type MarkedHighlight,
} from "@/lib/studioEngine";
import { ShareModal } from "@/components/ShareModal";
import { DriveAndSettingsModal, NewSheetModal } from "@/components/Modals";
import { DriveExplorer } from "@/components/DriveExplorer";
import { BuyStockModal, MergeNamesModal } from "@/components/StudioModals";
import { createConfiguredDropCard, ReportStudio } from "@/components/ReportStudio";
import type {
  ColumnDataType,
  ShareConfig,
  SheetRow,
  SheetTabDTO,
  WorkbookDTO,
} from "@/types/sheet";

const TYPE_BADGES: Record<ColumnDataType, string> = {
  char: "Aa",
  num: "#",
  date: "D",
  time: "T",
  boolean: "☑",
  span: "↔",
};

export function LiveOpsApp() {
  const [workbooks, setWorkbooks] = useState<WorkbookDTO[]>([]);
  const [activeWbId, setActiveWbId] = useState<string>("");
  const [loading, setLoading] = useState(true);
  const [guestMode, setGuestMode] = useState(false);

  const [statusMeta, setStatusMeta] = useState({
    signedIn: false,
    userName: null as string | null,
    googleOAuthConfigured: false,
    googleConnected: false,
    googleEmail: null as string | null,
    hasGeminiKey: false,
    usingClientGeminiKey: false,
  });

  // Layout & Theme
  const [isNightMode, setIsNightMode] = useState(false);
  const [drawerOpen, setDrawerOpen] = useState(false);
  const [sheetOpen, setSheetOpen] = useState(true);
  const [reportOpen, setReportOpen] = useState(true);
  const [splitPct, setSplitPct] = useState(42);
  const [gridSearch, setGridSearch] = useState("");
  const [syncNotice, setSyncNotice] = useState("");

  // Modals & Folder Hub
  const [showFolderHub, setShowFolderHub] = useState(false);
  const [driveModalOpen, setDriveModalOpen] = useState(false);
  const [newSheetModalOpen, setNewSheetModalOpen] = useState(false);
  const [shareModalOpen, setShareModalOpen] = useState(false);
  const [mergeModalOpen, setMergeModalOpen] = useState(false);
  const [mergeDefaultColKey, setMergeDefaultColKey] = useState<string | undefined>(undefined);
  const [buyModalOpen, setBuyModalOpen] = useState(false);

  // Workbook rename
  const [renamingWb, setRenamingWb] = useState(false);
  const [wbNameDraft, setWbNameDraft] = useState("");

  // Report Studio state (starts completely empty per user design)
  const [dropCards, setDropCards] = useState<DropCard[]>([]);
  const [markedHighlight, setMarkedHighlight] = useState<MarkedHighlight | null>(null);
  const [jumpFlashRow, setJumpFlashRow] = useState<number | null>(null);
  const [selectedColKey, setSelectedColKey] = useState<string | null>(null);
  const [copiedColKey, setCopiedColKey] = useState<string | null>(null);
  const lastLocalEditRef = useRef<number>(0);

  const shareWbId = useMemo(() => {
    if (typeof window === "undefined") return null;
    return new URLSearchParams(window.location.search).get("wb");
  }, []);

  const refreshAll = useCallback(async (preferWbId?: string) => {
    const queryShare =
      typeof window !== "undefined"
        ? new URLSearchParams(window.location.search).get("wb") || ""
        : "";
    const res = await fetch(
      queryShare ? `/api/workbooks?shareId=${encodeURIComponent(queryShare)}` : "/api/workbooks"
    );
    const data = (await res.json()) as {
      workbooks: WorkbookDTO[];
      status: typeof statusMeta;
    };
    setWorkbooks(data.workbooks);
    setStatusMeta(data.status);
    const shareTargetExists = queryShare && data.workbooks.some((w) => w.id === queryShare);
    const chosenId =
      preferWbId || (shareTargetExists ? queryShare : "") || data.workbooks[0]?.id || "";
    setActiveWbId((prev) =>
      prev && data.workbooks.some((w) => w.id === prev) && !preferWbId && !shareTargetExists
        ? prev
        : chosenId
    );
    setLoading(false);
  }, []);

  useEffect(() => {
    if (typeof window !== "undefined") {
      const sp = new URLSearchParams(window.location.search);
      if (sp.get("google_connected") === "1") {
        setShowFolderHub(true);
        sp.delete("google_connected");
        const nextUrl = sp.toString() ? `${window.location.pathname}?${sp.toString()}` : window.location.pathname;
        window.history.replaceState({}, "", nextUrl);
      }
    }
    refreshAll();
  }, [refreshAll]);

  // Day / Night toggle
  useEffect(() => {
    document.body.classList.remove("theme-day", "theme-night");
    document.body.classList.add(isNightMode ? "theme-night" : "theme-day");
  }, [isNightMode]);

  const activeWb = useMemo(
    () => workbooks.find((w) => w.id === activeWbId) || workbooks[0] || null,
    [workbooks, activeWbId]
  );

  const activeTab = useMemo(() => {
    if (!activeWb) return null;
    return (
      activeWb.tabs.find((t) => t.id === activeWb.activeTabId) ||
      activeWb.tabs[0] ||
      null
    );
  }, [activeWb]);

  const currentRole = activeWb?.currentUserRole || "owner";
  const isOwnerWb = currentRole === "owner";
  const canEditWb = currentRole === "owner" || currentRole === "editor";

  // Reset Report Studio cards when switching tab
  useEffect(() => {
    setDropCards([]);
    setMarkedHighlight(null);
    setGridSearch("");
    setSelectedColKey(null);
    setCopiedColKey(null);
  }, [activeTab?.id]);

  // Ctrl+C on selected column header -> Ctrl+V to drop into Report Studio
  useEffect(() => {
    const onKeyDown = (e: KeyboardEvent) => {
      const tag = (document.activeElement as HTMLElement | null)?.tagName;
      if (tag === "INPUT" || tag === "TEXTAREA" || tag === "SELECT") return;
      if (!(e.ctrlKey || e.metaKey) || !activeTab) return;
      const key = e.key.toLowerCase();
      if (key === "c" && selectedColKey) {
        const col = activeTab.columns.find((c) => c.key === selectedColKey);
        if (col) {
          setCopiedColKey(col.key);
          setSyncNotice(`Copied "${col.label}" — Ctrl+V for Studio`);
          setTimeout(() => setSyncNotice(""), 2200);
        }
      } else if (key === "v" && copiedColKey) {
        const col = activeTab.columns.find((c) => c.key === copiedColKey);
        if (col) {
          e.preventDefault();
          setReportOpen(true);
          setDropCards((prev) => [
            ...prev,
            createConfiguredDropCard(col, activeTab.columns, activeTab.rows),
          ]);
        }
      }
    };
    window.addEventListener("keydown", onKeyDown);
    return () => window.removeEventListener("keydown", onKeyDown);
  }, [activeTab, selectedColKey, copiedColKey]);

  // Auto-sync live Google Sheet data silently when active workbook is linked to Drive
  const syncLinkedSheet = useCallback(async () => {
    if (!activeWb?.googleFileId) return;
    if (Date.now() - lastLocalEditRef.current < 15000) return;
    const suffix = shareWbId && activeWb.id === shareWbId ? "?share=1" : "";
    try {
      const res = await fetch(`/api/workbooks/${activeWb.id}/sync${suffix}`, {
        method: "POST",
      });
      const data = await res.json();
      if (data.synced && data.workbook) {
        setWorkbooks((prev) =>
          prev.map((w) => (w.id === data.workbook.id ? data.workbook : w))
        );
        setSyncNotice("Synced");
        setTimeout(() => setSyncNotice(""), 2000);
      }
    } catch {
      // Silent background retry later
    }
  }, [activeWb?.id, activeWb?.googleFileId, shareWbId]);

  useEffect(() => {
    if (!activeWb?.googleFileId) return;
    const timer = setInterval(syncLinkedSheet, 30000);
    const onFocus = () => {
      syncLinkedSheet();
    };
    window.addEventListener("focus", onFocus);
    return () => {
      clearInterval(timer);
      window.removeEventListener("focus", onFocus);
    };
  }, [activeWb?.googleFileId, syncLinkedSheet]);

  const evalResult = useMemo(() => {
    if (!activeTab) return { rows: [] as SheetRow[], alertRows: new Set<number>() };
    const evaluated = evaluateOperations(
      activeTab.columns,
      activeTab.rows,
      activeTab.operations,
      activeTab.mode
    );
    const fixed = normalizeExistingDateCols(activeTab.columns, evaluated.rows);
    return { columns: fixed.columns, rows: fixed.rows, alertRows: evaluated.alertRows };
  }, [activeTab]);

  const visibleCols = useMemo(
    () => (activeTab ? getVisibleColumns(evalResult.columns || activeTab.columns) : []),
    [activeTab, evalResult.columns]
  );

  const normalizedTab = useMemo(
    () =>
      activeTab
        ? { ...activeTab, columns: evalResult.columns || activeTab.columns }
        : null,
    [activeTab, evalResult.columns]
  );

  const critEval = useMemo(
    () =>
      evaluateCriticalCells({
        columns: visibleCols,
        rows: evalResult.rows,
        dropCards,
      }),
    [visibleCols, evalResult.rows, dropCards]
  );

  const indexedRows = useMemo(() => {
    const q = gridSearch.trim().toLowerCase();
    return evalResult.rows
      .map((r, idx) => ({ r, idx }))
      .filter(({ r }) => {
        if (!q) return true;
        return Object.values(r).some((v) => String(v).toLowerCase().includes(q));
      });
  }, [evalResult.rows, gridSearch]);

  const gridScrollRef = useRef<HTMLDivElement | null>(null);
  const rowVirtualizer = useVirtualizer({
    count: indexedRows.length,
    getScrollElement: () => gridScrollRef.current,
    estimateSize: () => 31,
    overscan: 12,
  });

  const jumpToRow = useCallback(
    (rowIdx0: number) => {
      if (rowIdx0 < 0) return;
      const visualIdx = indexedRows.findIndex((item) => item.idx === rowIdx0);
      if (visualIdx >= 0) {
        rowVirtualizer.scrollToIndex(visualIdx, { align: "center" });
      } else if (gridSearch) {
        setGridSearch("");
        setTimeout(() => {
          rowVirtualizer.scrollToIndex(rowIdx0, { align: "center" });
        }, 40);
      }
      setJumpFlashRow(rowIdx0);
      setTimeout(() => setJumpFlashRow((cur) => (cur === rowIdx0 ? null : cur)), 1500);
    },
    [indexedRows, gridSearch, rowVirtualizer]
  );

  // Persist tab updates (used after Merge Names or column resize)
  const persistTabPatch = useCallback(
    async (mutator: (tab: SheetTabDTO) => SheetTabDTO, auditSummary: string) => {
      if (!activeWb || !activeTab) return;
      lastLocalEditRef.current = Date.now();
      const nextTab = mutator(activeTab);
      const nextTabs = activeWb.tabs.map((t) =>
        t.id === activeTab.id ? nextTab : t
      );
      setWorkbooks((prev) =>
        prev.map((w) => (w.id === activeWb.id ? { ...w, tabs: nextTabs } : w))
      );
      if (!canEditWb) return;
      const res = await fetch(`/api/workbooks/${activeWb.id}`, {
        method: "PATCH",
        headers: { "Content-Type": "application/json" },
        body: JSON.stringify({
          action: "save_workbook",
          viaShareLink: shareWbId === activeWb.id,
          fileName: activeWb.fileName,
          activeTabId: activeWb.activeTabId,
          shareConfig: activeWb.shareConfig,
          tabs: nextTabs,
          auditSummary,
          auditSource: "studio",
        }),
      }).catch(() => null);
      if (res?.ok) {
        const d = await res.json().catch(() => null);
        if (d?.workbook) {
          setWorkbooks((prev) =>
            prev.map((w) => (w.id === d.workbook.id ? d.workbook : w))
          );
        }
      }
    },
    [activeWb, activeTab, canEditWb, shareWbId]
  );

  // Import Excel (.xlsx) / CSV / TSV with banner normalization
  const handleFileImport = async (e: React.ChangeEvent<HTMLInputElement>) => {
    const file = e.target.files?.[0];
    if (!file) return;
    const buf = await file.arrayBuffer();
    const wb = XLSX.read(buf, { cellDates: true });
    const tabs = wb.SheetNames.map((name) => {
      const sheet = wb.Sheets[name];
      const matrix = XLSX.utils.sheet_to_json<(string | number | boolean)[]>(sheet, {
        header: 1,
        defval: "",
      });
      const { columns, rows } = normalizeBannerMatrix(matrix);
      return { name, columns, rows };
    });

    const res = await fetch("/api/workbooks", {
      method: "POST",
      headers: { "Content-Type": "application/json" },
      body: JSON.stringify({ kind: "import", fileName: file.name, tabs }),
    });
    const data = await res.json();
    if (data.workbook) await refreshAll(data.workbook.id);
    e.target.value = "";
  };

  const handleLogout = async () => {
    await fetch("/api/auth/logout", { method: "POST" });
    setGuestMode(false);
    setActiveWbId("");
    setDrawerOpen(false);
    await refreshAll();
  };

  const printSection = (mode: "sheet" | "report") => {
    document.body.classList.remove("print-sheet", "print-report");
    document.body.classList.add(mode === "report" ? "print-report" : "print-sheet");
    window.print();
    setTimeout(() => document.body.classList.remove("print-sheet", "print-report"), 500);
  };

  if (loading) {
    return (
      <div className="min-h-screen flex items-center justify-center text-sm text-[var(--muted-foreground)]">
        Loading Komarla LiveOps...
      </div>
    );
  }

  const googleLoginButton = statusMeta.googleOAuthConfigured ? (
    <a
      href="/api/auth/google"
      className="w-full sm:w-auto px-5 py-2.5 rounded-xl bg-[var(--primary)] text-[var(--primary-foreground)] font-semibold text-sm inline-flex items-center justify-center gap-2.5 hover:opacity-90 shadow-sm"
    >
      <svg className="w-4 h-4 bg-white rounded-full p-0.5 shrink-0" viewBox="0 0 24 24">
        <path fill="#4285F4" d="M23.7 12.3c0-.8-.1-1.6-.2-2.3H12v4.5h6.6c-.3 1.5-1.1 2.8-2.4 3.6v3h3.9c2.3-2.1 3.6-5.2 3.6-8.8z" />
        <path fill="#34A833" d="M12 24c3.3 0 6.1-1.1 8.1-3l-3.9-3c-1.1.7-2.5 1.2-4.2 1.2-3.2 0-6-2.2-7-5.1H1v3.1C3 21.3 7.2 24 12 24z" />
        <path fill="#FBBC05" d="M5 14.1c-.2-.7-.4-1.4-.4-2.1s.1-1.4.4-2.1V6.8H1C.4 8.4 0 10.1 0 12s.4 3.6 1 5.2l4-3.1z" />
        <path fill="#EA4335" d="M12 4.8c1.8 0 3.4.6 4.7 1.8l3.5-3.5C18.1 1.2 15.3 0 12 0 7.2 0 3 2.7 1 6.8l4 3.1c1-2.9 3.8-5.1 7-5.1z" />
      </svg>
      <span>Sign in with Google</span>
    </a>
  ) : (
    <button
      onClick={() => setDriveModalOpen(true)}
      className="w-full sm:w-auto px-5 py-2.5 rounded-xl bg-[var(--primary)] text-[var(--primary-foreground)] font-semibold text-sm inline-flex items-center justify-center gap-2.5 hover:opacity-90 cursor-pointer shadow-sm"
    >
      <svg className="w-4 h-4 bg-white rounded-full p-0.5 shrink-0" viewBox="0 0 24 24">
        <path fill="#4285F4" d="M23.7 12.3c0-.8-.1-1.6-.2-2.3H12v4.5h6.6c-.3 1.5-1.1 2.8-2.4 3.6v3h3.9c2.3-2.1 3.6-5.2 3.6-8.8z" />
        <path fill="#34A833" d="M12 24c3.3 0 6.1-1.1 8.1-3l-3.9-3c-1.1.7-2.5 1.2-4.2 1.2-3.2 0-6-2.2-7-5.1H1v3.1C3 21.3 7.2 24 12 24z" />
        <path fill="#FBBC05" d="M5 14.1c-.2-.7-.4-1.4-.4-2.1s.1-1.4.4-2.1V6.8H1C.4 8.4 0 10.1 0 12s.4 3.6 1 5.2l4-3.1z" />
        <path fill="#EA4335" d="M12 4.8c1.8 0 3.4.6 4.7 1.8l3.5-3.5C18.1 1.2 15.3 0 12 0 7.2 0 3 2.7 1 6.8l4 3.1c1-2.9 3.8-5.1 7-5.1z" />
      </svg>
      <span>Sign in with Google</span>
    </button>
  );

  const sharedModals = (
    <>
      <NewSheetModal
        open={newSheetModalOpen}
        defaultCount={workbooks.length + 1}
        isDirty={false}
        onClose={() => setNewSheetModalOpen(false)}
        onSaveFirstAndCreate={async (name, template) => {
          const res = await fetch("/api/workbooks", {
            method: "POST",
            headers: { "Content-Type": "application/json" },
            body: JSON.stringify({ kind: "template", fileName: name, template }),
          });
          const data = await res.json();
          setNewSheetModalOpen(false);
          setGuestMode(true);
          if (data.workbook) await refreshAll(data.workbook.id);
        }}
        onCreate={async (name, template) => {
          const res = await fetch("/api/workbooks", {
            method: "POST",
            headers: { "Content-Type": "application/json" },
            body: JSON.stringify({ kind: "template", fileName: name, template }),
          });
          const data = await res.json();
          setNewSheetModalOpen(false);
          setGuestMode(true);
          if (data.workbook) await refreshAll(data.workbook.id);
        }}
      />

      <DriveAndSettingsModal
        open={driveModalOpen}
        workbooks={workbooks}
        googleOAuthConfigured={statusMeta.googleOAuthConfigured}
        googleConnected={statusMeta.googleConnected}
        googleEmail={statusMeta.googleEmail}
        hasClientGeminiKey={statusMeta.usingClientGeminiKey}
        hasServerGeminiKey={statusMeta.hasGeminiKey}
        onClose={() => setDriveModalOpen(false)}
        onSelectWorkbook={(id) => {
          setActiveWbId(id);
          setShowFolderHub(false);
          setGuestMode(true);
        }}
        onOpenNewSheet={() => {
          setGuestMode(true);
          setNewSheetModalOpen(true);
        }}
        onWorkbookReady={async (wb) => {
          setDriveModalOpen(false);
          setShowFolderHub(false);
          setGuestMode(true);
          await refreshAll(wb.id);
        }}
        onUploadFile={handleFileImport}
        onSaveGeminiKey={async (key) => {
          await fetch("/api/settings", {
            method: "POST",
            headers: { "Content-Type": "application/json" },
            body: JSON.stringify({ clientGeminiApiKey: key }),
          });
          await refreshAll();
        }}
      />
    </>
  );

  const allowShareGuest = Boolean(shareWbId && activeWb && activeWb.id === shareWbId);
  const showEntryGate = !activeWb || !activeTab || (!statusMeta.signedIn && !guestMode && !allowShareGuest);

  // Full Post-Login Google Drive Folder Hub (always shown right after signing in, when no sheet is open, or via "📁 Folders")
  if (statusMeta.signedIn && (showFolderHub || showEntryGate)) {
    return (
      <div className="min-h-screen flex flex-col justify-between max-w-5xl mx-auto p-4 sm:p-6 space-y-5">
        <header className="bg-[var(--card)] border border-[var(--border)] rounded-2xl px-4 py-3 flex flex-wrap items-center justify-between gap-3 shadow-sm">
          <div className="flex items-center gap-2.5">
            <div className="w-8 h-8 rounded-xl bg-[var(--primary)] text-[var(--primary-foreground)] flex items-center justify-center font-bold text-sm">
              K
            </div>
            <div>
              <h1 className="font-semibold text-base tracking-tight">Komarla LiveOps • Drive Folders</h1>
              <p className="text-xs text-[var(--muted-foreground)]">
                Choose a Drive folder to open a sheet, create a new folder/sheet, or import Excel directly into it.
              </p>
            </div>
          </div>

          <div className="flex flex-wrap items-center gap-2 text-xs">
            {activeWb && activeTab && (
              <button
                onClick={() => setShowFolderHub(false)}
                className="px-3 py-1.5 rounded-lg bg-[var(--primary)] text-[var(--primary-foreground)] font-medium cursor-pointer"
              >
                ← Back to {activeWb.fileName}
              </button>
            )}
            <button
              onClick={() => setIsNightMode((v) => !v)}
              aria-label="Toggle Day or Night theme"
              className="px-2.5 py-1.5 rounded-lg border border-[var(--border)] bg-[var(--background)] cursor-pointer"
            >
              {isNightMode ? "🌙 Night" : "☀️ Day"}
            </button>
            <button
              onClick={handleLogout}
              className="px-3 py-1.5 rounded-lg border border-[var(--border)] text-[var(--error)] font-medium cursor-pointer hover:bg-[var(--background)]"
            >
              Sign out
            </button>
          </div>
        </header>

        <main className="flex-1 space-y-4">
          <section className="bg-[var(--card)] border border-[var(--border)] rounded-2xl p-4 sm:p-5 shadow-sm">
            <DriveExplorer
              googleConnected={statusMeta.googleConnected}
              googleOAuthConfigured={statusMeta.googleOAuthConfigured}
              googleEmail={statusMeta.googleEmail}
              onWorkbookReady={async (wb) => {
                setShowFolderHub(false);
                setGuestMode(true);
                await refreshAll(wb.id);
              }}
            />
          </section>

          {workbooks.length > 0 && (
            <section className="bg-[var(--card)] border border-[var(--border)] rounded-2xl p-4 shadow-sm space-y-2.5 text-xs">
              <div className="flex items-center justify-between">
                <h2 className="font-semibold text-sm">Recently Linked Workspace Sheets</h2>
                <button
                  onClick={() => {
                    setGuestMode(true);
                    setNewSheetModalOpen(true);
                  }}
                  className="text-[var(--link)] font-medium hover:underline cursor-pointer"
                >
                  + New Local Blank Sheet
                </button>
              </div>
              <div className="grid grid-cols-1 sm:grid-cols-2 lg:grid-cols-3 gap-2">
                {workbooks.map((wb) => (
                  <button
                    key={wb.id}
                    onClick={() => {
                      setActiveWbId(wb.id);
                      setShowFolderHub(false);
                      setGuestMode(true);
                    }}
                    className="text-left p-3 rounded-xl border border-[var(--border)] bg-[var(--background)] hover:border-[var(--primary)] cursor-pointer flex items-center justify-between gap-2"
                  >
                    <div className="min-w-0">
                      <div className="font-semibold truncate">{wb.fileName}</div>
                      <div className="text-[11px] text-[var(--muted-foreground)] truncate">
                        {wb.tabs.map((t) => t.name).join(" • ")}
                      </div>
                    </div>
                    <span className="text-[var(--link)] font-medium shrink-0">Open →</span>
                  </button>
                ))}
              </div>
            </section>
          )}
        </main>

        <footer className="pt-2 border-t border-[var(--border)] flex items-center justify-between text-[11px] text-[var(--muted-foreground)]">
          <span>Signed in as {statusMeta.googleEmail}</span>
          <div className="flex items-center gap-3">
            <a href="/privacy" className="hover:underline text-[var(--link)]">Privacy Policy</a>
            <a href="/terms" className="hover:underline text-[var(--link)]">Terms of Service</a>
          </div>
        </footer>

        {sharedModals}
      </div>
    );
  }

  if (showEntryGate) {
    return (
      <div className="min-h-screen flex flex-col justify-between max-w-4xl mx-auto p-6">
        <div className="flex items-center justify-between">
          <div className="flex items-center gap-2.5">
            <div className="w-9 h-9 rounded-xl bg-[var(--primary)] text-[var(--primary-foreground)] flex items-center justify-center font-bold text-base shadow-sm">
              K
            </div>
            <div>
              <h1 className="font-semibold text-base tracking-tight">Komarla LiveOps</h1>
              <p className="text-xs text-[var(--muted-foreground)]">
                Lightweight Google Sheets Analytics &amp; Drag-and-Drop Report Studio
              </p>
            </div>
          </div>
          <button
            onClick={() => setIsNightMode((v) => !v)}
            aria-label="Toggle Day or Night theme"
            className="px-3 py-1.5 rounded-lg border border-[var(--border)] bg-[var(--card)] text-xs cursor-pointer"
          >
            {isNightMode ? "🌙 Night" : "☀️ Day"}
          </button>
        </div>

        <div className="my-auto py-10 space-y-6">
          <div className="bg-[var(--card)] border border-[var(--border)] rounded-2xl p-6 sm:p-8 shadow-sm space-y-5">
            <div className="space-y-2 max-w-2xl">
              <span className="inline-block px-2.5 py-0.5 rounded-full bg-[var(--background)] border border-[var(--border)] text-[11px] font-medium text-[var(--primary)]">
                Google Sheets–First • Isolated Drive Workspace
              </span>
              <h2 className="text-2xl sm:text-3xl font-bold tracking-tight">
                Edit in Google Sheets, drag columns here for instant reports.
              </h2>
              <p className="text-sm text-[var(--muted-foreground)] leading-relaxed">
                Sign in with your Google account to browse Drive folders, auto-sync live Google Sheets,
                drop any column into Report Studio for Total/Min/Max/Avg or Year-wise breakdowns, merge duplicate names, and spot critical low stock or high cost lines in red.
              </p>
            </div>

            <div className="grid grid-cols-1 sm:grid-cols-3 gap-3 text-xs">
              <div className="p-3.5 rounded-xl border border-[var(--border)] bg-[var(--background)] space-y-1">
                <div className="font-semibold">📁 Drive Folder Browser</div>
                <p className="text-[var(--muted-foreground)]">
                  Pick your Drive folder, link a Google Sheet, and edit directly in Google Sheets with auto-sync.
                </p>
              </div>
              <div className="p-3.5 rounded-xl border border-[var(--border)] bg-[var(--background)] space-y-1">
                <div className="font-semibold">🧲 Empty Drag-Drop Studio</div>
                <p className="text-[var(--muted-foreground)]">
                  Drag any column header to compute Full or Year-wise Total, Min/Max Row links, Unique Items &amp; Marked Reports.
                </p>
              </div>
              <div className="p-3.5 rounded-xl border border-[var(--border)] bg-[var(--background)] space-y-1">
                <div className="font-semibold">🔴 Critical Red Alerts</div>
                <p className="text-[var(--muted-foreground)]">
                  Spot low closing stock or high costs highlighted in red and jump straight to flagged rows.
                </p>
              </div>
            </div>
          </div>
        </div>

        <footer className="bg-[var(--card)] border border-[var(--border)] rounded-2xl p-5 shadow-sm space-y-3">
          {statusMeta.signedIn ? (
            <div className="flex flex-wrap items-center justify-between gap-3">
              <div className="flex flex-wrap items-center gap-2 text-xs">
                {statusMeta.googleConnected && (
                  <button
                    onClick={() => setDriveModalOpen(true)}
                    className="px-4 py-2 rounded-xl bg-[var(--primary)] text-[var(--primary-foreground)] font-semibold cursor-pointer"
                  >
                    Connect from Google Drive
                  </button>
                )}
                <button
                  onClick={() => {
                    setGuestMode(true);
                    setNewSheetModalOpen(true);
                  }}
                  className="px-3.5 py-2 rounded-xl bg-[var(--primary)] text-[var(--primary-foreground)] font-semibold cursor-pointer"
                >
                  + New Blank Sheet
                </button>
                <label className="px-3.5 py-2 rounded-xl border border-[var(--border)] font-medium hover:border-[var(--primary)] cursor-pointer">
                  Import .xlsx / .csv
                  <input
                    type="file"
                    accept=".xlsx,.xls,.csv,.tsv,.txt"
                    onChange={async (e) => {
                      setGuestMode(true);
                      await handleFileImport(e);
                    }}
                    className="hidden"
                  />
                </label>
              </div>
              <div className="flex items-center gap-2 text-xs">
                <span className="text-[var(--muted-foreground)]">{statusMeta.googleEmail}</span>
                <button
                  onClick={handleLogout}
                  className="px-3 py-1.5 rounded-xl border border-[var(--border)] text-[var(--error)] font-medium cursor-pointer hover:bg-[var(--background)]"
                >
                  Sign out
                </button>
              </div>
            </div>
          ) : (
            <div className="space-y-3">
              <div className="flex flex-wrap items-center justify-between gap-3">
                {googleLoginButton}
                <span className="text-xs text-[var(--muted-foreground)]">
                  Google Sign-In is required to access &amp; sync your Drive spreadsheets.
                </span>
              </div>
              {!statusMeta.googleOAuthConfigured && (
                <p className="text-xs text-[var(--muted-foreground)]">
                  Add real <code className="px-1 py-0.5 rounded bg-[var(--background)] border border-[var(--border)]">GOOGLE_CLIENT_ID</code> &amp;{" "}
                  <code className="px-1 py-0.5 rounded bg-[var(--background)] border border-[var(--border)]">GOOGLE_CLIENT_SECRET</code> in <code className="px-1 py-0.5 rounded bg-[var(--background)] border border-[var(--border)]">.env</code> to connect Google Drive OAuth.
                </p>
              )}
            </div>
          )}

          <div className="pt-2 border-t border-[var(--border)] flex items-center justify-between text-[11px] text-[var(--muted-foreground)]">
            <span>Komarla LiveOps • Multi-User Operations Studio</span>
            <div className="flex items-center gap-3">
              <a href="/privacy" className="hover:underline text-[var(--link)]">Privacy Policy</a>
              <a href="/terms" className="hover:underline text-[var(--link)]">Terms of Service</a>
            </div>
          </div>
        </footer>

        {sharedModals}
      </div>
    );
  }

  const shareIcon =
    activeWb.shareConfig.generalAccess === "anyone"
      ? "🌐"
      : activeWb.shareConfig.people.length > 0
      ? "👥"
      : "🔒";
  const virtualItems = rowVirtualizer.getVirtualItems();
  const paddingTop = virtualItems.length > 0 ? virtualItems[0].start : 0;
  const paddingBottom =
    virtualItems.length > 0
      ? rowVirtualizer.getTotalSize() - virtualItems[virtualItems.length - 1].end
      : 0;

  return (
    <div className="w-full max-w-[1600px] mx-auto p-2.5 sm:p-4 space-y-2.5">
      {/* Slim Google Sheets–First Top Bar */}
      <header className="bg-[var(--card)] border border-[var(--border)] rounded-xl px-3.5 py-2 flex flex-wrap items-center justify-between gap-2 shadow-sm">
        <div className="flex flex-wrap items-center gap-2 min-w-0">
          <button
            onClick={() => setDrawerOpen(true)}
            className="px-2.5 py-1.5 rounded-lg border border-[var(--border)] text-xs font-medium cursor-pointer hover:border-[var(--primary)]"
          >
            ☰ Sheets
          </button>
          <div className="w-7 h-7 rounded-lg bg-[var(--primary)] text-[var(--primary-foreground)] flex items-center justify-center font-bold text-xs">
            K
          </div>
          <span className="font-semibold text-sm tracking-tight">Komarla LiveOps</span>

          {/* Linked Sheet Badge + Inline Rename */}
          <div className="inline-flex items-center gap-1 rounded-full border border-[var(--border)] px-2.5 py-0.5 text-xs">
            {renamingWb ? (
              <input
                autoFocus
                value={wbNameDraft}
                onChange={(e) => setWbNameDraft(e.target.value)}
                onBlur={async () => {
                  const clean = wbNameDraft.trim();
                  setRenamingWb(false);
                  if (clean && clean !== activeWb.fileName) {
                    setWorkbooks((prev) =>
                      prev.map((w) => (w.id === activeWb.id ? { ...w, fileName: clean } : w))
                    );
                    await fetch(`/api/workbooks/${activeWb.id}`, {
                      method: "PATCH",
                      headers: { "Content-Type": "application/json" },
                      body: JSON.stringify({ action: "rename_workbook", fileName: clean }),
                    });
                  }
                }}
                onKeyDown={(e) => {
                  if (e.key === "Enter") (e.target as HTMLInputElement).blur();
                  if (e.key === "Escape") setRenamingWb(false);
                }}
                className="w-44 bg-[var(--background)] border border-[var(--primary)] rounded px-1.5 py-0 text-xs font-medium focus:outline-none"
              />
            ) : (
              <>
                <span
                  onDoubleClick={() => {
                    if (!canEditWb) return;
                    setWbNameDraft(activeWb.fileName);
                    setRenamingWb(true);
                  }}
                  className="inline-flex items-center gap-1.5 text-[var(--success)] font-medium cursor-pointer"
                >
                  <span className="w-1.5 h-1.5 rounded-full bg-[var(--success)]" />
                  {activeWb.fileName}
                </span>
                <span className="ml-1 px-1.5 py-0.5 rounded border border-[var(--border)] text-[10px] uppercase font-semibold tracking-wide text-[var(--muted-foreground)]">
                  {canEditWb ? currentRole : `🔒 ${currentRole}`}
                </span>
              </>
            )}
          </div>

          {activeWb.googleFileId && (
            <>
              <span className="inline-flex items-center gap-1 px-2 py-0.5 rounded-full border border-[var(--border)] text-[11px] text-[var(--ok)] font-medium">
                <span className="w-1.5 h-1.5 rounded-full bg-[var(--ok)] animate-pulse" />
                {syncNotice || "Auto-Sync Live"}
              </span>
              <a
                href={`https://docs.google.com/spreadsheets/d/${activeWb.googleFileId}/edit`}
                target="_blank"
                rel="noopener noreferrer"
                className="px-2.5 py-1 rounded-lg bg-[var(--background)] border border-[var(--border)] text-xs font-medium text-[var(--link)] hover:border-[var(--primary)]"
              >
                Edit in Google Sheets ↗
              </a>
            </>
          )}
        </div>

        <div className="flex flex-wrap items-center gap-2 text-xs">
          <button
            onClick={() => {
              if (sheetOpen && !reportOpen) setReportOpen(true);
              setSheetOpen((v) => !v);
            }}
            className="px-2.5 py-1.5 rounded-lg border border-[var(--border)] bg-[var(--background)] font-medium cursor-pointer hover:border-[var(--primary)]"
          >
            {sheetOpen ? "Hide Sheet" : "Show Sheet"}
          </button>

          <button
            onClick={() => setShareModalOpen(true)}
            className="px-2.5 py-1.5 rounded-lg border border-[var(--border)] bg-[var(--background)] font-medium cursor-pointer hover:border-[var(--primary)] inline-flex items-center gap-1.5"
          >
            <span>{shareIcon}</span>
            <span>Share</span>
          </button>

          <button
            onClick={() => setIsNightMode((v) => !v)}
            role="switch"
            aria-checked={isNightMode}
            title="Switch Day / Night Vision"
            className="relative inline-flex items-center w-12 h-6 rounded-full border border-[var(--border)] bg-[var(--background)] p-0.5 cursor-pointer"
          >
            <span
              className={`w-5 h-5 rounded-full bg-[var(--card)] border border-[var(--border)] shadow-sm flex items-center justify-center transition-transform duration-200 ${
                isNightMode ? "translate-x-6" : "translate-x-0"
              }`}
            >
              {isNightMode ? (
                <svg className="w-3.5 h-3.5" viewBox="0 0 24 24" fill="#93c5fd" stroke="#60a5fa" strokeWidth="1.8">
                  <path d="M21 12.79A9 9 0 1 1 11.21 3 7 7 0 0 0 21 12.79z" />
                </svg>
              ) : (
                <svg className="w-3.5 h-3.5" viewBox="0 0 24 24" fill="#f59e0b" stroke="#f59e0b" strokeWidth="2">
                  <circle cx="12" cy="12" r="4" />
                  <path d="M12 2v2M12 20v2M4.93 4.93l1.41 1.41M17.66 17.66l1.41 1.41M2 12h2M20 12h2M4.93 19.07l1.41-1.41M17.66 6.34l1.41-1.41" />
                </svg>
              )}
            </span>
          </button>

          <button
            onClick={() => setReportOpen((v) => !v)}
            className="px-3 py-1.5 rounded-lg bg-[var(--primary)] text-[var(--primary-foreground)] font-medium cursor-pointer hover:opacity-90"
          >
            {reportOpen ? "Hide Studio" : "Open Report Studio"}
          </button>
        </div>
      </header>

      {/* Slide-Over Left Drawer */}
      {drawerOpen && (
        <>
          <div
            onClick={() => setDrawerOpen(false)}
            className="fixed inset-0 z-40 bg-black/40"
          />
          <aside className="fixed top-0 left-0 z-50 h-full w-72 bg-[var(--card)] border-r border-[var(--border)] p-4 flex flex-col gap-4 overflow-y-auto shadow-xl text-xs">
            <div className="flex items-center justify-between border-b border-[var(--border)] pb-2.5">
              <span className="font-semibold text-sm">Linked Sheets &amp; Drive</span>
              <button
                onClick={() => setDrawerOpen(false)}
                className="text-[var(--muted-foreground)] hover:underline cursor-pointer"
              >
                Close
              </button>
            </div>
            <div className="space-y-2">
              <button
                onClick={() => {
                  setDrawerOpen(false);
                  if (statusMeta.signedIn) setShowFolderHub(true);
                  else setDriveModalOpen(true);
                }}
                className="w-full px-3 py-2 rounded-lg bg-[var(--primary)] text-[var(--primary-foreground)] font-medium cursor-pointer text-left"
              >
                📁 My Drive Folders
              </button>
              <label className="block w-full px-3 py-2 rounded-lg border border-[var(--border)] font-medium cursor-pointer hover:border-[var(--primary)] text-left">
                Import .xlsx / .csv File
                <input
                  type="file"
                  accept=".xlsx,.xls,.csv,.tsv,.txt"
                  onChange={(e) => {
                    handleFileImport(e);
                    setDrawerOpen(false);
                  }}
                  className="hidden"
                />
              </label>
              <button
                onClick={() => {
                  setDrawerOpen(false);
                  printSection("sheet");
                }}
                className="w-full px-3 py-2 rounded-lg border border-[var(--border)] font-medium cursor-pointer hover:border-[var(--primary)] text-left"
              >
                Print Active Sheet
              </button>
            </div>

            <div className="space-y-1.5 flex-1">
              <div className="font-semibold uppercase tracking-wide text-[var(--muted-foreground)]">
                Workspace Files
              </div>
              <div className="space-y-1.5">
                {workbooks.map((w) => (
                  <div
                    key={w.id}
                    className={`w-full px-2.5 py-2 rounded-lg border flex items-center justify-between gap-1.5 ${
                      w.id === activeWb.id
                        ? "border-[var(--primary)] bg-[var(--background)] font-semibold"
                        : "border-[var(--border)] hover:opacity-90"
                    }`}
                  >
                    <button
                      onClick={() => {
                        setActiveWbId(w.id);
                        setDrawerOpen(false);
                      }}
                      className="flex-1 text-left min-w-0 cursor-pointer"
                    >
                      <div className="flex items-center justify-between gap-1">
                        <span className="truncate">{w.fileName}</span>
                        <span className="opacity-75 shrink-0">
                          {w.shareConfig.generalAccess === "anyone" ? "🌐" : "🔒"}
                        </span>
                      </div>
                      <div className="text-[var(--muted-foreground)] font-normal mt-0.5">
                        {w.tabs.length} tabs {w.googleFileId ? "• Google Sheet" : ""}
                      </div>
                    </button>
                    {w.currentUserRole === "owner" && workbooks.length > 1 && (
                      <button
                        onClick={async (e) => {
                          e.stopPropagation();
                          await fetch(`/api/workbooks/${w.id}`, { method: "DELETE" });
                          await refreshAll(w.id === activeWb.id ? undefined : activeWb.id);
                        }}
                        title="Remove from workspace"
                        className="px-1.5 py-0.5 rounded text-[var(--muted-foreground)] hover:text-[var(--error)] font-bold cursor-pointer"
                      >
                        ×
                      </button>
                    )}
                  </div>
                ))}
              </div>
            </div>

            {/* Bottom Account Sign In / Out */}
            <div className="pt-3 border-t border-[var(--border)] space-y-2">
              {statusMeta.signedIn ? (
                <div className="space-y-1.5">
                  <div className="text-[var(--muted-foreground)] truncate">
                    Signed in: <strong className="text-[var(--foreground)]">{statusMeta.googleEmail}</strong>
                  </div>
                  <button
                    onClick={handleLogout}
                    className="w-full px-3 py-1.5 rounded-lg border border-[var(--border)] text-[var(--error)] font-medium cursor-pointer hover:bg-[var(--background)]"
                  >
                    Sign out
                  </button>
                </div>
              ) : (
                <a
                  href="/api/auth/google"
                  className="block w-full text-center px-3 py-2 rounded-lg bg-[var(--primary)] text-[var(--primary-foreground)] font-medium"
                >
                  Sign in with Google
                </a>
              )}
            </div>
          </aside>
        </>
      )}

      {/* Main Split Workspace */}
      <main className="flex flex-col md:flex-row items-stretch gap-2.5 w-full min-w-0">
        {/* LEFT: Lightweight Sheet Preview + Drag Column Headers */}
        {sheetOpen && (
        <section
          id="sheet-pane"
          style={{ flex: reportOpen ? `0 0 ${splitPct}%` : "1 1 100%" }}
          className="bg-[var(--card)] border border-[var(--border)] rounded-xl overflow-hidden min-w-0 flex flex-col shadow-sm"
        >
          <div className="px-3.5 py-2 border-b border-[var(--border)] flex flex-wrap items-center justify-between gap-2">
            <div className="min-w-0">
              <h2 className="font-semibold text-sm truncate">
                {activeWb.fileName} › {activeTab.name}
              </h2>
              <p className="text-xs text-[var(--muted-foreground)] truncate">
                Drag any column header into Report Studio → {activeWb.googleFileId ? "• Auto-synced with Google Sheets" : "• Edits live in Google Sheets or CSV"}
              </p>
            </div>
            <div className="flex items-center gap-2 no-print">
              <input
                type="text"
                value={gridSearch}
                onChange={(e) => setGridSearch(e.target.value)}
                placeholder="Search rows..."
                className="bg-[var(--background)] border border-[var(--border)] rounded-lg px-2.5 py-1 text-xs w-32 focus:outline-none focus:border-[var(--primary)]"
              />
              <span className="text-xs px-2 py-0.5 rounded border border-[var(--border)] text-[var(--muted-foreground)] whitespace-nowrap">
                {indexedRows.length} rows
              </span>
            </div>
          </div>

          {/* Slim Critical Stock / Alert Prompt Strip */}
          {critEval.stockBanner && (
            <div className="px-3.5 py-2 border-b border-[var(--error)]/40 bg-[var(--error)]/10 flex flex-wrap items-center justify-between gap-2 text-xs">
              <div className="flex items-center gap-2 font-medium text-[var(--error)]">
                <span>⚠</span>
                {critEval.stockBanner.kind === "sheet_crit" ? (
                  <span>
                    <strong>{critEval.stockBanner.lowCount}</strong> item(s) below{" "}
                    <strong>{critEval.stockBanner.critCol.label}</strong> highlighted in red.{" "}
                    <strong>Want to buy stock?</strong>
                  </span>
                ) : (
                  <span>
                    <strong>{critEval.stockBanner.hitCount}</strong> alert hit(s) on{" "}
                    <strong>{critEval.stockBanner.colLabels.join(", ")}</strong> highlighted in red.
                  </span>
                )}
              </div>
              <button
                onClick={() => setBuyModalOpen(true)}
                className="px-3 py-1 rounded-lg bg-[var(--error)] text-white font-semibold cursor-pointer hover:opacity-90"
              >
                {critEval.stockBanner.kind === "sheet_crit"
                  ? "Yes — Buy Stock"
                  : "View Flagged Rows"}
              </button>
            </div>
          )}

          {/* Marked-Highlight Active Banner Strip */}
          {markedHighlight && (
            <div className="px-3.5 py-1.5 border-b border-[var(--primary)]/30 bg-[var(--primary)]/10 flex items-center justify-between gap-2 text-xs">
              <span>
                Marked in blue:{" "}
                <strong>
                  {markedHighlight.matchVal === "__ALL__"
                    ? `All non-empty "${markedHighlight.cardLabel}"`
                    : `${markedHighlight.cardLabel} = "${markedHighlight.matchVal}"`}
                </strong>
              </span>
              <button
                onClick={() => setMarkedHighlight(null)}
                className="text-[var(--link)] hover:underline font-medium cursor-pointer"
              >
                Clear Mark
              </button>
            </div>
          )}

          {/* Virtualized Clean 1-Row Header Table */}
          <div
            ref={gridScrollRef}
            id="grid-scroll-box"
            className="overflow-auto flex-1 min-h-[420px] max-h-[580px] relative select-none"
          >
            <table
              className="table-fixed text-left border-collapse text-xs"
              style={{ width: `${44 + visibleCols.reduce((s, c) => s + (c.width || 125), 0)}px` }}
            >
              <thead className="sticky top-0 z-10 bg-[var(--card)] border-b border-[var(--border)] text-[var(--muted-foreground)]">
                <tr>
                  <th
                    style={{ width: 44 }}
                    className="px-1.5 py-2 text-center font-mono border-r border-[var(--border)]"
                  >
                    #
                  </th>
                  {visibleCols.map((c) => {
                    const isCritCol = critEval.criticalColKeys.has(c.key);
                    const isSelectedCol = selectedColKey === c.key;
                    return (
                      <th
                        key={c.key}
                        draggable
                        onClick={() => setSelectedColKey(c.key)}
                        onDragStart={(e) => {
                          e.dataTransfer.setData("text/plain", c.key);
                          e.dataTransfer.effectAllowed = "copy";
                        }}
                        style={{ width: c.width || 125 }}
                        title="Drag column header into Report Studio (or click + Ctrl+C / Ctrl+V)"
                        className={`relative px-2 py-2 border-r border-[var(--border)] cursor-grab active:cursor-grabbing ${
                          isCritCol
                            ? "col-critical-header"
                            : isSelectedCol
                            ? "col-header-selected"
                            : "hover:bg-[var(--background)]"
                        }`}
                      >
                        <div className="flex items-center justify-between gap-1 pr-1.5">
                          <div className="flex items-center gap-1 min-w-0">
                            <span className="opacity-50 shrink-0">⋮⋮</span>
                            <span className="truncate font-semibold text-[var(--foreground)]">
                              {c.label}
                            </span>
                          </div>
                          <div className="flex items-center gap-1 shrink-0">
                            {isCritCol && (
                              <span className="px-1 py-0 rounded bg-[var(--error)] text-white text-[9px] font-bold">
                                ALERT
                              </span>
                            )}
                            <span className="px-1 py-0.5 rounded border border-[var(--border)] font-mono text-[10px] opacity-75">
                              {TYPE_BADGES[c.type] || "Aa"}
                            </span>
                          </div>
                        </div>

                        {/* Column width resizer */}
                        <div
                          onMouseDown={(e) => {
                            e.stopPropagation();
                            e.preventDefault();
                            const startX = e.clientX;
                            const startW = c.width || 125;
                            const onMove = (ev: MouseEvent) => {
                              const nextW = Math.max(70, Math.min(360, startW + (ev.clientX - startX)));
                              setWorkbooks((prev) =>
                                prev.map((wb) =>
                                  wb.id !== activeWb.id
                                    ? wb
                                    : {
                                        ...wb,
                                        tabs: wb.tabs.map((t) =>
                                          t.id !== activeTab.id
                                            ? t
                                            : {
                                                ...t,
                                                columns: t.columns.map((col) =>
                                                  col.key === c.key ? { ...col, width: nextW } : col
                                                ),
                                              }
                                        ),
                                      }
                                )
                              );
                            };
                            const onUp = () => {
                              window.removeEventListener("mousemove", onMove);
                              window.removeEventListener("mouseup", onUp);
                            };
                            window.addEventListener("mousemove", onMove);
                            window.addEventListener("mouseup", onUp);
                          }}
                          className="absolute top-0 right-0 w-1.5 h-full cursor-col-resize hover:bg-[var(--primary)]/50"
                        />
                      </th>
                    );
                  })}
                </tr>
              </thead>
              <tbody className="divide-y divide-[var(--border)]">
                {paddingTop > 0 && (
                  <tr>
                    <td style={{ height: `${paddingTop}px` }} colSpan={visibleCols.length + 1} />
                  </tr>
                )}
                {virtualItems.map((vRow) => {
                  const item = indexedRows[vRow.index];
                  if (!item) return null;
                  const { r, idx } = item;
                  const isCritRow = critEval.criticalRows.has(idx) || evalResult.alertRows.has(idx);
                  const isMarkedRow = doesRowMatchMark(r, visibleCols, markedHighlight);
                  const isJumpFlash = jumpFlashRow === idx;

                  return (
                    <tr
                      key={idx}
                      className={`${
                        isCritRow
                          ? "row-critical-hit"
                          : isMarkedRow
                          ? "row-marked-hit"
                          : idx % 2 === 1
                          ? "bg-[var(--row-alt)]"
                          : ""
                      } ${isJumpFlash ? "row-jump-flash" : ""}`}
                    >
                      <td className="px-1.5 py-1.5 text-center font-mono text-[var(--muted-foreground)] border-r border-[var(--border)] bg-[var(--background)]/50">
                        {idx + 1}
                      </td>
                      {visibleCols.map((c) => {
                        const val = r[c.key] ?? "";
                        const isCritCol = critEval.criticalColKeys.has(c.key);
                        const critHitKind = critEval.criticalCellMap.get(`${idx}:${c.key}`);
                        return (
                          <td
                            key={c.key}
                            className={`px-2 py-1.5 border-r border-[var(--border)] truncate ${
                              critHitKind
                                ? "cell-critical-hit"
                                : isCritCol
                                ? "col-critical-cell"
                                : ""
                            }`}
                          >
                            {critHitKind && <span className="mr-1">⚠</span>}
                            <span>
                              {c.type === "boolean" ? (val ? "Yes" : "No") : String(val)}
                            </span>
                          </td>
                        );
                      })}
                    </tr>
                  );
                })}
                {paddingBottom > 0 && (
                  <tr>
                    <td style={{ height: `${paddingBottom}px` }} colSpan={visibleCols.length + 1} />
                  </tr>
                )}
              </tbody>
            </table>
          </div>

          {/* Clean Bottom Sheet Tabs */}
          <div className="px-3 py-1.5 border-t border-[var(--border)] bg-[var(--background)] flex items-center gap-1.5 overflow-x-auto no-print">
            {activeWb.tabs.map((t) => {
              const active = t.id === activeTab.id;
              return (
                <button
                  key={t.id}
                  onClick={() => {
                    setWorkbooks((prev) =>
                      prev.map((w) => (w.id === activeWb.id ? { ...w, activeTabId: t.id } : w))
                    );
                  }}
                  className={`px-2.5 py-1 rounded-md border text-xs font-medium cursor-pointer ${
                    active
                      ? "border-[var(--primary)] bg-[var(--card)] text-[var(--primary)] font-semibold"
                      : "border-transparent text-[var(--muted-foreground)] hover:bg-[var(--card)]"
                  }`}
                >
                  {t.name}
                </button>
              );
            })}
          </div>
        </section>
        )}

        {/* Splitter */}
        {sheetOpen && reportOpen && (
          <div
            onMouseDown={() => {
              const onMove = (e: MouseEvent) => {
                const w = window.innerWidth;
                setSplitPct(Math.max(25, Math.min(72, Math.round((e.clientX / w) * 100))));
              };
              const onUp = () => {
                window.removeEventListener("mousemove", onMove);
                window.removeEventListener("mouseup", onUp);
              };
              window.addEventListener("mousemove", onMove);
              window.addEventListener("mouseup", onUp);
            }}
            id="split-resizer"
            className="hidden md:flex w-1.5 cursor-col-resize items-center justify-center rounded hover:bg-[var(--primary)]/30 no-print"
          >
            <div className="w-0.5 h-10 bg-[var(--border)] rounded" />
          </div>
        )}

        {/* RIGHT: Empty Drag-and-Drop Report Studio */}
        {reportOpen && normalizedTab && (
          <ReportStudio
            tab={normalizedTab}
            rows={evalResult.rows}
            dropCards={dropCards}
            setDropCards={setDropCards}
            markedHighlight={markedHighlight}
            setMarkedHighlight={setMarkedHighlight}
            cardHitMap={critEval.cardHitMap}
            criticalRowsCount={critEval.buyItems.length}
            hasStockBuyHits={critEval.buyItems.some((b) => b.isLow)}
            onJumpToRow={jumpToRow}
            onOpenMergeModal={(colKey) => {
              setMergeDefaultColKey(colKey);
              setMergeModalOpen(true);
            }}
            onOpenBuyModal={() => setBuyModalOpen(true)}
            onPrintReport={() => printSection("report")}
          />
        )}
      </main>

      {/* Modals */}
      {sharedModals}

      <MergeNamesModal
        open={mergeModalOpen}
        columns={visibleCols}
        rows={activeTab.rows}
        initialColKey={mergeDefaultColKey}
        onClose={() => setMergeModalOpen(false)}
        onApplyRows={(nextRows, summary) => {
          persistTabPatch((tab) => ({ ...tab, rows: nextRows }), summary);
        }}
      />

      <BuyStockModal
        open={buyModalOpen}
        items={critEval.buyItems}
        googleFileId={activeWb.googleFileId}
        onClose={() => setBuyModalOpen(false)}
        onJumpToRow={jumpToRow}
      />

      <ShareModal
        open={shareModalOpen}
        workbookId={activeWb.id}
        googleFileId={activeWb.googleFileId}
        fileName={activeWb.fileName}
        config={activeWb.shareConfig}
        isOwner={isOwnerWb}
        onClose={() => setShareModalOpen(false)}
        onSaveShare={async (next: ShareConfig) => {
          if (!isOwnerWb) return;
          const res = await fetch(`/api/workbooks/${activeWb.id}`, {
            method: "PATCH",
            headers: { "Content-Type": "application/json" },
            body: JSON.stringify({ action: "update_share", shareConfig: next }),
          });
          const d = await res.json();
          if (d.workbook) {
            setWorkbooks((prev) => prev.map((w) => (w.id === d.workbook.id ? d.workbook : w)));
          }
        }}
      />
    </div>
  );
}
