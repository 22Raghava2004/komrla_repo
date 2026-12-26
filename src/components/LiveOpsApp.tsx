"use client";

import React, { useCallback, useEffect, useMemo, useRef, useState } from "react";
import { useVirtualizer } from "@tanstack/react-virtual";
import * as XLSX from "xlsx";
import { evaluateOperations, getVisibleColumns } from "@/lib/formulaEngine";
import {
  hasStudioReportContent,
  mergeWorkbooksRefresh,
  mergeWorkbookUpdate,
  normalizeStudioGraphs,
} from "@/lib/workbookState";
import {
  applyLayoutToTab,
  doesRowMatchMark,
  evaluateCriticalCells,
  normalizeBannerMatrix,
  normalizeExistingDateCols,
  promoteRowToHeaders,
  type DropCard,
  type MarkedHighlight,
} from "@/lib/studioEngine";
import {
  buildLayoutFromTab,
  loadLocalSavedLayouts,
  mergeSavedLayouts,
  saveLocalSavedLayouts,
  type SavedLayout,
} from "@/lib/savedLayouts";
import { downloadReportAsPdf } from "@/lib/pdfReportExport";
import { ShareModal } from "@/components/ShareModal";
import { DriveAndSettingsModal, NewSheetModal } from "@/components/Modals";
import { DriveExplorer } from "@/components/DriveExplorer";
import {
  FixHeadersLayoutModal,
  LookerLinkModal,
  NewTabModal,
  SaveLayoutModal,
} from "@/components/LayoutModals";
import { BuyStockModal, MergeNamesModal } from "@/components/StudioModals";
import {
  ColumnHeadingPopover,
  DateCellCalendarPopover,
  RowHeadingPopover,
  type PopoverAnchor,
} from "@/components/SheetGridMenus";
import {
  createConfiguredDropCard,
  ReportStudio,
  type GraphAxisPickTarget,
} from "@/components/ReportStudio";
import type {
  ColumnDataType,
  ColumnDef,
  MinimalGraphState,
  ShareConfig,
  SheetRow,
  SheetStyles,
  SheetTabDTO,
  StudioReportState,
  WorkbookDTO,
} from "@/types/sheet";

type StepUndoEntry =
  | { kind: "rows"; tabId: string; prevRows: SheetRow[]; summary: string }
  | {
      kind: "layout";
      tabId: string;
      prevColumns: ColumnDef[];
      prevRows: SheetRow[];
      prevMode: SheetTabDTO["mode"];
      prevAnchorDateCol: string | null;
      prevOperations: string[];
      prevStyles: SheetStyles;
      summary: string;
    }
  | { kind: "delete_tab"; tabId: string; tabName: string; summary: string };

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
  const [hubBreadcrumb, setHubBreadcrumb] = useState<{ id: string; name: string }[]>([
    { id: "root", name: "My Drive" },
  ]);
  const [drivePathsByWb, setDrivePathsByWb] = useState<
    Record<string, { id: string; name: string }[]>
  >(() => {
    if (typeof window === "undefined") return {};
    try {
      const raw = window.localStorage.getItem("komarla_drive_paths_v1");
      return raw ? (JSON.parse(raw) as Record<string, { id: string; name: string }[]>) : {};
    } catch {
      return {};
    }
  });
  const [driveModalOpen, setDriveModalOpen] = useState(false);
  const [newSheetModalOpen, setNewSheetModalOpen] = useState(false);
  const [shareModalOpen, setShareModalOpen] = useState(false);
  const [mergeModalOpen, setMergeModalOpen] = useState(false);
  const [mergeDefaultColKey, setMergeDefaultColKey] = useState<string | undefined>(undefined);
  const [buyModalOpen, setBuyModalOpen] = useState(false);
  const [savedLayouts, setSavedLayouts] = useState<SavedLayout[]>([]);
  const [newTabModalOpen, setNewTabModalOpen] = useState(false);
  const [creatingTab, setCreatingTab] = useState(false);
  const [saveLayoutModalOpen, setSaveLayoutModalOpen] = useState(false);
  const [savingLayout, setSavingLayout] = useState(false);
  const [fixHeadersModalOpen, setFixHeadersModalOpen] = useState(false);
  const [lookerModalOpen, setLookerModalOpen] = useState(false);
  const [savingLookerUrl, setSavingLookerUrl] = useState(false);

  // Workbook rename
  const [renamingWb, setRenamingWb] = useState(false);
  const [wbNameDraft, setWbNameDraft] = useState("");

  // Report Studio state (persisted per sheet tab & in Google Drive folder)
  const [dropCards, setDropCards] = useState<DropCard[]>([]);
  const [markedHighlight, setMarkedHighlight] = useState<MarkedHighlight | null>(null);
  const [markedCols, setMarkedCols] = useState<string[]>([]);
  const [minimalGraphs, setMinimalGraphs] = useState<MinimalGraphState[]>([]);
  const [pickingGraphAxis, setPickingGraphAxis] = useState<GraphAxisPickTarget | null>(null);
  const [reportSaveStatus, setReportSaveStatus] = useState<string>("");
  const [jumpFlashRow, setJumpFlashRow] = useState<number | null>(null);
  const [pinnedGraphRow, setPinnedGraphRow] = useState<number | null>(null);
  const [editingCell, setEditingCell] = useState<{ rowIdx: number; colKey: string } | null>(null);
  const [cellDraft, setCellDraft] = useState<string>("");
  const [dateCellAnchor, setDateCellAnchor] = useState<PopoverAnchor | null>(null);
  const [colMenu, setColMenu] = useState<{ colKey: string; anchor: PopoverAnchor } | null>(null);
  const [rowMenu, setRowMenu] = useState<{ rowIdx: number; anchor: PopoverAnchor } | null>(null);
  const [selectedColKey, setSelectedColKey] = useState<string | null>(null);
  const [copiedColKey, setCopiedColKey] = useState<string | null>(null);
  const [selectedCell, setSelectedCell] = useState<{ rowIdx: number; colKey: string } | null>(null);
  const [copiedCellText, setCopiedCellText] = useState<string | null>(null);
  const lastLocalEditRef = useRef<number>(0);
  const selectedTabByWbRef = useRef<Record<string, string>>({});
  const loadedReportSnapshotRef = useRef<{ tabId: string; json: string }>({
    tabId: "",
    json: "",
  });
  const pendingReportSaveRef = useRef<{
    wbId: string;
    tabId: string;
    studioReport: StudioReportState;
    hasGoogleDrive: boolean;
  } | null>(null);
  const reportSaveTimerRef = useRef<ReturnType<typeof setTimeout> | null>(null);
  const tabPatchSeqRef = useRef<number>(0);
  const [undoByWb, setUndoByWb] = useState<Record<string, StepUndoEntry[]>>({});
  const [redoByWb, setRedoByWb] = useState<Record<string, StepUndoEntry[]>>({});
  const [pendingDriveTabs, setPendingDriveTabs] = useState<Record<string, boolean>>({});
  const pendingDriveTabsRef = useRef<Record<string, boolean>>({});
  const [pushingToDrive, setPushingToDrive] = useState(false);
  const [drivePushError, setDrivePushError] = useState("");

  useEffect(() => {
    pendingDriveTabsRef.current = pendingDriveTabs;
  }, [pendingDriveTabs]);

  const getPendingTabIdSet = useCallback(
    () =>
      new Set(
        Object.entries(pendingDriveTabsRef.current)
          .filter(([, pending]) => pending)
          .map(([id]) => id)
      ),
    []
  );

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
    setWorkbooks((prev) =>
      mergeWorkbooksRefresh(
        prev,
        data.workbooks,
        selectedTabByWbRef.current,
        getPendingTabIdSet()
      )
    );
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

  // Load saved layouts from localStorage + sync from Google Drive when connected
  useEffect(() => {
    const local = loadLocalSavedLayouts();
    setSavedLayouts(local);
    if (!statusMeta.signedIn) return;
    fetch("/api/layouts")
      .then((r) => (r.ok ? r.json() : null))
      .then((d: { layouts?: SavedLayout[] } | null) => {
        if (!d?.layouts) return;
        const merged = mergeSavedLayouts(loadLocalSavedLayouts(), d.layouts);
        saveLocalSavedLayouts(merged);
        setSavedLayouts(merged);
      })
      .catch(() => null);
  }, [statusMeta.signedIn]);

  // Day / Night toggle
  useEffect(() => {
    document.body.classList.remove("theme-day", "theme-night");
    document.body.classList.add(isNightMode ? "theme-night" : "theme-day");
  }, [isNightMode]);

  const activeWb = useMemo(
    () => workbooks.find((w) => w.id === activeWbId) || workbooks[0] || null,
    [workbooks, activeWbId]
  );

  const visibleTabs = useMemo(
    () => (activeWb ? activeWb.tabs.filter((t) => !t.styles?.pendingDelete) : []),
    [activeWb]
  );

  const hasPendingDeletes = useMemo(
    () => Boolean(activeWb?.tabs.some((t) => t.styles?.pendingDelete)),
    [activeWb]
  );

  const activeTab = useMemo(() => {
    if (!activeWb) return null;
    const pool = visibleTabs.length > 0 ? visibleTabs : activeWb.tabs;
    return (
      pool.find((t) => t.id === activeWb.activeTabId) ||
      pool[0] ||
      null
    );
  }, [activeWb, visibleTabs]);

  const currentRole = activeWb?.currentUserRole || "owner";
  const isOwnerWb = currentRole === "owner";
  const canEditWb = currentRole === "owner" || currentRole === "editor";

  const rememberDriveLocation = useCallback(
    (wbId: string, location?: { id: string; name: string }[]) => {
      if (!location || location.length === 0) return;
      setDrivePathsByWb((prev) => {
        const next = { ...prev, [wbId]: location };
        try {
          window.localStorage.setItem("komarla_drive_paths_v1", JSON.stringify(next));
        } catch {
          // Ignore storage quota errors
        }
        return next;
      });
    },
    []
  );

  const openDriveHubAt = useCallback(
    (crumbs?: { id: string; name: string }[]) => {
      setHubBreadcrumb(
        crumbs && crumbs.length > 0 ? crumbs : [{ id: "root", name: "My Drive" }]
      );
      if (statusMeta.signedIn) setShowFolderHub(true);
      else setDriveModalOpen(true);
    },
    [statusMeta.signedIn]
  );

  const activeDriveCrumbs = useMemo(() => {
    if (!activeWb?.googleFileId) return [];
    const saved = drivePathsByWb[activeWb.id];
    if (saved && saved.length > 0) return saved;
    return [{ id: "root", name: "My Drive" }];
  }, [activeWb, drivePathsByWb]);

  const flushTabReportSave = useCallback(
    async (payload: {
      wbId: string;
      tabId: string;
      studioReport: StudioReportState;
      hasGoogleDrive: boolean;
    }) => {
      if (!canEditWb) return;
      setReportSaveStatus("Saving report...");
      try {
        const res = await fetch(`/api/workbooks/${payload.wbId}`, {
          method: "PATCH",
          headers: { "Content-Type": "application/json" },
          body: JSON.stringify({
            action: "save_tab_report",
            viaShareLink: shareWbId === payload.wbId,
            tabId: payload.tabId,
            studioReport: payload.studioReport,
          }),
        });
        const d = await res.json().catch(() => null);
        if (res.ok) {
          setReportSaveStatus(
            d?.savedToDrive
              ? "✓ Saved in Drive folder"
              : payload.hasGoogleDrive
              ? "✓ Saved locally"
              : "✓ Saved"
          );
        } else {
          setReportSaveStatus("");
        }
      } catch {
        setReportSaveStatus("");
      }
    },
    [canEditWb, shareWbId]
  );

  // Load saved per-tab Report Studio config when switching sheet tabs (never resets on same-tab sync!)
  useEffect(() => {
    const nextTabId = activeTab?.id || "";
    if (nextTabId === loadedReportSnapshotRef.current.tabId) return;

    if (reportSaveTimerRef.current) {
      clearTimeout(reportSaveTimerRef.current);
      reportSaveTimerRef.current = null;
    }
    if (pendingReportSaveRef.current) {
      const pending = pendingReportSaveRef.current;
      pendingReportSaveRef.current = null;
      flushTabReportSave(pending);
    }

    const savedReport = activeTab?.styles?.studioReport;
    const normalizedGraphs = normalizeStudioGraphs(savedReport);
    const normalizedReport: StudioReportState = {
      dropCards: Array.isArray(savedReport?.dropCards) ? savedReport.dropCards : [],
      markedHighlight: savedReport?.markedHighlight || null,
      markedCols: Array.isArray(savedReport?.markedCols) ? savedReport.markedCols : [],
      ...(normalizedGraphs.length > 0 ? { minimalGraphs: normalizedGraphs } : {}),
    };
    loadedReportSnapshotRef.current = {
      tabId: nextTabId,
      json: JSON.stringify(normalizedReport),
    };
    setDropCards(normalizedReport.dropCards);
    setMarkedHighlight(normalizedReport.markedHighlight);
    setMarkedCols(normalizedReport.markedCols || []);
    setMinimalGraphs(normalizedGraphs);
    setPickingGraphAxis(null);
    setReportSaveStatus(
      hasStudioReportContent(normalizedReport)
        ? activeWb?.googleFileId
          ? "✓ Saved in Drive folder"
          : "✓ Saved"
        : ""
    );
    setGridSearch("");
    setSelectedColKey(null);
    setCopiedColKey(null);
    setPinnedGraphRow(null);
    setEditingCell(null);
    setDateCellAnchor(null);
    setColMenu(null);
    setRowMenu(null);
  }, [activeTab?.id, activeTab?.styles?.studioReport, activeWb?.googleFileId, flushTabReportSave]);

  // Auto-save Report Studio config to DB + Drive folder sidecar when user changes cards/marks
  useEffect(() => {
    if (!activeWb || !activeTab) return;
    if (loadedReportSnapshotRef.current.tabId !== activeTab.id) return;

    const studioReport: StudioReportState = {
      dropCards,
      markedHighlight,
      markedCols,
      ...(minimalGraphs.length > 0 ? { minimalGraphs } : {}),
    };
    const serialized = JSON.stringify(studioReport);
    if (serialized === loadedReportSnapshotRef.current.json) return;

    loadedReportSnapshotRef.current.json = serialized;
    const targetWbId = activeWb.id;
    const targetTabId = activeTab.id;
    const hasGoogleDrive = Boolean(activeWb.googleFileId);

    setWorkbooks((prev) =>
      prev.map((w) =>
        w.id !== targetWbId
          ? w
          : {
              ...w,
              tabs: w.tabs.map((t) =>
                t.id !== targetTabId
                  ? t
                  : {
                      ...t,
                      styles: {
                        cellStyles: t.styles?.cellStyles || {},
                        colHeaderStyles: t.styles?.colHeaderStyles || {},
                        studioReport,
                      },
                    }
              ),
            }
      )
    );

    if (!canEditWb) return;
    const payload = {
      wbId: targetWbId,
      tabId: targetTabId,
      studioReport,
      hasGoogleDrive,
    };
    pendingReportSaveRef.current = payload;
    setReportSaveStatus("Saving...");

    if (reportSaveTimerRef.current) clearTimeout(reportSaveTimerRef.current);
    reportSaveTimerRef.current = setTimeout(() => {
      const latest = pendingReportSaveRef.current;
      pendingReportSaveRef.current = null;
      reportSaveTimerRef.current = null;
      if (latest) flushTabReportSave(latest);
    }, 850);
  }, [
    dropCards,
    markedHighlight,
    markedCols,
    minimalGraphs,
    activeWb,
    activeTab,
    canEditWb,
    flushTabReportSave,
  ]);

  // Global sheet shortcuts: Ctrl+Z (Undo), Ctrl+Y / Ctrl+Shift+Z (Redo), Ctrl+X / Ctrl+C / Ctrl+V
  useEffect(() => {
    const onKeyDown = (e: KeyboardEvent) => {
      const tag = (document.activeElement as HTMLElement | null)?.tagName;
      if (tag === "INPUT" || tag === "TEXTAREA" || tag === "SELECT") return;
      if (!(e.ctrlKey || e.metaKey) || !activeTab) return;
      const key = e.key.toLowerCase();
      if (key === "z" && !e.shiftKey) {
        e.preventDefault();
        handleUndoLastStep();
      } else if (key === "y" || (key === "z" && e.shiftKey)) {
        e.preventDefault();
        handleRedoLastStep();
      } else if (key === "x" && selectedCell && canEditWb) {
        e.preventDefault();
        const rawVal = String(activeTab.rows[selectedCell.rowIdx]?.[selectedCell.colKey] ?? "");
        setCopiedCellText(rawVal);
        navigator.clipboard?.writeText(rawVal).catch(() => null);
        commitCellEdit(selectedCell.rowIdx, selectedCell.colKey, "");
      } else if (key === "c") {
        if (selectedCell) {
          const rawVal = String(activeTab.rows[selectedCell.rowIdx]?.[selectedCell.colKey] ?? "");
          setCopiedCellText(rawVal);
          navigator.clipboard?.writeText(rawVal).catch(() => null);
          setSyncNotice("Copied cell value (Ctrl+V to paste)");
          setTimeout(() => setSyncNotice(""), 2000);
        } else if (selectedColKey) {
          const col = activeTab.columns.find((c) => c.key === selectedColKey);
          if (col) {
            setCopiedColKey(col.key);
            setSyncNotice(`Copied "${col.label}" — Ctrl+V for Studio`);
            setTimeout(() => setSyncNotice(""), 2200);
          }
        }
      } else if (key === "v") {
        if (selectedCell && canEditWb && copiedCellText !== null) {
          e.preventDefault();
          commitCellEdit(selectedCell.rowIdx, selectedCell.colKey, copiedCellText);
        } else if (copiedColKey) {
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
      }
    };
    window.addEventListener("keydown", onKeyDown);
    return () => window.removeEventListener("keydown", onKeyDown);
  });

  // Auto-sync live Google Sheet data silently when active workbook is linked to Drive
  const syncLinkedSheet = useCallback(
    async (force = false) => {
      if (!activeWb?.googleFileId) return;
      if (!force && Date.now() - lastLocalEditRef.current < 15000) return;
      const params = new URLSearchParams();
      if (shareWbId && activeWb.id === shareWbId) params.set("share", "1");
      const pendingSet = getPendingTabIdSet();
      const skipIds = [...pendingSet].filter((tabId) =>
        activeWb.tabs.some((t) => t.id === tabId)
      );
      if (skipIds.length > 0) params.set("skipTabIds", skipIds.join(","));
      const qs = params.toString();
      try {
        const res = await fetch(
          `/api/workbooks/${activeWb.id}/sync${qs ? `?${qs}` : ""}`,
          { method: "POST" }
        );
        const data = await res.json();
        if (data.synced && data.workbook) {
          setWorkbooks((prev) =>
            mergeWorkbookUpdate(
              prev,
              data.workbook,
              selectedTabByWbRef.current,
              getPendingTabIdSet()
            )
          );
          setSyncNotice("Synced");
          setTimeout(() => setSyncNotice(""), 2000);
        }
      } catch {
        // Silent background retry later
      }
    },
    [activeWb?.id, activeWb?.googleFileId, activeWb?.tabs, shareWbId, getPendingTabIdSet]
  );

  useEffect(() => {
    if (!activeWb?.googleFileId) return;
    const timer = setInterval(() => {
      syncLinkedSheet();
    }, 30000);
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
      if (rowIdx0 < 0 || pinnedGraphRow === rowIdx0) {
        setPinnedGraphRow(null);
        setJumpFlashRow(null);
        return;
      }
      const visualIdx = indexedRows.findIndex((item) => item.idx === rowIdx0);
      if (visualIdx >= 0) {
        rowVirtualizer.scrollToIndex(visualIdx, { align: "center" });
      } else if (gridSearch) {
        setGridSearch("");
        setTimeout(() => {
          rowVirtualizer.scrollToIndex(rowIdx0, { align: "center" });
        }, 40);
      }
      setPinnedGraphRow(rowIdx0);
      setJumpFlashRow(rowIdx0);
      setTimeout(() => setJumpFlashRow((cur) => (cur === rowIdx0 ? null : cur)), 1500);
    },
    [indexedRows, gridSearch, rowVirtualizer, pinnedGraphRow]
  );

  const selectSheetTab = useCallback(
    (wbId: string, tabId: string) => {
      selectedTabByWbRef.current[wbId] = tabId;
      setWorkbooks((prev) =>
        prev.map((w) => (w.id === wbId ? { ...w, activeTabId: tabId } : w))
      );
      if (canEditWb) {
        fetch(`/api/workbooks/${wbId}`, {
          method: "PATCH",
          headers: { "Content-Type": "application/json" },
          body: JSON.stringify({
            action: "set_active_tab",
            activeTabId: tabId,
            viaShareLink: shareWbId === wbId,
          }),
        }).catch(() => null);
      }
    },
    [canEditWb, shareWbId]
  );

  // Persist tab updates locally in our website DB first (Google Drive is untouched until user clicks Change in Sheets)
  const persistTabPatch = useCallback(
    async (
      mutator: (tab: SheetTabDTO) => SheetTabDTO,
      auditSummary: string,
      targetTabId?: string
    ) => {
      if (!activeWb) return;
      const resolvedTab =
        (targetTabId ? activeWb.tabs.find((t) => t.id === targetTabId) : activeTab) ||
        activeTab;
      if (!resolvedTab) return;
      lastLocalEditRef.current = Date.now();
      const seq = ++tabPatchSeqRef.current;
      const nextTab = mutator(resolvedTab);
      const nextTabs = activeWb.tabs.map((t) =>
        t.id === resolvedTab.id ? nextTab : t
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
          tabs: [nextTab],
          auditSummary,
          auditSource: "studio",
        }),
      }).catch(() => null);
      if (res?.ok && seq === tabPatchSeqRef.current) {
        const d = await res.json().catch(() => null);
        if (d?.workbook) {
          setWorkbooks((prev) =>
            mergeWorkbookUpdate(
              prev,
              d.workbook,
              selectedTabByWbRef.current,
              getPendingTabIdSet()
            )
          );
        }
      }
    },
    [activeWb, activeTab, canEditWb, shareWbId, getPendingTabIdSet]
  );

  const pushUndoSteps = useCallback((wbId: string, entries: StepUndoEntry[]) => {
    if (!entries.length) return;
    setUndoByWb((prev) => ({
      ...prev,
      [wbId]: [...(prev[wbId] || []), ...entries].slice(-30),
    }));
    setRedoByWb((prev) => (prev[wbId]?.length ? { ...prev, [wbId]: [] } : prev));
  }, []);

  const commitCellEdit = useCallback(
    (rowIdx0: number, colKey: string, rawNext: string) => {
      setEditingCell(null);
      setDateCellAnchor(null);
      if (!activeWb || !activeTab || !canEditWb) return;
      const col = activeTab.columns.find((c) => c.key === colKey);
      if (!col || col.virtual) return;
      const prevRows = activeTab.rows;
      const curRow = prevRows[rowIdx0];
      if (!curRow) return;

      let parsedVal: string | number | boolean = rawNext;
      if (col.type === "num") {
        const trimmed = rawNext.trim();
        if (trimmed === "") parsedVal = "";
        else {
          const num = Number(trimmed.replace(/,/g, ""));
          parsedVal = Number.isFinite(num) ? num : trimmed;
        }
      } else if (col.type === "boolean") {
        const low = rawNext.trim().toLowerCase();
        parsedVal = low === "true" || low === "yes" || low === "1";
      }

      const oldStr =
        col.type === "boolean"
          ? curRow[colKey]
            ? "true"
            : "false"
          : String(curRow[colKey] ?? "");
      const newStr =
        col.type === "boolean"
          ? parsedVal
            ? "true"
            : "false"
          : String(parsedVal);
      if (oldStr === newStr) return;

      const nextRows = prevRows.map((row, idx) =>
        idx === rowIdx0 ? { ...row, [colKey]: parsedVal } : row
      );
      const summary =
        newStr === ""
          ? `Deleted item in Row ${rowIdx0 + 1} (${col.label})`
          : `Edited Row ${rowIdx0 + 1} (${col.label})`;
      pushUndoSteps(activeWb.id, [
        { kind: "rows", tabId: activeTab.id, prevRows, summary },
      ]);
      if (activeWb.googleFileId) {
        const nextPending = { ...pendingDriveTabsRef.current, [activeTab.id]: true };
        pendingDriveTabsRef.current = nextPending;
        setPendingDriveTabs(nextPending);
      }
      setDrivePushError("");
      setSyncNotice("Edited in website first (Undo or Change in Google Sheets)");
      setTimeout(() => setSyncNotice(""), 2600);
      persistTabPatch((tab) => ({ ...tab, rows: nextRows }), summary);
    },
    [activeWb, activeTab, canEditWb, pushUndoSteps, persistTabPatch]
  );

  const stageGridStructure = useCallback(
    (nextColumns: ColumnDef[], nextRows: SheetRow[], summary: string) => {
      if (!activeWb || !activeTab || !canEditWb) return;
      pushUndoSteps(activeWb.id, [
        {
          kind: "layout",
          tabId: activeTab.id,
          prevColumns: activeTab.columns,
          prevRows: activeTab.rows,
          prevMode: activeTab.mode,
          prevAnchorDateCol: activeTab.anchorDateCol,
          prevOperations: activeTab.operations,
          prevStyles: activeTab.styles,
          summary,
        },
      ]);
      if (activeWb.googleFileId) {
        const nextPending = { ...pendingDriveTabsRef.current, [activeTab.id]: true };
        pendingDriveTabsRef.current = nextPending;
        setPendingDriveTabs(nextPending);
      }
      setDrivePushError("");
      setSyncNotice(`${summary} (Undo or Change in Google Sheets)`);
      setTimeout(() => setSyncNotice(""), 2600);
      persistTabPatch(
        (tab) => ({ ...tab, columns: nextColumns, rows: nextRows }),
        summary
      );
    },
    [activeWb, activeTab, canEditWb, pushUndoSteps, persistTabPatch]
  );

  const handleRenameColumn = useCallback(
    (colKey: string, nextLabel: string) => {
      if (!activeTab) return;
      const clean = nextLabel.trim();
      const target = activeTab.columns.find((c) => c.key === colKey);
      setColMenu(null);
      if (!clean || !target || target.label === clean) return;
      const nextCols = activeTab.columns.map((c) =>
        c.key === colKey ? { ...c, label: clean } : c
      );
      stageGridStructure(nextCols, activeTab.rows, `Renamed column "${target.label}" → "${clean}"`);
    },
    [activeTab, stageGridStructure]
  );

  const handleChangeColumnType = useCallback(
    (colKey: string, nextType: ColumnDataType) => {
      if (!activeTab) return;
      const target = activeTab.columns.find((c) => c.key === colKey);
      if (!target || target.type === nextType) return;
      const nextCols = activeTab.columns.map((c) =>
        c.key === colKey ? { ...c, type: nextType } : c
      );
      stageGridStructure(nextCols, activeTab.rows, `Changed "${target.label}" type to ${nextType}`);
    },
    [activeTab, stageGridStructure]
  );

  const handleInsertColumn = useCallback(
    (colKey: string, offset: 0 | 1) => {
      if (!activeTab) return;
      const idx = activeTab.columns.findIndex((c) => c.key === colKey);
      if (idx < 0) return;
      const newKey = `col_${Date.now().toString(36)}`;
      const newLabel = `Col ${activeTab.columns.filter((c) => !c.virtual).length + 1}`;
      const newCol: ColumnDef = { key: newKey, label: newLabel, type: "char", width: 125 };
      const nextCols = [...activeTab.columns];
      nextCols.splice(idx + offset, 0, newCol);
      const nextRows = activeTab.rows.map((r) => ({ ...r, [newKey]: "" }));
      setColMenu(null);
      stageGridStructure(nextCols, nextRows, `Inserted column "${newLabel}"`);
    },
    [activeTab, stageGridStructure]
  );

  const handleDeleteColumn = useCallback(
    (colKey: string) => {
      if (!activeTab) return;
      const nonVirtual = activeTab.columns.filter((c) => !c.virtual);
      if (nonVirtual.length <= 1) return;
      const target = activeTab.columns.find((c) => c.key === colKey);
      const nextCols = activeTab.columns.filter((c) => c.key !== colKey);
      const nextRows = activeTab.rows.map((r) => {
        const copy = { ...r };
        delete copy[colKey];
        return copy;
      });
      setColMenu(null);
      stageGridStructure(nextCols, nextRows, `Deleted column "${target?.label || colKey}"`);
    },
    [activeTab, stageGridStructure]
  );

  const handleSaveRowName = useCallback(
    (rowIdx0: number, nextName: string) => {
      if (!activeWb || !activeTab || !canEditWb) return;
      const clean = nextName.trim();
      const prevRows = activeTab.rows;
      if (String(prevRows[rowIdx0]?._rowName ?? "") === clean) {
        setRowMenu(null);
        return;
      }
      const nextRows = prevRows.map((r, i) =>
        i === rowIdx0 ? { ...r, _rowName: clean } : r
      );
      const summary = clean ? `Named Row ${rowIdx0 + 1} "${clean}"` : `Cleared Row ${rowIdx0 + 1} name`;
      setRowMenu(null);
      pushUndoSteps(activeWb.id, [{ kind: "rows", tabId: activeTab.id, prevRows, summary }]);
      if (activeWb.googleFileId) {
        const nextPending = { ...pendingDriveTabsRef.current, [activeTab.id]: true };
        pendingDriveTabsRef.current = nextPending;
        setPendingDriveTabs(nextPending);
      }
      persistTabPatch((tab) => ({ ...tab, rows: nextRows }), summary);
    },
    [activeWb, activeTab, canEditWb, pushUndoSteps, persistTabPatch]
  );

  const handleInsertRowAt = useCallback(
    (rowIdx0: number, offset: 0 | 1) => {
      if (!activeWb || !activeTab || !canEditWb) return;
      const prevRows = activeTab.rows;
      const nonVirtual = activeTab.columns.filter((c) => !c.virtual);
      const blankRow: SheetRow = Object.fromEntries(nonVirtual.map((c) => [c.key, ""]));
      const nextRows = [...prevRows];
      nextRows.splice(rowIdx0 + offset, 0, blankRow);
      const pos1 = rowIdx0 + offset + 1;
      const summary = `Inserted Row ${pos1}`;
      setRowMenu(null);
      pushUndoSteps(activeWb.id, [{ kind: "rows", tabId: activeTab.id, prevRows, summary }]);
      if (activeWb.googleFileId) {
        const nextPending = { ...pendingDriveTabsRef.current, [activeTab.id]: true };
        pendingDriveTabsRef.current = nextPending;
        setPendingDriveTabs(nextPending);
      }
      setDrivePushError("");
      persistTabPatch((tab) => ({ ...tab, rows: nextRows }), summary);
    },
    [activeWb, activeTab, canEditWb, pushUndoSteps, persistTabPatch]
  );

  const handleDeleteRowAt = useCallback(
    (rowIdx0: number) => {
      if (!activeWb || !activeTab || !canEditWb) return;
      const prevRows = activeTab.rows;
      if (prevRows.length <= 1) return;
      const nextRows = prevRows.filter((_, i) => i !== rowIdx0);
      const summary = `Deleted Row ${rowIdx0 + 1}`;
      setRowMenu(null);
      pushUndoSteps(activeWb.id, [{ kind: "rows", tabId: activeTab.id, prevRows, summary }]);
      if (activeWb.googleFileId) {
        const nextPending = { ...pendingDriveTabsRef.current, [activeTab.id]: true };
        pendingDriveTabsRef.current = nextPending;
        setPendingDriveTabs(nextPending);
      }
      setDrivePushError("");
      persistTabPatch((tab) => ({ ...tab, rows: nextRows }), summary);
    },
    [activeWb, activeTab, canEditWb, pushUndoSteps, persistTabPatch]
  );

  const handleStageDeleteTab = useCallback(
    async (tabToDelete: SheetTabDTO) => {
      if (!activeWb || !canEditWb) return;
      const curVisible = activeWb.tabs.filter((t) => !t.styles?.pendingDelete);
      if (curVisible.length <= 1) return;
      const nextVisible = curVisible.find((t) => t.id !== tabToDelete.id) || curVisible[0];
      lastLocalEditRef.current = Date.now();
      const seq = ++tabPatchSeqRef.current;

      pushUndoSteps(activeWb.id, [
        {
          kind: "delete_tab",
          tabId: tabToDelete.id,
          tabName: tabToDelete.name,
          summary: `Deleted tab "${tabToDelete.name}"`,
        },
      ]);

      if (activeWb.activeTabId === tabToDelete.id && nextVisible) {
        selectedTabByWbRef.current[activeWb.id] = nextVisible.id;
      }

      setWorkbooks((prev) =>
        prev.map((w) =>
          w.id !== activeWb.id
            ? w
            : {
                ...w,
                activeTabId:
                  w.activeTabId === tabToDelete.id && nextVisible
                    ? nextVisible.id
                    : w.activeTabId,
                tabs: w.tabs.map((t) =>
                  t.id !== tabToDelete.id
                    ? t
                    : {
                        ...t,
                        styles: {
                          cellStyles: t.styles?.cellStyles || {},
                          colHeaderStyles: t.styles?.colHeaderStyles || {},
                          ...(t.styles?.studioReport ? { studioReport: t.styles.studioReport } : {}),
                          pendingDelete: true,
                        },
                      }
                ),
              }
        )
      );
      setSyncNotice(
        activeWb.googleFileId
          ? `Deleted "${tabToDelete.name}" in website (Undo or Change in Google Sheets)`
          : `Deleted "${tabToDelete.name}" (Undo or Apply Tab Delete)`
      );
      setTimeout(() => setSyncNotice(""), 3000);

      const res = await fetch(`/api/workbooks/${activeWb.id}`, {
        method: "PATCH",
        headers: { "Content-Type": "application/json" },
        body: JSON.stringify({
          action: "stage_delete_tab",
          viaShareLink: shareWbId === activeWb.id,
          tabId: tabToDelete.id,
        }),
      }).catch(() => null);
      if (res?.ok && seq === tabPatchSeqRef.current) {
        const d = await res.json().catch(() => null);
        if (d?.workbook) {
          setWorkbooks((prev) =>
            mergeWorkbookUpdate(
              prev,
              d.workbook,
              selectedTabByWbRef.current,
              getPendingTabIdSet()
            )
          );
        }
      }
    },
    [activeWb, canEditWb, shareWbId, pushUndoSteps, getPendingTabIdSet]
  );

  const handleUndoLastStep = useCallback(async () => {
    if (!activeWb) return;
    const stack = undoByWb[activeWb.id] || [];
    if (stack.length === 0) return;
    const last = stack[stack.length - 1];
    const nextStack = stack.slice(0, -1);
    setUndoByWb((prev) => ({ ...prev, [activeWb.id]: nextStack }));
    setDrivePushError("");
    setSyncNotice(`Undid: ${last.summary}`);
    setTimeout(() => setSyncNotice(""), 2600);

    if (last.kind === "delete_tab") {
      lastLocalEditRef.current = Date.now();
      const seq = ++tabPatchSeqRef.current;
      selectedTabByWbRef.current[activeWb.id] = last.tabId;
      setWorkbooks((prev) =>
        prev.map((w) =>
          w.id !== activeWb.id
            ? w
            : {
                ...w,
                activeTabId: last.tabId,
                tabs: w.tabs.map((t) =>
                  t.id !== last.tabId
                    ? t
                    : {
                        ...t,
                        styles: {
                          cellStyles: t.styles?.cellStyles || {},
                          colHeaderStyles: t.styles?.colHeaderStyles || {},
                          ...(t.styles?.studioReport ? { studioReport: t.styles.studioReport } : {}),
                          pendingDelete: false,
                        },
                      }
                ),
              }
        )
      );
      if (canEditWb) {
        const res = await fetch(`/api/workbooks/${activeWb.id}`, {
          method: "PATCH",
          headers: { "Content-Type": "application/json" },
          body: JSON.stringify({
            action: "restore_tab",
            viaShareLink: shareWbId === activeWb.id,
            tabId: last.tabId,
          }),
        }).catch(() => null);
        if (res?.ok && seq === tabPatchSeqRef.current) {
          const d = await res.json().catch(() => null);
          if (d?.workbook) {
            setWorkbooks((prev) =>
              mergeWorkbookUpdate(
                prev,
                d.workbook,
                selectedTabByWbRef.current,
                getPendingTabIdSet()
              )
            );
          }
        }
      }
      return;
    }

    const stillHasTabChanges = nextStack.some(
      (s) => s.tabId === last.tabId && (s.kind === "rows" || s.kind === "layout")
    );
    if (!stillHasTabChanges) {
      const nextPending = { ...pendingDriveTabsRef.current, [last.tabId]: false };
      pendingDriveTabsRef.current = nextPending;
      setPendingDriveTabs(nextPending);
    }

    const curTabForRedo = activeWb.tabs.find((t) => t.id === last.tabId);
    if (curTabForRedo) {
      const redoEntry: StepUndoEntry | null =
        last.kind === "rows"
          ? { kind: "rows", tabId: last.tabId, prevRows: curTabForRedo.rows, summary: last.summary }
          : last.kind === "layout"
          ? {
              kind: "layout",
              tabId: last.tabId,
              prevColumns: curTabForRedo.columns,
              prevRows: curTabForRedo.rows,
              prevMode: curTabForRedo.mode,
              prevAnchorDateCol: curTabForRedo.anchorDateCol,
              prevOperations: curTabForRedo.operations,
              prevStyles: curTabForRedo.styles,
              summary: last.summary,
            }
          : null;
      if (redoEntry) {
        setRedoByWb((prev) => ({
          ...prev,
          [activeWb.id]: [...(prev[activeWb.id] || []), redoEntry].slice(-30),
        }));
      }
    }

    if (last.kind === "rows") {
      await persistTabPatch(
        (tab) => ({ ...tab, rows: last.prevRows }),
        `Undid: ${last.summary}`,
        last.tabId
      );
    } else if (last.kind === "layout") {
      if (activeTab?.id === last.tabId && last.prevStyles?.studioReport) {
        setDropCards(last.prevStyles.studioReport.dropCards || []);
        setMarkedHighlight(last.prevStyles.studioReport.markedHighlight || null);
        setMarkedCols(last.prevStyles.studioReport.markedCols || []);
        setMinimalGraphs(normalizeStudioGraphs(last.prevStyles.studioReport));
      }
      await persistTabPatch(
        (tab) => ({
          ...tab,
          columns: last.prevColumns,
          rows: last.prevRows,
          mode: last.prevMode,
          anchorDateCol: last.prevAnchorDateCol,
          operations: last.prevOperations,
          styles: last.prevStyles,
        }),
        `Undid: ${last.summary}`,
        last.tabId
      );
    }
  }, [activeWb, activeTab?.id, undoByWb, canEditWb, shareWbId, persistTabPatch, getPendingTabIdSet]);

  const handleRedoLastStep = useCallback(async () => {
    if (!activeWb) return;
    const stack = redoByWb[activeWb.id] || [];
    if (stack.length === 0) return;
    const nextEntry = stack[stack.length - 1];
    setRedoByWb((prev) => ({ ...prev, [activeWb.id]: stack.slice(0, -1) }));
    const curTab = activeWb.tabs.find((t) => t.id === nextEntry.tabId);
    if (curTab) {
      const undoEntry: StepUndoEntry | null =
        nextEntry.kind === "rows"
          ? { kind: "rows", tabId: nextEntry.tabId, prevRows: curTab.rows, summary: nextEntry.summary }
          : nextEntry.kind === "layout"
          ? {
              kind: "layout",
              tabId: nextEntry.tabId,
              prevColumns: curTab.columns,
              prevRows: curTab.rows,
              prevMode: curTab.mode,
              prevAnchorDateCol: curTab.anchorDateCol,
              prevOperations: curTab.operations,
              prevStyles: curTab.styles,
              summary: nextEntry.summary,
            }
          : null;
      if (undoEntry) {
        setUndoByWb((prev) => ({
          ...prev,
          [activeWb.id]: [...(prev[activeWb.id] || []), undoEntry].slice(-30),
        }));
      }
    }
    if (activeWb.googleFileId) {
      const nextPending = { ...pendingDriveTabsRef.current, [nextEntry.tabId]: true };
      pendingDriveTabsRef.current = nextPending;
      setPendingDriveTabs(nextPending);
    }
    setSyncNotice(`Redid: ${nextEntry.summary}`);
    setTimeout(() => setSyncNotice(""), 2400);
    if (nextEntry.kind === "rows") {
      await persistTabPatch(
        (tab) => ({ ...tab, rows: nextEntry.prevRows }),
        `Redid: ${nextEntry.summary}`,
        nextEntry.tabId
      );
    } else if (nextEntry.kind === "layout") {
      await persistTabPatch(
        (tab) => ({
          ...tab,
          columns: nextEntry.prevColumns,
          rows: nextEntry.prevRows,
          mode: nextEntry.prevMode,
          anchorDateCol: nextEntry.prevAnchorDateCol,
          operations: nextEntry.prevOperations,
          styles: nextEntry.prevStyles,
        }),
        `Redid: ${nextEntry.summary}`,
        nextEntry.tabId
      );
    }
  }, [activeWb, redoByWb, persistTabPatch]);

  const handlePushTabToGoogleSheets = useCallback(async () => {
    if (!activeWb || !activeTab) return;
    if (!activeWb.googleFileId && !hasPendingDeletes) return;
    setPushingToDrive(true);
    setDrivePushError("");
    try {
      const res = await fetch(`/api/workbooks/${activeWb.id}`, {
        method: "PATCH",
        headers: { "Content-Type": "application/json" },
        body: JSON.stringify({
          action: "push_tab_to_google",
          viaShareLink: shareWbId === activeWb.id,
          tabId: activeTab.id,
          pushActiveTab: Boolean(pendingDriveTabsRef.current[activeTab.id]),
          columns: activeTab.columns,
          rows: activeTab.rows,
        }),
      });
      const d = await res.json().catch(() => ({}));
      if (!res.ok) {
        setDrivePushError(d.error || "Could not update Google Sheets.");
        return;
      }
      const nextPending = { ...pendingDriveTabsRef.current, [activeTab.id]: false };
      pendingDriveTabsRef.current = nextPending;
      setPendingDriveTabs(nextPending);
      setUndoByWb((prev) => ({ ...prev, [activeWb.id]: [] }));
      setRedoByWb((prev) => ({ ...prev, [activeWb.id]: [] }));
      if (d?.workbook) {
        setWorkbooks((prev) =>
          mergeWorkbookUpdate(
            prev,
            d.workbook,
            selectedTabByWbRef.current,
            getPendingTabIdSet()
          )
        );
      }
      setSyncNotice(activeWb.googleFileId ? "Updated Google Sheets ✓" : "Updated Workbook ✓");
      setTimeout(() => setSyncNotice(""), 2800);
    } catch {
      setDrivePushError("Network error while updating Google Sheets.");
    } finally {
      setPushingToDrive(false);
    }
  }, [activeWb, activeTab, hasPendingDeletes, shareWbId, getPendingTabIdSet]);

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

  const handleDeleteLayout = (layoutId: string) => {
    const target = savedLayouts.find((l) => l.id === layoutId);
    const filtered = savedLayouts.filter((l) => l.id !== layoutId);
    saveLocalSavedLayouts(filtered);
    setSavedLayouts(filtered);
    setSyncNotice(
      target ? `Cancelled saved layout "${target.name}" ✓` : "Cancelled saved layout ✓"
    );
    setTimeout(() => setSyncNotice(""), 2400);
    fetch("/api/layouts", {
      method: "DELETE",
      headers: { "Content-Type": "application/json" },
      body: JSON.stringify({ layoutId, layouts: filtered }),
    }).catch(() => null);
  };

  const printSection = (mode: "sheet" | "report") => {
    if (mode === "report") {
      const label = activeWb && activeTab
        ? `${activeWb.fileName} - ${activeTab.name}`
        : "Komarla Report";
      if (downloadReportAsPdf(label)) return;
    }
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

  const googleGIcon = (
    <svg className="w-4 h-4 shrink-0" viewBox="0 0 24 24" aria-hidden="true">
      <path fill="#4285F4" d="M23.745 12.27c0-.7-.06-1.4-.19-2.07H12v4.51h6.6c-.29 1.52-1.14 2.82-2.4 3.68v3.05h3.88c2.27-2.09 3.665-5.17 3.665-9.17Z" />
      <path fill="#34A853" d="M12 24c3.24 0 5.95-1.08 7.93-2.91l-3.88-3.05c-1.08.72-2.45 1.16-4.05 1.16-3.12 0-5.77-2.11-6.72-4.96H1.29v3.14C3.26 21.3 7.31 24 12 24Z" />
      <path fill="#FBBC05" d="M5.28 14.24c-.24-.72-.38-1.49-.38-2.24s.14-1.52.38-2.24V6.62H1.29C.47 8.24 0 10.06 0 12s.47 3.76 1.29 5.38l3.99-3.14Z" />
      <path fill="#EA4335" d="M12 4.75c1.77 0 3.35.61 4.6 1.8l3.42-3.42C17.95 1.19 15.24 0 12 0 7.31 0 3.26 2.7 1.29 6.62l3.99 3.14c.95-2.85 3.6-4.96 6.72-4.96Z" />
    </svg>
  );

  const googleLoginButton = statusMeta.googleOAuthConfigured ? (
    <a
      href="/api/auth/google"
      className="cta-dark px-6 py-3.5 rounded-full text-xs font-semibold inline-flex items-center justify-center gap-2.5 shrink-0"
    >
      {googleGIcon}
      <span>Continue with Google</span>
    </a>
  ) : (
    <button
      onClick={() => setDriveModalOpen(true)}
      className="cta-dark px-6 py-3.5 rounded-full text-xs font-semibold inline-flex items-center justify-center gap-2.5 shrink-0 cursor-pointer"
    >
      {googleGIcon}
      <span>Continue with Google</span>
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
        onWorkbookReady={async (wb, location) => {
          rememberDriveLocation(wb.id, location);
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

  // Post-Login Google Drive Hub (#4 Split Action + Diagonal Silk Ribbon)
  if (statusMeta.signedIn && (showFolderHub || showEntryGate)) {
    return (
      <div className="min-h-screen relative flex flex-col overflow-hidden">
        {/* Sweeping Diagonal Silk Ribbon Background */}
        <div className="pointer-events-none absolute inset-0 overflow-hidden select-none">
          <div className="absolute inset-0 bg-[var(--background)]" />
          <svg
            className="liquid-anim absolute inset-0 w-full h-full"
            viewBox="0 0 1440 820"
            preserveAspectRatio="none"
            fill="none"
          >
            <defs>
              <linearGradient id="hubRib" x1="0" y1="680" x2="1440" y2="210" gradientUnits="userSpaceOnUse">
                <stop offset="0%" stopColor="#5eead4" stopOpacity="0.4" />
                <stop offset="38%" stopColor="#38bdf8" stopOpacity="0.34" />
                <stop offset="72%" stopColor="#fdba74" stopOpacity="0.34" />
                <stop offset="100%" stopColor="#c4b5fd" stopOpacity="0.4" />
              </linearGradient>
            </defs>
            <path
              d="M-80 650 C 260 500, 560 720, 920 490 C 1180 320, 1340 410, 1540 240 L 1540 420 C 1290 590, 1080 510, 820 670 C 480 860, 210 620, -80 760 Z"
              fill="url(#hubRib)"
            />
            <path
              d="M-80 650 C 260 500, 560 720, 920 490 C 1180 320, 1340 410, 1540 240"
              stroke="#ffffff"
              strokeOpacity="0.9"
              strokeWidth="2.2"
            />
          </svg>
        </div>

        <div className="relative z-10 flex-1 max-w-5xl w-full mx-auto px-5 py-6 flex flex-col justify-between space-y-5">
          <header className="flex flex-wrap items-center justify-between gap-3 text-xs">
            <div className="flex items-center gap-2.5 font-bold">
              <span className="w-7 h-7 rounded-lg bg-slate-950 text-white inline-flex items-center justify-center font-bold text-xs tracking-tight shrink-0">
                K
              </span>
              <span className="text-sm font-bold tracking-tight">Komarla LiveOps</span>
              {statusMeta.googleEmail && (
                <span className="text-[var(--muted-foreground)] font-normal">
                  • {statusMeta.googleEmail}
                </span>
              )}
            </div>

            <div className="flex flex-wrap items-center gap-2">
              {activeWb && activeTab && (
                <button
                  onClick={() => setShowFolderHub(false)}
                  className="liquid-pill px-3.5 py-1.5 rounded-full font-semibold cursor-pointer hover:scale-[1.01] transition"
                >
                  ← Back to {activeWb.fileName}
                </button>
              )}
              <button
                onClick={() => setIsNightMode((v) => !v)}
                aria-label="Toggle Day or Night theme"
                className="liquid-pill w-8 h-8 rounded-full inline-flex items-center justify-center cursor-pointer"
                title="Switch Day / Night"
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
              </button>
              <button
                onClick={handleLogout}
                className="liquid-pill px-3.5 py-1.5 rounded-full text-[var(--error)] font-medium cursor-pointer"
              >
                Sign out
              </button>
            </div>
          </header>

          <main className="flex-1 space-y-5">
            <DriveExplorer
              googleConnected={statusMeta.googleConnected}
              googleOAuthConfigured={statusMeta.googleOAuthConfigured}
              googleEmail={statusMeta.googleEmail}
              initialBreadcrumb={hubBreadcrumb}
              onWorkbookReady={async (wb, location) => {
                rememberDriveLocation(wb.id, location);
                setShowFolderHub(false);
                setGuestMode(true);
                await refreshAll(wb.id);
              }}
            />

            {workbooks.length > 0 && (
              <section className="liquid-card rounded-3xl p-4 sm:p-5 space-y-3 text-xs">
                <div className="flex items-center justify-between px-1">
                  <h2 className="text-[11px] font-bold uppercase tracking-wider text-[var(--muted-foreground)]">
                    Recent Linked Google Sheets
                  </h2>
                  <button
                    onClick={() => {
                      setGuestMode(true);
                      setNewSheetModalOpen(true);
                    }}
                    className="text-[var(--link)] font-semibold hover:underline cursor-pointer"
                  >
                    + New Local Sheet
                  </button>
                </div>
                <div className="grid grid-cols-1 sm:grid-cols-2 lg:grid-cols-3 gap-2.5">
                  {workbooks.map((wb) => (
                    <button
                      key={wb.id}
                      onClick={() => {
                        setActiveWbId(wb.id);
                        setShowFolderHub(false);
                        setGuestMode(true);
                      }}
                      className="liquid-pill text-left px-4 py-3 rounded-2xl hover:scale-[1.01] transition cursor-pointer flex items-center justify-between gap-2"
                    >
                      <div className="min-w-0">
                        <div className="font-bold truncate text-[var(--foreground)]">{wb.fileName}</div>
                        <div className="text-[11px] text-[var(--muted-foreground)] truncate">
                          {wb.tabs.map((t) => t.name).join(" • ")}
                        </div>
                      </div>
                      <span className="text-[var(--link)] font-semibold shrink-0">Open →</span>
                    </button>
                  ))}
                </div>
              </section>
            )}
          </main>

          <footer className="pt-2 flex items-center justify-between text-[11px] text-[var(--muted-foreground)]">
            <span>Signed in as {statusMeta.googleEmail}</span>
            <div className="flex items-center gap-3">
              <a href="/privacy" className="hover:text-[var(--foreground)]">Privacy Policy</a>
              <a href="/terms" className="hover:text-[var(--foreground)]">Terms of Service</a>
            </div>
          </footer>
        </div>

        {sharedModals}
      </div>
    );
  }

  // Locked Login Screen: Capsule Dock + Concentric Liquid Ripples
  if (showEntryGate) {
    return (
      <div className="min-h-screen relative flex flex-col overflow-hidden">
        {/* Concentric Liquid Glass Ripples Background */}
        <div className="pointer-events-none absolute inset-0 overflow-hidden select-none">
          <div className="absolute inset-0 bg-gradient-to-b from-[#fafcff] via-[#f4f8fc] to-[#eef5fb]" />
          <svg
            className="liquid-anim absolute inset-0 w-full h-full"
            viewBox="0 0 1440 820"
            preserveAspectRatio="xMidYMid slice"
            fill="none"
          >
            <defs>
              <linearGradient id="ringA" x1="200" y1="800" x2="1240" y2="120" gradientUnits="userSpaceOnUse">
                <stop offset="0%" stopColor="#2dd4bf" stopOpacity="0.38" />
                <stop offset="50%" stopColor="#38bdf8" stopOpacity="0.32" />
                <stop offset="100%" stopColor="#f472b6" stopOpacity="0.32" />
              </linearGradient>
            </defs>
            <circle cx="720" cy="860" r="320" stroke="url(#ringA)" strokeWidth="48" />
            <circle cx="720" cy="860" r="480" stroke="url(#ringA)" strokeWidth="40" strokeOpacity="0.72" />
            <circle cx="720" cy="860" r="650" stroke="url(#ringA)" strokeWidth="34" strokeOpacity="0.5" />
            <circle cx="720" cy="860" r="830" stroke="url(#ringA)" strokeWidth="26" strokeOpacity="0.35" />
            <circle cx="720" cy="860" r="320" stroke="#ffffff" strokeWidth="2" strokeOpacity="0.85" />
            <circle cx="720" cy="860" r="480" stroke="#ffffff" strokeWidth="2" strokeOpacity="0.85" />
          </svg>
        </div>

        <div className="relative z-10 flex-1 flex flex-col items-center justify-center p-6 gap-7">
          <div className="text-center space-y-2.5 max-w-lg">
            <div className="liquid-pill inline-flex items-center gap-2 px-3.5 py-1.5 rounded-full text-xs font-semibold text-slate-900">
              <span className="w-6 h-6 rounded-lg bg-slate-950 text-white inline-flex items-center justify-center font-bold text-[11px] tracking-tight shrink-0">
                K
              </span>
              <span>Komarla LiveOps</span>
            </div>
            <h1 className="text-3xl sm:text-4xl font-extrabold tracking-tight text-slate-950">
              Instant reports from Google Drive.
            </h1>
          </div>

          <div className="liquid-card rounded-full p-2.5 pl-6 max-w-[660px] w-full flex flex-col sm:flex-row items-center justify-between gap-4">
            <div className="text-center sm:text-left">
              <div className="text-sm font-bold text-slate-950">Connect your Google Workspace</div>
              <div className="text-xs text-slate-600">Browse root Drive folders &amp; sync sheets live</div>
            </div>
            {googleLoginButton}
          </div>

          {!statusMeta.googleOAuthConfigured && (
            <p className="liquid-pill px-4 py-2 rounded-full text-[11px] text-slate-600 text-center">
              Add real <code className="font-mono font-semibold">GOOGLE_CLIENT_ID</code> &amp;{" "}
              <code className="font-mono font-semibold">GOOGLE_CLIENT_SECRET</code> in <code className="font-mono">.env</code> to connect Google Drive OAuth.
            </p>
          )}

          <div className="flex items-center gap-4 text-[11px] text-slate-500">
            <span>Read-only Drive OAuth</span>
            <span>•</span>
            <a href="/privacy" className="hover:text-slate-900">Privacy Policy</a>
            <span>•</span>
            <a href="/terms" className="hover:text-slate-900">Terms</a>
          </div>
        </div>

        {sharedModals}
      </div>
    );
  }

  const shareIconSvg =
    activeWb.shareConfig.generalAccess === "anyone" ? (
      <svg className="w-4 h-4" viewBox="0 0 24 24" fill="none" stroke="currentColor" strokeWidth="1.8">
        <circle cx="12" cy="12" r="9" />
        <path d="M3.6 9h16.8M3.6 15h16.8M12 3a15 15 0 0 1 0 18M12 3a15 15 0 0 0 0 18" />
      </svg>
    ) : activeWb.shareConfig.people.length > 0 ? (
      <svg className="w-4 h-4" viewBox="0 0 24 24" fill="none" stroke="currentColor" strokeWidth="1.8">
        <path d="M16 21v-2a4 4 0 0 0-4-4H6a4 4 0 0 0-4 4v2" />
        <circle cx="9" cy="7" r="4" />
        <path d="M22 21v-2a4 4 0 0 0-3-3.87M16 3.13a4 4 0 0 1 0 7.75" />
      </svg>
    ) : (
      <svg className="w-4 h-4" viewBox="0 0 24 24" fill="none" stroke="currentColor" strokeWidth="1.8">
        <rect x="3" y="11" width="18" height="11" rx="2" />
        <path d="M7 11V7a5 5 0 0 1 10 0v4" />
      </svg>
    );
  const virtualItems = rowVirtualizer.getVirtualItems();
  const paddingTop = virtualItems.length > 0 ? virtualItems[0].start : 0;
  const paddingBottom =
    virtualItems.length > 0
      ? rowVirtualizer.getTotalSize() - virtualItems[virtualItems.length - 1].end
      : 0;

  return (
    <div className="min-h-screen relative flex flex-col overflow-hidden">
      {/* Main Page Background: Frost Aura + 28px Micro-Grid */}
      <div className="pointer-events-none absolute inset-0 overflow-hidden select-none no-print">
        <div className="ws-micro-grid absolute inset-0" />
        <div
          className="absolute -top-40 -left-32 w-[520px] h-[420px] rounded-full blur-3xl opacity-45"
          style={{ background: "radial-gradient(circle, rgba(94,234,212,0.55), rgba(56,189,248,0.28), transparent 72%)" }}
        />
        <div
          className="absolute -bottom-40 -right-24 w-[560px] h-[460px] rounded-full blur-3xl opacity-45"
          style={{ background: "radial-gradient(circle, rgba(253,186,116,0.45), rgba(196,181,253,0.35), transparent 72%)" }}
        />
      </div>

      <div className="relative z-10 flex-1 max-w-[1680px] w-full mx-auto p-3 flex gap-3">
        {/* M4 Slim Frosted Left Icon Rail */}
        <aside className="w-14 shrink-0 liquid-card rounded-3xl py-4 flex flex-col items-center justify-between no-print">
          <div className="flex flex-col items-center gap-3">
            <span
              title="Komarla LiveOps"
              className="w-8 h-8 rounded-xl bg-slate-950 text-white flex items-center justify-center font-bold text-xs tracking-tight select-none"
            >
              K
            </span>
            <button
              onClick={() => openDriveHubAt(activeDriveCrumbs)}
              title="Drive Folders Hub"
              className="liquid-pill w-9 h-9 rounded-xl flex items-center justify-center cursor-pointer hover:scale-105 transition"
            >
              <svg className="w-4 h-4" viewBox="0 0 24 24" fill="none" stroke="currentColor" strokeWidth="1.7" strokeLinecap="round" strokeLinejoin="round">
                <path d="M3 7a2 2 0 0 1 2-2h4l2 2h8a2 2 0 0 1 2 2v8a2 2 0 0 1-2 2H5a2 2 0 0 1-2-2V7Z" />
              </svg>
            </button>
            <button
              onClick={() => setDrawerOpen(true)}
              title="Linked Sheets Menu"
              className="liquid-pill w-9 h-9 rounded-xl flex items-center justify-center cursor-pointer hover:scale-105 transition"
            >
              <svg className="w-4 h-4" viewBox="0 0 24 24" fill="none" stroke="currentColor" strokeWidth="1.8" strokeLinecap="round">
                <path d="M4 6h16M4 12h16M4 18h16" />
              </svg>
            </button>
            <button
              onClick={() => {
                if (sheetOpen && !reportOpen) setReportOpen(true);
                setSheetOpen((v) => !v);
              }}
              title={sheetOpen ? "Hide Sheet Preview" : "Show Sheet Preview"}
              className={`liquid-pill w-9 h-9 rounded-xl flex items-center justify-center cursor-pointer hover:scale-105 transition ${
                !sheetOpen ? "ring-2 ring-[var(--primary)]" : ""
              }`}
            >
              <svg className="w-4 h-4" viewBox="0 0 24 24" fill="none" stroke="currentColor" strokeWidth="1.7" strokeLinecap="round">
                <rect x="3" y="4" width="18" height="16" rx="2" />
                <path d="M9 4v16" />
              </svg>
            </button>
          </div>

          <div className="flex flex-col items-center gap-2.5">
            <button
              onClick={() => setShareModalOpen(true)}
              title="Share report access"
              className="liquid-pill w-9 h-9 rounded-xl flex items-center justify-center cursor-pointer hover:scale-105 transition"
            >
              {shareIconSvg}
            </button>
            <button
              onClick={() => printSection("report")}
              title="Print Dashboard Report"
              className="liquid-pill w-9 h-9 rounded-xl flex items-center justify-center cursor-pointer hover:scale-105 transition"
            >
              <svg className="w-4 h-4" viewBox="0 0 24 24" fill="none" stroke="currentColor" strokeWidth="1.7" strokeLinecap="round">
                <polyline points="6 9 6 2 18 2 18 9" />
                <path d="M6 18H4a2 2 0 0 1-2-2v-5a2 2 0 0 1 2-2h16a2 2 0 0 1 2 2v5a2 2 0 0 1-2 2h-2" />
                <rect x="6" y="14" width="12" height="8" />
              </svg>
            </button>
            <button
              onClick={() => setIsNightMode((v) => !v)}
              role="switch"
              aria-checked={isNightMode}
              title="Switch Day / Night Vision"
              className="liquid-pill w-9 h-9 rounded-xl flex items-center justify-center cursor-pointer hover:scale-105 transition"
            >
              {isNightMode ? (
                <svg className="w-4 h-4" viewBox="0 0 24 24" fill="#93c5fd" stroke="#60a5fa" strokeWidth="1.8">
                  <path d="M21 12.79A9 9 0 1 1 11.21 3 7 7 0 0 0 21 12.79z" />
                </svg>
              ) : (
                <svg className="w-4 h-4" viewBox="0 0 24 24" fill="#f59e0b" stroke="#f59e0b" strokeWidth="2">
                  <circle cx="12" cy="12" r="4" />
                  <path d="M12 2v2M12 20v2M4.93 4.93l1.41 1.41M17.66 17.66l1.41 1.41M2 12h2M20 12h2M4.93 19.07l1.41-1.41M17.66 6.34l1.41-1.41" />
                </svg>
              )}
            </button>
          </div>
        </aside>

        {/* Main Edge-Split Content */}
        <div className="flex-1 flex flex-col gap-3 min-w-0">
          {/* Slim M4 Context Header */}
          <header className="flex flex-wrap items-center justify-between gap-2 px-1 text-xs no-print">
            <div className="flex flex-wrap items-center gap-1.5 min-w-0">
              {activeWb.googleFileId &&
                activeDriveCrumbs.map((crumb, idx) => (
                  <React.Fragment key={`${crumb.id}-${idx}`}>
                    <button
                      onClick={() => openDriveHubAt(activeDriveCrumbs.slice(0, idx + 1))}
                      title={`Open ${crumb.name} in Drive Hub`}
                      className="liquid-pill px-2.5 py-1 rounded-full text-[11px] font-medium text-[var(--muted-foreground)] hover:text-[var(--foreground)] cursor-pointer transition truncate max-w-[160px]"
                    >
                      {crumb.name}
                    </button>
                    <span className="text-[var(--muted-foreground)]">/</span>
                  </React.Fragment>
                ))}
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
                  className="w-48 liquid-pill rounded-full px-3 py-1 text-xs font-semibold focus:outline-none"
                />
              ) : (
                <span
                  onDoubleClick={() => {
                    if (!canEditWb) return;
                    setWbNameDraft(activeWb.fileName);
                    setRenamingWb(true);
                  }}
                  title={canEditWb ? "Double-click to rename" : undefined}
                  className="inline-flex items-center gap-1.5 font-bold text-sm tracking-tight cursor-pointer"
                >
                  <span className="w-1.5 h-1.5 rounded-full bg-[var(--success)]" />
                  <span>{activeWb.fileName}</span>
                </span>
              )}

              <span className="px-2 py-0.5 rounded-full liquid-pill text-[10px] uppercase font-semibold tracking-wide text-[var(--muted-foreground)]">
                {currentRole}
              </span>

              <button
                onClick={() => setDriveModalOpen(true)}
                className="liquid-pill px-2.5 py-1 rounded-full text-[11px] font-medium text-[var(--link)] cursor-pointer hover:scale-[1.02] transition"
              >
                + Link Sheet
              </button>
            </div>

            <div className="flex flex-wrap items-center gap-2">
              {(undoByWb[activeWb.id]?.length ?? 0) > 0 && (
                <button
                  onClick={handleUndoLastStep}
                  title={`Undo (Ctrl+Z): ${
                    undoByWb[activeWb.id][undoByWb[activeWb.id].length - 1]?.summary
                  }`}
                  className="liquid-pill w-8 h-8 rounded-full font-bold text-sm text-[var(--warn)] inline-flex items-center justify-center cursor-pointer hover:scale-[1.04] transition"
                >
                  ↺
                </button>
              )}
              {(redoByWb[activeWb.id]?.length ?? 0) > 0 && (
                <button
                  onClick={handleRedoLastStep}
                  title={`Redo (Ctrl+Y): ${
                    redoByWb[activeWb.id][redoByWb[activeWb.id].length - 1]?.summary
                  }`}
                  className="liquid-pill w-8 h-8 rounded-full font-bold text-sm text-[var(--primary)] inline-flex items-center justify-center cursor-pointer hover:scale-[1.04] transition"
                >
                  ↷
                </button>
              )}

              {(activeWb.googleFileId && (pendingDriveTabs[activeTab.id] || hasPendingDeletes)) ||
              (!activeWb.googleFileId && hasPendingDeletes) ? (
                <>
                  <span
                    title={
                      activeWb.googleFileId
                        ? "Edited in website only — click Change in Google Sheets to sync"
                        : "Tab delete pending"
                    }
                    className="liquid-pill px-2.5 py-1 rounded-full text-[11px] font-medium text-[var(--warn)] inline-flex items-center gap-1.5"
                  >
                    <span className="w-1.5 h-1.5 rounded-full bg-[var(--warn)]" />
                    <span>
                      {activeWb.googleFileId ? "Unsynced" : "Pending"}
                    </span>
                  </span>
                  {canEditWb && (
                    <button
                      onClick={handlePushTabToGoogleSheets}
                      disabled={pushingToDrive}
                      className="cta-dark px-3.5 py-1.5 rounded-full font-semibold inline-flex items-center gap-1.5 cursor-pointer disabled:opacity-60"
                    >
                      <span>
                        {pushingToDrive
                          ? "Updating..."
                          : activeWb.googleFileId
                          ? "Change in Google Sheets"
                          : "Apply Tab Delete"}
                      </span>
                    </button>
                  )}
                  {activeWb.googleFileId && (
                    <a
                      href={`https://docs.google.com/spreadsheets/d/${activeWb.googleFileId}/edit`}
                      target="_blank"
                      rel="noopener noreferrer"
                      title="Open live Google Sheet in Drive (website changes apply only when you click Change in Google Sheets)"
                      className="liquid-pill px-3 py-1.5 rounded-full text-[11px] font-medium inline-flex items-center gap-1 hover:border-[var(--primary)]"
                    >
                      <span>Edit in Google Sheets</span>
                      <svg className="w-3 h-3" viewBox="0 0 24 24" fill="none" stroke="currentColor" strokeWidth="2" strokeLinecap="round">
                        <path d="M7 17L17 7M9 7h8v8" />
                      </svg>
                    </a>
                  )}
                </>
              ) : (
                activeWb.googleFileId && (
                  <>
                    <span className="liquid-pill px-2.5 py-1 rounded-full text-[11px] font-medium text-[var(--ok)] inline-flex items-center gap-1.5">
                      <span className="w-1.5 h-1.5 rounded-full bg-[var(--ok)] animate-pulse" />
                      <span>{syncNotice || "Auto-Sync Live"}</span>
                    </span>
                    <a
                      href={`https://docs.google.com/spreadsheets/d/${activeWb.googleFileId}/edit`}
                      target="_blank"
                      rel="noopener noreferrer"
                      className="cta-dark px-3.5 py-1.5 rounded-full font-semibold inline-flex items-center gap-1.5"
                    >
                      <span>Edit in Google Sheets</span>
                      <svg className="w-3.5 h-3.5" viewBox="0 0 24 24" fill="none" stroke="currentColor" strokeWidth="2" strokeLinecap="round">
                        <path d="M7 17L17 7M9 7h8v8" />
                      </svg>
                    </a>
                  </>
                )
              )}
              <button
                onClick={() => setReportOpen((v) => !v)}
                className="liquid-pill px-3 py-1.5 rounded-full font-semibold cursor-pointer"
              >
                {reportOpen ? "Hide Studio" : "Open Studio"}
              </button>
            </div>
          </header>

          {drivePushError && (
            <div className="px-3.5 py-2 rounded-2xl border border-[var(--error)]/40 bg-[var(--error)]/10 text-xs text-[var(--error)] flex items-center justify-between gap-2 no-print">
              <span>Google Sheets update failed: {drivePushError}</span>
              <button
                onClick={() => setDrivePushError("")}
                className="font-bold cursor-pointer hover:underline"
              >
                Dismiss
              </button>
            </div>
          )}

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
                className="w-full px-3 py-2 rounded-xl cta-dark font-medium cursor-pointer text-left"
              >
                My Drive Folders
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
                        <span className="opacity-70 text-[10px] font-mono shrink-0">
                          {w.shareConfig.generalAccess === "anyone" ? "LINK" : "PRIV"}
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
      <main className="flex-1 flex flex-col md:flex-row items-stretch gap-3 w-full min-w-0">
        {/* LEFT: Lightweight Sheet Preview + Drag Column Headers */}
        {sheetOpen && (
        <section
          id="sheet-pane"
          style={{ flex: reportOpen ? `0 0 ${splitPct}%` : "1 1 100%" }}
          className="liquid-card rounded-[28px] overflow-hidden min-w-0 flex flex-col"
        >
          <div className="px-3.5 py-2 border-b border-[var(--border)] flex flex-wrap items-center justify-between gap-2">
            <div className="min-w-0">
              <h2 className="font-semibold text-sm truncate">
                {activeWb.fileName} › {activeTab.name}
              </h2>
              <p className="text-xs text-[var(--muted-foreground)] truncate">
                Drag headers to Report Studio{canEditWb ? " • Click any Heading or Row # for actions • Click any cell to edit" : ""}
              </p>
            </div>
            <div className="flex flex-wrap items-center gap-1.5 no-print">
              {canEditWb && (
                <>
                  <button
                    type="button"
                    onClick={() => setFixHeadersModalOpen(true)}
                    title="Fix wrong Excel headers or apply a saved column layout"
                    className="liquid-pill px-2.5 py-1 rounded-lg text-[11px] font-medium cursor-pointer hover:border-[var(--primary)]"
                  >
                    Headers / Layout
                  </button>
                  <button
                    type="button"
                    onClick={() => setSaveLayoutModalOpen(true)}
                    title="Save this tab's columns & formulas as a reusable layout"
                    className="liquid-pill px-2.5 py-1 rounded-lg text-[11px] font-medium cursor-pointer hover:border-[var(--primary)]"
                  >
                    Save as Layout
                  </button>
                </>
              )}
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
          {pinnedGraphRow !== null && (
            <div className="px-3.5 py-1.5 border-b border-[var(--primary)]/30 bg-[var(--primary)]/12 flex items-center justify-between gap-2 text-xs">
              <span>
                Pinned row from Graph / Report:{" "}
                <strong>Row {pinnedGraphRow + 1}</strong>
              </span>
              <div className="flex items-center gap-3">
                <button
                  onClick={() => jumpToRow(pinnedGraphRow)}
                  className="text-[var(--link)] hover:underline font-medium cursor-pointer"
                >
                  Scroll to Row
                </button>
                <button
                  onClick={() => setPinnedGraphRow(null)}
                  className="text-[var(--link)] hover:underline font-medium cursor-pointer"
                >
                  Clear Highlight
                </button>
              </div>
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
                        onClick={(e) => {
                          if (pickingGraphAxis && minimalGraphs.length > 0) {
                            const { graphId, slot } = pickingGraphAxis;
                            const targetGraph = minimalGraphs.find(
                              (g, i) => (g.id || `graph_${i + 1}`) === graphId
                            );
                            if (targetGraph) {
                              setMinimalGraphs((prev) =>
                                prev.map((g, i) => {
                                  if ((g.id || `graph_${i + 1}`) !== graphId) return g;
                                  if (slot === "x") return { ...g, xKey: c.key };
                                  if (slot === "y") return { ...g, yKey: c.key };
                                  if (slot === "start") return { ...g, spanStartKey: c.key };
                                  if (slot === "end") return { ...g, spanEndKey: c.key };
                                  return { ...g, spanLabelKey: c.key };
                                })
                              );
                              if (slot === "x" && !targetGraph.yKey) {
                                setPickingGraphAxis({ graphId, slot: "y" });
                              } else if (slot === "start" && !targetGraph.spanEndKey) {
                                setPickingGraphAxis({ graphId, slot: "end" });
                              } else {
                                setPickingGraphAxis(null);
                              }
                              return;
                            }
                          }
                          setSelectedColKey(c.key);
                          if (canEditWb && !c.virtual) {
                            const rect = e.currentTarget.getBoundingClientRect();
                            setRowMenu(null);
                            setColMenu((cur) =>
                              cur?.colKey === c.key
                                ? null
                                : { colKey: c.key, anchor: { left: rect.left, top: rect.bottom + 4 } }
                            );
                          }
                        }}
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
                  const isPinnedGraphRow = pinnedGraphRow === idx;

                  return (
                    <tr
                      key={idx}
                      className={`${
                        isPinnedGraphRow
                          ? "row-graph-pinned"
                          : isCritRow
                          ? "row-critical-hit"
                          : isMarkedRow
                          ? "row-marked-hit"
                          : idx % 2 === 1
                          ? "bg-[var(--row-alt)]"
                          : ""
                      } ${isJumpFlash ? "row-jump-flash" : ""}`}
                    >
                      <td
                        onClick={(e) => {
                          if (canEditWb) {
                            const rect = e.currentTarget.getBoundingClientRect();
                            setColMenu(null);
                            setRowMenu((cur) =>
                              cur?.rowIdx === idx
                                ? null
                                : { rowIdx: idx, anchor: { left: rect.left, top: rect.bottom + 4 } }
                            );
                          } else {
                            jumpToRow(idx);
                          }
                        }}
                        title={
                          canEditWb
                            ? `Click Row ${idx + 1} for Name / Insert / Delete / Highlight`
                            : isPinnedGraphRow
                            ? `Row ${idx + 1} highlighted — click to unhighlight`
                            : `Click to highlight Row ${idx + 1}`
                        }
                        className="px-1.5 py-1.5 text-center font-mono text-[var(--muted-foreground)] border-r border-[var(--border)] bg-[var(--background)]/50 cursor-pointer hover:text-[var(--primary)] truncate"
                      >
                        {idx + 1}
                        {r._rowName ? `·${String(r._rowName).slice(0, 6)}` : ""}
                      </td>
                      {visibleCols.map((c) => {
                        const val = r[c.key] ?? "";
                        const isCritCol = critEval.criticalColKeys.has(c.key);
                        const critHitKind = critEval.criticalCellMap.get(`${idx}:${c.key}`);
                        const isEditingThisCell =
                          editingCell?.rowIdx === idx && editingCell?.colKey === c.key;
                        return (
                          <td
                            key={c.key}
                            onClick={(e) => {
                              if (!canEditWb || c.virtual || isEditingThisCell) return;
                              setColMenu(null);
                              setRowMenu(null);
                              const rect = e.currentTarget.getBoundingClientRect();
                              setDateCellAnchor(
                                c.type === "date"
                                  ? { left: rect.left, top: rect.bottom + 4 }
                                  : null
                              );
                              setSelectedCell({ rowIdx: idx, colKey: c.key });
                              setEditingCell({ rowIdx: idx, colKey: c.key });
                              setCellDraft(
                                c.type === "boolean" ? (val ? "true" : "false") : String(val)
                              );
                            }}
                            title={
                              canEditWb && !c.virtual
                                ? c.type === "date"
                                  ? "Click to type date (e.g. 10/11/2023 or 2023-11-10) or pick from calendar"
                                  : "Click to edit in website first"
                                : undefined
                            }
                            className={`group px-2 py-1.5 border-r border-[var(--border)] truncate ${
                              canEditWb && !c.virtual ? "cursor-text" : ""
                            } ${
                              critHitKind
                                ? "cell-critical-hit"
                                : isCritCol
                                ? "col-critical-cell"
                                : ""
                            }`}
                          >
                            {isEditingThisCell ? (
                              <input
                                autoFocus
                                value={cellDraft}
                                placeholder={c.type === "date" ? "YYYY-MM-DD" : undefined}
                                onChange={(e) => setCellDraft(e.target.value)}
                                onBlur={() => commitCellEdit(idx, c.key, cellDraft)}
                                onKeyDown={(e) => {
                                  if (e.key === "Enter") {
                                    e.preventDefault();
                                    commitCellEdit(idx, c.key, cellDraft);
                                  } else if (e.key === "Escape") {
                                    e.preventDefault();
                                    setEditingCell(null);
                                    setDateCellAnchor(null);
                                  }
                                }}
                                className="w-full px-1 py-0.5 rounded border border-[var(--primary)] bg-[var(--card)] text-[var(--foreground)] text-xs focus:outline-none"
                              />
                            ) : (
                              <div className="flex items-center justify-between gap-1">
                                <span className="truncate">
                                  {critHitKind && <span className="mr-1">⚠</span>}
                                  {c.type === "boolean" ? (val ? "Yes" : "No") : String(val)}
                                </span>
                                {canEditWb && !c.virtual && String(val) !== "" && (
                                  <button
                                    type="button"
                                    onClick={(e) => {
                                      e.stopPropagation();
                                      commitCellEdit(idx, c.key, "");
                                    }}
                                    title="Delete cell item"
                                    className="opacity-0 group-hover:opacity-100 text-[10px] text-[var(--muted-foreground)] hover:text-[var(--error)] px-0.5 cursor-pointer shrink-0 no-print"
                                  >
                                    ✕
                                  </button>
                                )}
                              </div>
                            )}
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
            {visibleTabs.map((t) => {
              const active = t.id === activeTab.id;
              const hasReport = hasStudioReportContent(t.styles?.studioReport);
              return (
                <div
                  key={t.id}
                  className={`rounded-md border text-xs font-medium whitespace-nowrap shrink-0 inline-flex items-center ${
                    active
                      ? "border-[var(--primary)] bg-[var(--card)] text-[var(--primary)] font-semibold"
                      : "border-transparent text-[var(--muted-foreground)] hover:bg-[var(--card)]"
                  }`}
                >
                  <button
                    onClick={() => selectSheetTab(activeWb.id, t.id)}
                    className="px-2.5 py-1 cursor-pointer inline-flex items-center gap-1.5"
                  >
                    <span>{t.name}</span>
                    {hasReport && (
                      <span
                        title="Saved Report Studio cards on this sheet"
                        className="w-1.5 h-1.5 rounded-full bg-[var(--success)]"
                      />
                    )}
                  </button>
                  {canEditWb && visibleTabs.length > 1 && (
                    <button
                      type="button"
                      onClick={(e) => {
                        e.stopPropagation();
                        handleStageDeleteTab(t);
                      }}
                      title={`Delete tab "${t.name}" in website first`}
                      className="pr-2 pl-0.5 py-1 text-[10px] opacity-60 hover:opacity-100 hover:text-[var(--error)] cursor-pointer"
                    >
                      ✕
                    </button>
                  )}
                </div>
              );
            })}
            {canEditWb && (
              <button
                type="button"
                onClick={() => setNewTabModalOpen(true)}
                title="Add new tab & pick a layout"
                className="px-2.5 py-1 rounded-md border border-dashed border-[var(--border)] text-xs font-semibold text-[var(--primary)] hover:border-[var(--primary)] hover:bg-[var(--card)] whitespace-nowrap shrink-0 cursor-pointer"
              >
                + New Tab
              </button>
            )}
          </div>
        </section>
        )}

        {/* Splitter */}
        {sheetOpen && reportOpen && (
          <div
            onMouseDown={(downEv) => {
              downEv.preventDefault();
              window.getSelection()?.removeAllRanges();
              const prevSelect = document.body.style.userSelect;
              const prevCursor = document.body.style.cursor;
              document.body.style.userSelect = "none";
              document.body.style.cursor = "col-resize";
              const onMove = (e: MouseEvent) => {
                e.preventDefault();
                const w = window.innerWidth;
                setSplitPct(Math.max(25, Math.min(72, Math.round((e.clientX / w) * 100))));
              };
              const onUp = () => {
                document.body.style.userSelect = prevSelect;
                document.body.style.cursor = prevCursor;
                window.removeEventListener("mousemove", onMove);
                window.removeEventListener("mouseup", onUp);
              };
              window.addEventListener("mousemove", onMove);
              window.addEventListener("mouseup", onUp);
            }}
            id="split-resizer"
            className="hidden md:flex w-2 cursor-col-resize items-center justify-center rounded hover:bg-[var(--primary)]/30 select-none no-print"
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
            markedCols={markedCols}
            setMarkedCols={setMarkedCols}
            minimalGraphs={minimalGraphs}
            setMinimalGraphs={setMinimalGraphs}
            pickingGraphAxis={pickingGraphAxis}
            setPickingGraphAxis={setPickingGraphAxis}
            pinnedRowIdx={pinnedGraphRow}
            reportSaveStatus={reportSaveStatus}
            googleFileId={activeWb.googleFileId}
            lookerStudioUrl={activeWb.shareConfig?.lookerStudioUrl}
            canEditWb={canEditWb}
            onOpenLookerModal={() => setLookerModalOpen(true)}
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

      {/* Modals & Floating Grid Menus */}
      {sharedModals}

      {colMenu && (() => {
        const menuCol = visibleCols.find((c) => c.key === colMenu.colKey);
        if (!menuCol) return null;
        return (
          <ColumnHeadingPopover
            col={menuCol}
            anchor={colMenu.anchor}
            canDelete={visibleCols.length > 1}
            onClose={() => setColMenu(null)}
            onRename={(lbl) => handleRenameColumn(menuCol.key, lbl)}
            onInsertLeft={() => handleInsertColumn(menuCol.key, 0)}
            onInsertRight={() => handleInsertColumn(menuCol.key, 1)}
            onDelete={() => handleDeleteColumn(menuCol.key)}
            onChangeType={(t) => handleChangeColumnType(menuCol.key, t)}
          />
        );
      })()}

      {rowMenu && activeTab.rows[rowMenu.rowIdx] && (
        <RowHeadingPopover
          rowNum={rowMenu.rowIdx + 1}
          rowName={String(activeTab.rows[rowMenu.rowIdx]?._rowName ?? "")}
          isPinned={pinnedGraphRow === rowMenu.rowIdx}
          canDelete={activeTab.rows.length > 1}
          anchor={rowMenu.anchor}
          onClose={() => setRowMenu(null)}
          onSaveName={(name) => handleSaveRowName(rowMenu.rowIdx, name)}
          onInsertAbove={() => handleInsertRowAt(rowMenu.rowIdx, 0)}
          onInsertBelow={() => handleInsertRowAt(rowMenu.rowIdx, 1)}
          onDelete={() => handleDeleteRowAt(rowMenu.rowIdx)}
          onToggleHighlight={() => jumpToRow(rowMenu.rowIdx)}
        />
      )}

      {editingCell && dateCellAnchor && (
        <DateCellCalendarPopover
          value={cellDraft}
          anchor={dateCellAnchor}
          onPickDate={(iso) => commitCellEdit(editingCell.rowIdx, editingCell.colKey, iso)}
        />
      )}

      <MergeNamesModal
        open={mergeModalOpen}
        columns={visibleCols}
        rows={activeTab.rows}
        initialColKey={mergeDefaultColKey}
        undoCount={undoByWb[activeWb.id]?.length ?? 0}
        lastUndoSummary={
          undoByWb[activeWb.id]?.[undoByWb[activeWb.id].length - 1]?.summary
        }
        onUndoLast={handleUndoLastStep}
        onClose={() => setMergeModalOpen(false)}
        onApplyRows={(nextRows, summary, extraSteps) => {
          const prevRowsSnapshot = activeTab.rows;
          if (extraSteps && extraSteps.length > 0) {
            pushUndoSteps(
              activeWb.id,
              extraSteps.map((st) => ({
                kind: "rows",
                tabId: activeTab.id,
                prevRows: st.prevRows,
                summary: st.summary,
              }))
            );
          } else {
            pushUndoSteps(activeWb.id, [
              { kind: "rows", tabId: activeTab.id, prevRows: prevRowsSnapshot, summary },
            ]);
          }
          if (activeWb.googleFileId) {
            const nextPending = { ...pendingDriveTabsRef.current, [activeTab.id]: true };
            pendingDriveTabsRef.current = nextPending;
            setPendingDriveTabs(nextPending);
          }
          setDrivePushError("");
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

      <NewTabModal
        open={newTabModalOpen}
        onClose={() => setNewTabModalOpen(false)}
        defaultTabName={`Sheet ${activeWb.tabs.length + 1}`}
        currentTab={activeTab}
        savedLayouts={savedLayouts}
        creating={creatingTab}
        onDeleteLayout={handleDeleteLayout}
        onCreateTab={async (params: {
          tabName: string;
          columns: ColumnDef[];
          rows: SheetRow[];
          mode: SheetTabDTO["mode"];
          anchorDateCol?: string | null;
          operations: string[];
          studioReport?: StudioReportState;
        }) => {
          setCreatingTab(true);
          try {
            const res = await fetch(`/api/workbooks/${activeWb.id}`, {
              method: "PATCH",
              headers: { "Content-Type": "application/json" },
              body: JSON.stringify({
                action: "add_tab",
                viaShareLink: shareWbId === activeWb.id,
                ...params,
              }),
            });
            const d = await res.json().catch(() => null);
            if (d?.workbook) {
              if (d.workbook.activeTabId) {
                selectedTabByWbRef.current[activeWb.id] = d.workbook.activeTabId;
              }
              setWorkbooks((prev) =>
                mergeWorkbookUpdate(
                  prev,
                  d.workbook,
                  selectedTabByWbRef.current,
                  getPendingTabIdSet()
                )
              );
              setNewTabModalOpen(false);
              setSyncNotice(
                d.syncError
                  ? `Tab created (${d.syncError})`
                  : activeWb.googleFileId
                  ? `Added tab "${params.tabName}" to Google Sheets ✓`
                  : `Added tab "${params.tabName}" ✓`
              );
              setTimeout(() => setSyncNotice(""), 3200);
            }
          } finally {
            setCreatingTab(false);
          }
        }}
      />

      <SaveLayoutModal
        open={saveLayoutModalOpen}
        onClose={() => setSaveLayoutModalOpen(false)}
        tab={activeTab}
        saving={savingLayout}
        onSave={async (name, includeReport) => {
          setSavingLayout(true);
          try {
            const base = buildLayoutFromTab(name, activeTab);
            const layout: SavedLayout = includeReport
              ? base
              : { ...base, studioReport: undefined };
            const nextLocal = mergeSavedLayouts([layout], loadLocalSavedLayouts());
            saveLocalSavedLayouts(nextLocal);
            setSavedLayouts(nextLocal);
            const res = await fetch("/api/layouts", {
              method: "POST",
              headers: { "Content-Type": "application/json" },
              body: JSON.stringify({ layout, layouts: nextLocal }),
            }).catch(() => null);
            const d = res && res.ok ? await res.json().catch(() => null) : null;
            if (d?.layouts) {
              const merged = mergeSavedLayouts(nextLocal, d.layouts);
              saveLocalSavedLayouts(merged);
              setSavedLayouts(merged);
            }
            setSaveLayoutModalOpen(false);
            setSyncNotice(
              d?.savedToDrive
                ? `Saved layout "${layout.name}" to Drive ✓`
                : `Saved layout "${layout.name}" ✓`
            );
            setTimeout(() => setSyncNotice(""), 2800);
          } finally {
            setSavingLayout(false);
          }
        }}
      />

      <FixHeadersLayoutModal
        open={fixHeadersModalOpen}
        onClose={() => setFixHeadersModalOpen(false)}
        tab={activeTab}
        savedLayouts={savedLayouts}
        onDeleteLayout={handleDeleteLayout}
        onApplyLayout={(layout, restoreHeadersAsFirstRow) => {
          pushUndoSteps(activeWb.id, [
            {
              kind: "layout",
              tabId: activeTab.id,
              prevColumns: activeTab.columns,
              prevRows: activeTab.rows,
              prevMode: activeTab.mode,
              prevAnchorDateCol: activeTab.anchorDateCol,
              prevOperations: activeTab.operations,
              prevStyles: activeTab.styles,
              summary: `Applied layout "${layout.name}"`,
            },
          ]);
          const applied = applyLayoutToTab({
            currentColumns: activeTab.columns,
            currentRows: activeTab.rows,
            layoutColumns: layout.columns,
            restoreCurrentHeadersAsFirstRow: restoreHeadersAsFirstRow,
          });
          if (activeWb.googleFileId) {
            const nextPending = { ...pendingDriveTabsRef.current, [activeTab.id]: true };
            pendingDriveTabsRef.current = nextPending;
            setPendingDriveTabs(nextPending);
          }
          setDrivePushError("");
          persistTabPatch(
            (tab) => ({
              ...tab,
              columns: applied.columns,
              rows: applied.rows,
              mode: layout.mode || tab.mode,
              anchorDateCol: layout.anchorDateCol ?? tab.anchorDateCol,
              operations: layout.operations?.length ? layout.operations : tab.operations,
              styles: layout.studioReport
                ? {
                    cellStyles: tab.styles?.cellStyles || {},
                    colHeaderStyles: tab.styles?.colHeaderStyles || {},
                    studioReport: layout.studioReport,
                  }
                : tab.styles,
            }),
            `Applied layout "${layout.name}"${restoreHeadersAsFirstRow ? " (restored Row 1 data)" : ""}`
          );
          if (layout.studioReport) {
            setDropCards(layout.studioReport.dropCards || []);
            setMarkedHighlight(layout.studioReport.markedHighlight || null);
            setMarkedCols(layout.studioReport.markedCols || []);
            setMinimalGraphs(normalizeStudioGraphs(layout.studioReport));
          }
          setSyncNotice(`Applied layout "${layout.name}" ✓`);
          setTimeout(() => setSyncNotice(""), 2600);
        }}
        onPromoteRow={(rowIdx0) => {
          pushUndoSteps(activeWb.id, [
            {
              kind: "layout",
              tabId: activeTab.id,
              prevColumns: activeTab.columns,
              prevRows: activeTab.rows,
              prevMode: activeTab.mode,
              prevAnchorDateCol: activeTab.anchorDateCol,
              prevOperations: activeTab.operations,
              prevStyles: activeTab.styles,
              summary: `Promoted Row ${rowIdx0 + 1} as headers`,
            },
          ]);
          const promoted = promoteRowToHeaders(activeTab.columns, activeTab.rows, rowIdx0);
          if (activeWb.googleFileId) {
            const nextPending = { ...pendingDriveTabsRef.current, [activeTab.id]: true };
            pendingDriveTabsRef.current = nextPending;
            setPendingDriveTabs(nextPending);
          }
          setDrivePushError("");
          persistTabPatch(
            (tab) => ({
              ...tab,
              columns: promoted.columns,
              rows: promoted.rows,
            }),
            `Promoted Row ${rowIdx0 + 1} as column headers`
          );
          setSyncNotice(`Row ${rowIdx0 + 1} promoted to column headers ✓`);
          setTimeout(() => setSyncNotice(""), 2600);
        }}
      />

      {activeWb.googleFileId && (
        <LookerLinkModal
          open={lookerModalOpen}
          onClose={() => setLookerModalOpen(false)}
          fileName={activeWb.fileName}
          googleFileId={activeWb.googleFileId}
          initialUrl={activeWb.shareConfig?.lookerStudioUrl}
          saving={savingLookerUrl}
          onSaveUrl={async (nextUrl) => {
            setSavingLookerUrl(true);
            try {
              const res = await fetch(`/api/workbooks/${activeWb.id}`, {
                method: "PATCH",
                headers: { "Content-Type": "application/json" },
                body: JSON.stringify({
                  action: "update_looker_url",
                  viaShareLink: shareWbId === activeWb.id,
                  lookerStudioUrl: nextUrl,
                }),
              });
              const d = await res.json().catch(() => null);
              if (d?.workbook) {
                setWorkbooks((prev) =>
                  mergeWorkbookUpdate(
                    prev,
                    d.workbook,
                    selectedTabByWbRef.current,
                    getPendingTabIdSet()
                  )
                );
              }
              setLookerModalOpen(false);
              setSyncNotice(
                nextUrl
                  ? "Saved Looker Studio link ✓"
                  : "Reset Looker Studio link to auto-connect ✓"
              );
              setTimeout(() => setSyncNotice(""), 2600);
            } finally {
              setSavingLookerUrl(false);
            }
          }}
        />
      )}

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
            setWorkbooks((prev) =>
              mergeWorkbookUpdate(prev, d.workbook, selectedTabByWbRef.current)
            );
          }
        }}
      />
        </div>
      </div>
    </div>
  );
}
