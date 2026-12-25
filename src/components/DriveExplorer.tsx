"use client";

import React, { useCallback, useEffect, useState } from "react";
import * as XLSX from "xlsx";
import { normalizeBannerMatrix } from "@/lib/studioEngine";
import type { WorkbookDTO } from "@/types/sheet";

export interface DriveFolderItem {
  id: string;
  name: string;
  parentId: string;
  modifiedTime?: string;
  sharedBy?: string;
}

export interface DriveFileItem {
  id: string;
  name: string;
  mimeType?: string;
  isGoogleSheet?: boolean;
  modifiedTime?: string;
  webViewLink?: string;
  folderId: string;
  folderName: string;
  hasSavedReport?: boolean;
  sharedBy?: string;
}

interface DriveExplorerProps {
  googleConnected: boolean;
  googleOAuthConfigured: boolean;
  googleEmail: string | null;
  initialBreadcrumb?: { id: string; name: string }[];
  onWorkbookReady: (wb: WorkbookDTO, location?: { id: string; name: string }[]) => void;
  compact?: boolean;
}

export function DriveExplorer({
  googleConnected,
  googleOAuthConfigured,
  googleEmail,
  initialBreadcrumb,
  onWorkbookReady,
  compact = false,
}: DriveExplorerProps) {
  const [folders, setFolders] = useState<DriveFolderItem[]>([]);
  const [files, setFiles] = useState<DriveFileItem[]>([]);
  const [breadcrumb, setBreadcrumb] = useState<{ id: string; name: string }[]>(() =>
    initialBreadcrumb && initialBreadcrumb.length > 0
      ? initialBreadcrumb
      : [{ id: "root", name: "My Drive" }]
  );
  const [loading, setLoading] = useState(false);
  const [busyMsg, setBusyMsg] = useState<string>("");
  const [errMsg, setErrMsg] = useState<string>("");
  const [search, setSearch] = useState("");
  const [sheetUrlInput, setSheetUrlInput] = useState("");

  // Inline creators
  const [showNewFolder, setShowNewFolder] = useState(false);
  const [newFolderName, setNewFolderName] = useState("");

  const [showNewSheet, setShowNewSheet] = useState(false);
  const [newSheetName, setNewSheetName] = useState("");
  const [newSheetTemplate, setNewSheetTemplate] = useState<"blank" | "spares" | "stock">("blank");

  const currentFolder = breadcrumb[breadcrumb.length - 1] || { id: "root", name: "My Drive" };
  const currentFolderId = currentFolder.id;
  const currentFolderName = currentFolder.name;

  const loadDrive = useCallback(
    async (targetFolderId = currentFolderId, query = search) => {
      if (!googleConnected) return;
      setLoading(true);
      setErrMsg("");
      try {
        const params = new URLSearchParams({ folderId: targetFolderId });
        if (query.trim()) params.set("q", query.trim());
        const res = await fetch(`/api/drive?${params.toString()}`);
        const d = await res.json();
        if (d.error) setErrMsg(d.error);
        if (Array.isArray(d.folders)) setFolders(d.folders);
        if (Array.isArray(d.files)) setFiles(d.files);
      } catch {
        setErrMsg("Could not load Google Drive folders.");
      } finally {
        setLoading(false);
      }
    },
    [googleConnected, currentFolderId, search]
  );

  useEffect(() => {
    const t = setTimeout(() => {
      loadDrive(currentFolderId, search);
    }, search ? 250 : 0);
    return () => clearTimeout(t);
  }, [currentFolderId, search, loadDrive]);

  const openFolder = (folder: DriveFolderItem) => {
    setSearch("");
    setShowNewFolder(false);
    setShowNewSheet(false);
    setBreadcrumb((prev) => {
      const idx = prev.findIndex((b) => b.id === folder.id);
      if (idx >= 0) return prev.slice(0, idx + 1);
      return [...prev, { id: folder.id, name: folder.name }];
    });
  };

  const openSharedWithMe = () => {
    setSearch("");
    setShowNewFolder(false);
    setShowNewSheet(false);
    setBreadcrumb([{ id: "sharedWithMe", name: "Shared with me" }]);
  };

  const openMyDriveRoot = () => {
    setSearch("");
    setShowNewFolder(false);
    setShowNewSheet(false);
    setBreadcrumb([{ id: "root", name: "My Drive" }]);
  };

  const isInSharedArea = breadcrumb[0]?.id === "sharedWithMe";
  const targetWriteFolderId =
    currentFolderId === "sharedWithMe" ? "root" : currentFolderId;

  const handleCreateFolder = async () => {
    const clean = newFolderName.trim();
    if (!clean) return;
    setBusyMsg(`Creating folder "${clean}"...`);
    setErrMsg("");
    try {
      const res = await fetch("/api/drive", {
        method: "POST",
        headers: { "Content-Type": "application/json" },
        body: JSON.stringify({
          action: "create_folder",
          name: clean,
          parentId: targetWriteFolderId,
        }),
      });
      const data = await res.json();
      if (!res.ok) throw new Error(data.error || "Failed to create folder");
      setNewFolderName("");
      setShowNewFolder(false);
      if (data.folder) {
        openFolder(data.folder);
      } else {
        await loadDrive(currentFolderId, search);
      }
    } catch (e) {
      setErrMsg(e instanceof Error ? e.message : "Failed to create folder");
    } finally {
      setBusyMsg("");
    }
  };

  const handleCreateSheetInFolder = async () => {
    const clean = newSheetName.trim() || `Factory_Sheet_${Date.now()}`;
    setBusyMsg(`Creating Google Sheet "${clean}" in ${currentFolderName}...`);
    setErrMsg("");
    try {
      const res = await fetch("/api/drive", {
        method: "POST",
        headers: { "Content-Type": "application/json" },
        body: JSON.stringify({
          action: "create_sheet",
          fileName: clean,
          folderId: targetWriteFolderId,
          template: newSheetTemplate,
        }),
      });
      const data = await res.json();
      if (!res.ok) throw new Error(data.error || "Failed to create sheet");
      setNewSheetName("");
      setShowNewSheet(false);
      if (data.workbook) onWorkbookReady(data.workbook, breadcrumb);
    } catch (e) {
      setErrMsg(e instanceof Error ? e.message : "Failed to create Google Sheet");
    } finally {
      setBusyMsg("");
    }
  };

  const handleImportExcelToFolder = async (e: React.ChangeEvent<HTMLInputElement>) => {
    const file = e.target.files?.[0];
    if (!file) return;
    setBusyMsg(`Uploading "${file.name}" into ${currentFolderName}...`);
    setErrMsg("");
    try {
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

      const res = await fetch("/api/drive", {
        method: "POST",
        headers: { "Content-Type": "application/json" },
        body: JSON.stringify({
          action: "import_excel_to_folder",
          fileName: file.name,
          folderId: targetWriteFolderId,
          tabs,
        }),
      });
      const data = await res.json();
      if (!res.ok) throw new Error(data.error || "Excel import to Drive failed");
      if (data.workbook) onWorkbookReady(data.workbook, breadcrumb);
    } catch (err) {
      setErrMsg(err instanceof Error ? err.message : "Import failed");
    } finally {
      setBusyMsg("");
      e.target.value = "";
    }
  };

  const handleOpenDriveFile = async (f: DriveFileItem) => {
    setBusyMsg(`Opening "${f.name}"...`);
    setErrMsg("");
    try {
      const res = await fetch("/api/drive", {
        method: "POST",
        headers: { "Content-Type": "application/json" },
        body: JSON.stringify({
          spreadsheetId: f.id,
          mimeType: f.mimeType,
        }),
      });
      const data = await res.json();
      if (!res.ok) throw new Error(data.error || "Could not open file");
      if (data.workbook) {
        const locationPath =
          f.folderId && f.folderId !== currentFolderId && f.folderName && f.folderName !== "My Drive"
            ? [...breadcrumb, { id: f.folderId, name: f.folderName }]
            : breadcrumb;
        onWorkbookReady(data.workbook, locationPath);
      }
    } catch (err) {
      setErrMsg(err instanceof Error ? err.message : "Failed to open Drive file");
    } finally {
      setBusyMsg("");
    }
  };

  const handleConnectSheetUrl = async () => {
    const raw = sheetUrlInput.trim();
    if (!raw) return;
    const match = raw.match(/\/spreadsheets\/d\/([a-zA-Z0-9-_]+)/) || raw.match(/^([a-zA-Z0-9-_]{20,})$/);
    if (!match) {
      setErrMsg("Paste a valid Google Sheets URL (https://docs.google.com/spreadsheets/d/...)");
      return;
    }
    setBusyMsg("Linking Google Sheet...");
    setErrMsg("");
    try {
      const res = await fetch("/api/drive", {
        method: "POST",
        headers: { "Content-Type": "application/json" },
        body: JSON.stringify({ spreadsheetId: match[1] }),
      });
      const data = await res.json();
      if (!res.ok) throw new Error(data.error || "Could not link Google Sheet");
      setSheetUrlInput("");
      if (data.workbook) onWorkbookReady(data.workbook, [{ id: "root", name: "My Drive" }]);
    } catch (err) {
      setErrMsg(err instanceof Error ? err.message : "Failed to connect Google Sheet URL");
    } finally {
      setBusyMsg("");
    }
  };

  if (!googleConnected) {
    return (
      <div className="liquid-card rounded-3xl p-5 flex flex-wrap items-center justify-between gap-4 text-xs">
        <div>
          <div className="font-bold text-sm text-[var(--foreground)]">Connect Google Drive</div>
          <p className="text-[var(--muted-foreground)] mt-0.5">
            {googleOAuthConfigured
              ? "Sign in with Google to browse your Drive folders, create sheets, and import Excel files."
              : "Add GOOGLE_CLIENT_ID & GOOGLE_CLIENT_SECRET in .env to browse and sync live Google Drive folders."}
          </p>
        </div>
        {googleOAuthConfigured && (
          <a
            href="/api/auth/google"
            className="cta-dark px-5 py-2.5 rounded-full font-semibold whitespace-nowrap inline-flex items-center gap-2"
          >
            <span>Sign in with Google</span>
          </a>
        )}
      </div>
    );
  }

  const FolderSvg = (
    <svg className="w-4 h-4 text-[var(--foreground)] shrink-0" viewBox="0 0 24 24" fill="none" stroke="currentColor" strokeWidth="1.65" strokeLinecap="round" strokeLinejoin="round">
      <path d="M3 7a2 2 0 0 1 2-2h4l2 2h8a2 2 0 0 1 2 2v8a2 2 0 0 1-2 2H5a2 2 0 0 1-2-2V7Z" />
    </svg>
  );
  const SheetSvg = (
    <svg className="w-4 h-4 text-[var(--primary)] shrink-0" viewBox="0 0 24 24" fill="none" stroke="currentColor" strokeWidth="1.65" strokeLinecap="round">
      <rect x="4" y="3" width="16" height="18" rx="2" />
      <path d="M8 9h8M8 13h8M8 17h5M12 9v8" />
    </svg>
  );
  const UploadSvg = (
    <svg className="w-3.5 h-3.5 shrink-0" viewBox="0 0 24 24" fill="none" stroke="currentColor" strokeWidth="1.8" strokeLinecap="round" strokeLinejoin="round">
      <path d="M21 15v4a2 2 0 0 1-2 2H5a2 2 0 0 1-2-2v-4" />
      <polyline points="17 8 12 3 7 8" />
      <line x1="12" y1="3" x2="12" y2="15" />
    </svg>
  );

  return (
    <div className="space-y-4 text-xs">
      {/* #4 Split Action Row: Left Create/Upload | Right Paste Google Sheet URL */}
      <div className={`grid gap-3.5 ${compact ? "grid-cols-1" : "grid-cols-1 md:grid-cols-2"}`}>
        <div className="liquid-card rounded-3xl p-4 sm:p-5 flex flex-wrap items-center justify-between gap-3">
          <div className="min-w-0">
            <div className="text-xs font-bold text-[var(--foreground)]">Create or Upload</div>
            <div className="text-[11px] text-[var(--muted-foreground)] truncate">
              Inside <strong className="text-[var(--foreground)]">{currentFolderName}</strong>
              {googleEmail ? ` • ${googleEmail}` : ""}
            </div>
          </div>
          <div className="flex flex-wrap items-center gap-1.5">
            <button
              onClick={() => {
                setShowNewFolder((v) => !v);
                setShowNewSheet(false);
              }}
              className="liquid-pill px-3 py-2 rounded-xl font-medium hover:scale-[1.01] transition cursor-pointer"
            >
              + Folder
            </button>
            <button
              onClick={() => {
                setShowNewSheet((v) => !v);
                setShowNewFolder(false);
                if (!newSheetName) setNewSheetName(`Factory_Sheet_${files.length + 1}`);
              }}
              className="liquid-pill px-3 py-2 rounded-xl font-medium hover:scale-[1.01] transition cursor-pointer"
            >
              + Sheet
            </button>
            <label className="cta-dark px-3.5 py-2 rounded-xl font-semibold inline-flex items-center gap-1.5 cursor-pointer">
              {UploadSvg}
              <span>Import</span>
              <input
                type="file"
                accept=".xlsx,.xls,.csv,.tsv,.txt"
                onChange={handleImportExcelToFolder}
                className="hidden"
              />
            </label>
          </div>
        </div>

        <div className="liquid-card rounded-3xl p-4 sm:p-5 flex items-center gap-2">
          <input
            type="url"
            value={sheetUrlInput}
            onChange={(e) => setSheetUrlInput(e.target.value)}
            onKeyDown={(e) => {
              if (e.key === "Enter") handleConnectSheetUrl();
            }}
            placeholder="Paste Google Sheet URL (https://docs.google.com/spreadsheets/d/...)..."
            className="flex-1 min-w-0 bg-transparent px-1 py-1 text-xs focus:outline-none text-[var(--foreground)] placeholder:text-[var(--muted-foreground)]"
          />
          <button
            onClick={handleConnectSheetUrl}
            disabled={Boolean(busyMsg)}
            className="cta-dark px-4 py-2 rounded-xl font-semibold cursor-pointer disabled:opacity-60 shrink-0"
          >
            Open Link
          </button>
        </div>
      </div>

      {/* Inline New Folder Creator */}
      {showNewFolder && (
        <div className="liquid-card rounded-2xl p-3 flex flex-wrap items-center gap-2">
          <input
            autoFocus
            type="text"
            value={newFolderName}
            onChange={(e) => setNewFolderName(e.target.value)}
            onKeyDown={(e) => {
              if (e.key === "Enter") handleCreateFolder();
              if (e.key === "Escape") setShowNewFolder(false);
            }}
            placeholder={`Folder name inside ${currentFolderName}...`}
            className="flex-1 min-w-[180px] liquid-pill rounded-xl px-3 py-1.5 focus:outline-none"
          />
          <button
            onClick={handleCreateFolder}
            className="cta-dark px-3.5 py-1.5 rounded-xl font-semibold cursor-pointer"
          >
            Create Folder
          </button>
          <button
            onClick={() => setShowNewFolder(false)}
            className="liquid-pill px-3 py-1.5 rounded-xl text-[var(--muted-foreground)] cursor-pointer"
          >
            Cancel
          </button>
        </div>
      )}

      {/* Inline New Sheet Creator */}
      {showNewSheet && (
        <div className="liquid-card rounded-2xl p-3 flex flex-wrap items-center gap-2">
          <input
            autoFocus
            type="text"
            value={newSheetName}
            onChange={(e) => setNewSheetName(e.target.value)}
            onKeyDown={(e) => {
              if (e.key === "Enter") handleCreateSheetInFolder();
              if (e.key === "Escape") setShowNewSheet(false);
            }}
            placeholder={`Sheet name in ${currentFolderName}...`}
            className="flex-1 min-w-[160px] liquid-pill rounded-xl px-3 py-1.5 focus:outline-none"
          />
          <select
            value={newSheetTemplate}
            onChange={(e) =>
              setNewSheetTemplate(e.target.value as "blank" | "spares" | "stock")
            }
            className="liquid-pill rounded-xl px-2.5 py-1.5"
          >
            <option value="blank">Blank Sheet</option>
            <option value="spares">Spare Parts Log</option>
            <option value="stock">Monthly Store Stock</option>
          </select>
          <button
            onClick={handleCreateSheetInFolder}
            className="cta-dark px-3.5 py-1.5 rounded-xl font-semibold cursor-pointer"
          >
            Create &amp; Open
          </button>
          <button
            onClick={() => setShowNewSheet(false)}
            className="liquid-pill px-3 py-1.5 rounded-xl text-[var(--muted-foreground)] cursor-pointer"
          >
            Cancel
          </button>
        </div>
      )}

      {busyMsg && (
        <div className="liquid-pill p-2.5 rounded-2xl text-[var(--primary)] font-medium">
          {busyMsg}
        </div>
      )}
      {errMsg && (
        <div className="liquid-pill p-2.5 rounded-2xl text-[var(--error)] font-medium">
          {errMsg}
        </div>
      )}

      {/* Breadcrumbs + My Drive / Shared switch + Up + Search + Refresh */}
      <div className="flex flex-wrap items-center justify-between gap-2 px-1 text-[11px]">
        <div className="flex flex-wrap items-center gap-1.5 font-bold uppercase tracking-wider text-[var(--muted-foreground)] min-w-0">
          {breadcrumb.map((b, i) => (
            <React.Fragment key={b.id}>
              {i > 0 && <span>/</span>}
              <button
                onClick={() => {
                  setBreadcrumb((prev) => prev.slice(0, i + 1));
                  setSearch("");
                }}
                className={`hover:text-[var(--foreground)] cursor-pointer transition truncate max-w-[200px] ${
                  b.id === currentFolderId && !search.trim()
                    ? "text-[var(--foreground)]"
                    : ""
                }`}
              >
                {b.name}
              </button>
            </React.Fragment>
          ))}
        </div>

        <div className="flex flex-wrap items-center gap-1.5">
          <div className="liquid-pill p-0.5 rounded-full inline-flex items-center gap-0.5">
            <button
              onClick={openMyDriveRoot}
              className={`px-2.5 py-1 rounded-full font-semibold cursor-pointer transition ${
                !isInSharedArea
                  ? "bg-slate-950 text-white"
                  : "text-[var(--muted-foreground)] hover:text-[var(--foreground)]"
              }`}
            >
              My Drive
            </button>
            <button
              onClick={openSharedWithMe}
              className={`px-2.5 py-1 rounded-full font-semibold cursor-pointer transition ${
                isInSharedArea
                  ? "bg-slate-950 text-white"
                  : "text-[var(--muted-foreground)] hover:text-[var(--foreground)]"
              }`}
            >
              Shared with me
            </button>
          </div>
          {breadcrumb.length > 1 && (
            <button
              onClick={() => {
                setBreadcrumb((prev) => prev.slice(0, -1));
                setSearch("");
              }}
              className="liquid-pill px-2.5 py-1 rounded-full font-semibold cursor-pointer text-[var(--foreground)]"
            >
              ← Up
            </button>
          )}
          <input
            type="text"
            value={search}
            onChange={(e) => setSearch(e.target.value)}
            placeholder="Search Drive..."
            className="liquid-pill rounded-full px-3 py-1 text-xs w-40 focus:outline-none"
          />
          <button
            onClick={() => loadDrive(currentFolderId, search)}
            disabled={loading}
            title="Refresh folder contents"
            className="liquid-pill w-7 h-7 rounded-full inline-flex items-center justify-center cursor-pointer"
          >
            {loading ? (
              <span className="text-[10px]">...</span>
            ) : (
              <svg className="w-3.5 h-3.5" viewBox="0 0 24 24" fill="none" stroke="currentColor" strokeWidth="2" strokeLinecap="round" strokeLinejoin="round">
                <path d="M21 12a9 9 0 1 1-9-9c2.52 0 4.93 1 6.74 2.74L21 8" />
                <path d="M21 3v5h-5" />
              </svg>
            )}
          </button>
        </div>
      </div>

      {/* Folder & File Lists */}
      <div
        className={`space-y-4 overflow-y-auto pr-0.5 ${
          compact ? "max-h-72" : "max-h-[460px]"
        }`}
      >
        {/* Folders in Current Location (includes Shared with me shortcut at My Drive root) */}
        {(loading || folders.length > 0 || (currentFolderId === "root" && !search.trim())) && (
          <div className="space-y-2">
            <div className="text-[11px] font-bold uppercase tracking-wider text-[var(--muted-foreground)] px-1">
              {search.trim()
                ? `Matching Folders (${folders.length})`
                : isInSharedArea
                ? `Shared Folders (${folders.length})`
                : `Folders (${folders.length})`}
            </div>
            {loading ? (
              <div className="text-[var(--muted-foreground)] py-2 px-1">Loading Drive folders...</div>
            ) : (
              <div className={`grid gap-3.5 ${compact ? "grid-cols-1 sm:grid-cols-2" : "grid-cols-1 sm:grid-cols-2 lg:grid-cols-4"}`}>
                {currentFolderId === "root" && !search.trim() && (
                  <button
                    onClick={openSharedWithMe}
                    className="liquid-card rounded-3xl p-5 text-left space-y-3 hover:scale-[1.015] transition cursor-pointer"
                  >
                    <div className="flex items-center justify-between">
                      <svg className="w-4 h-4 text-[var(--primary)] shrink-0" viewBox="0 0 24 24" fill="none" stroke="currentColor" strokeWidth="1.7" strokeLinecap="round" strokeLinejoin="round">
                        <path d="M16 21v-2a4 4 0 0 0-4-4H6a4 4 0 0 0-4 4v2" />
                        <circle cx="9" cy="7" r="4" />
                        <path d="M22 21v-2a4 4 0 0 0-3-3.87" />
                        <path d="M16 3.13a4 4 0 0 1 0 7.75" />
                      </svg>
                      <span className="text-[10px] font-mono text-[var(--primary)] font-semibold">Shared</span>
                    </div>
                    <div>
                      <div className="text-xs font-bold text-[var(--foreground)] truncate">
                        Shared with me
                      </div>
                      <div className="text-[11px] text-[var(--muted-foreground)] mt-0.5">
                        Files &amp; folders shared by others →
                      </div>
                    </div>
                  </button>
                )}
                {folders.map((folder) => (
                  <button
                    key={folder.id}
                    onClick={() => openFolder(folder)}
                    className="liquid-card rounded-3xl p-5 text-left space-y-3 hover:scale-[1.015] transition cursor-pointer"
                  >
                    <div className="flex items-center justify-between">
                      {FolderSvg}
                      <span className="text-[10px] font-mono text-[var(--muted-foreground)]">
                        {folder.sharedBy ? "Shared Folder" : "Folder"}
                      </span>
                    </div>
                    <div>
                      <div className="text-xs font-bold text-[var(--foreground)] truncate">
                        {folder.name}
                      </div>
                      <div className="text-[11px] text-[var(--muted-foreground)] truncate mt-0.5">
                        {folder.sharedBy ? `By ${folder.sharedBy} • Open →` : "Click to open →"}
                      </div>
                    </div>
                  </button>
                ))}
              </div>
            )}
          </div>
        )}

        {/* Spreadsheets / Excel Files in Current Location */}
        <div className="space-y-2">
          <div className="text-[11px] font-bold uppercase tracking-wider text-[var(--muted-foreground)] px-1">
            {search.trim()
              ? `Matching Sheets & Excel Files (${files.length})`
              : `Sheets & Excel Files in ${currentFolderName} (${files.length})`}
          </div>
          {loading ? null : files.length === 0 ? (
            <div className="text-[var(--muted-foreground)] py-1.5 px-1">
              {isInSharedArea ? (
                <>No shared spreadsheets found inside {currentFolderName}.</>
              ) : (
                <>
                  No spreadsheets inside {currentFolderName}. Create a <strong>+ Sheet</strong> or <strong>Import</strong> above.
                </>
              )}
            </div>
          ) : (
            <div className={`grid gap-3.5 ${compact ? "grid-cols-1 sm:grid-cols-2" : "grid-cols-1 sm:grid-cols-2 lg:grid-cols-4"}`}>
              {files.map((f) => {
                const modLabel = f.modifiedTime
                  ? new Date(f.modifiedTime).toLocaleDateString(undefined, { month: "short", day: "numeric" })
                  : "";
                return (
                  <button
                    key={f.id}
                    disabled={Boolean(busyMsg)}
                    onClick={() => handleOpenDriveFile(f)}
                    className="liquid-card rounded-3xl p-5 text-left space-y-3 hover:scale-[1.015] transition cursor-pointer disabled:opacity-60"
                  >
                    <div className="flex items-center justify-between gap-2">
                      {SheetSvg}
                      <span className="text-[10px] text-[var(--primary)] font-mono font-semibold shrink-0">
                        {f.isGoogleSheet ? "Google Sheet" : "Excel / CSV"}
                      </span>
                    </div>
                    <div>
                      <div className="text-xs font-bold text-[var(--foreground)] truncate">
                        {f.name}
                      </div>
                      <div className="text-[11px] text-[var(--muted-foreground)] truncate mt-0.5">
                        {f.sharedBy
                          ? `Shared by ${f.sharedBy} • Open →`
                          : modLabel
                          ? `Updated ${modLabel} • Open →`
                          : "Click to open →"}
                      </div>
                      {f.hasSavedReport && (
                        <div className="mt-2 inline-flex items-center gap-1 px-2 py-0.5 rounded-full bg-[var(--success)]/15 text-[var(--success)] text-[10px] font-semibold">
                          ✓ Report saved in folder
                        </div>
                      )}
                    </div>
                  </button>
                );
              })}
            </div>
          )}
        </div>
      </div>
    </div>
  );
}
