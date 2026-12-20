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
}

interface DriveExplorerProps {
  googleConnected: boolean;
  googleOAuthConfigured: boolean;
  googleEmail: string | null;
  onWorkbookReady: (wb: WorkbookDTO) => void;
  compact?: boolean;
}

export function DriveExplorer({
  googleConnected,
  googleOAuthConfigured,
  googleEmail,
  onWorkbookReady,
  compact = false,
}: DriveExplorerProps) {
  const [folders, setFolders] = useState<DriveFolderItem[]>([]);
  const [files, setFiles] = useState<DriveFileItem[]>([]);
  const [breadcrumb, setBreadcrumb] = useState<{ id: string; name: string }[]>([
    { id: "root", name: "My Drive" },
  ]);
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
          parentId: currentFolderId,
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
          folderId: currentFolderId,
          template: newSheetTemplate,
        }),
      });
      const data = await res.json();
      if (!res.ok) throw new Error(data.error || "Failed to create sheet");
      setNewSheetName("");
      setShowNewSheet(false);
      if (data.workbook) onWorkbookReady(data.workbook);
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
          folderId: currentFolderId,
          tabs,
        }),
      });
      const data = await res.json();
      if (!res.ok) throw new Error(data.error || "Excel import to Drive failed");
      if (data.workbook) onWorkbookReady(data.workbook);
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
      if (data.workbook) onWorkbookReady(data.workbook);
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
      if (data.workbook) onWorkbookReady(data.workbook);
    } catch (err) {
      setErrMsg(err instanceof Error ? err.message : "Failed to connect Google Sheet URL");
    } finally {
      setBusyMsg("");
    }
  };

  if (!googleConnected) {
    return (
      <div className="p-4 rounded-xl border border-[var(--border)] bg-[var(--background)] flex flex-wrap items-center justify-between gap-3 text-xs">
        <div>
          <div className="font-semibold text-sm">Connect Google Drive</div>
          <p className="text-[var(--muted-foreground)]">
            {googleOAuthConfigured
              ? "Sign in with Google to view your Drive folders, create folders/sheets, and import Excel files into any folder."
              : "Add GOOGLE_CLIENT_ID & GOOGLE_CLIENT_SECRET in .env to browse and sync live Google Drive folders."}
          </p>
        </div>
        {googleOAuthConfigured && (
          <a
            href="/api/auth/google"
            className="px-4 py-2 rounded-lg bg-[var(--primary)] text-[var(--primary-foreground)] font-semibold whitespace-nowrap"
          >
            Sign in with Google
          </a>
        )}
      </div>
    );
  }

  return (
    <div className="space-y-3 text-xs">
      {/* Direct Google Sheet URL Paste */}
      <div className="flex flex-wrap items-center gap-2">
        <input
          type="url"
          value={sheetUrlInput}
          onChange={(e) => setSheetUrlInput(e.target.value)}
          onKeyDown={(e) => {
            if (e.key === "Enter") handleConnectSheetUrl();
          }}
          placeholder="Paste Google Sheet URL (https://docs.google.com/spreadsheets/d/...)"
          className="flex-1 min-w-[220px] bg-[var(--background)] border border-[var(--border)] rounded-lg px-2.5 py-1.5 text-xs focus:outline-none focus:border-[var(--primary)]"
        />
        <button
          onClick={handleConnectSheetUrl}
          disabled={Boolean(busyMsg)}
          className="px-3 py-1.5 rounded-lg border border-[var(--border)] bg-[var(--card)] font-medium hover:border-[var(--primary)] cursor-pointer disabled:opacity-60"
        >
          Link URL
        </button>
      </div>

      {/* Breadcrumbs + Search + Refresh */}
      <div className="flex flex-wrap items-center justify-between gap-2">
        <div className="flex flex-wrap items-center gap-1 min-w-0">
          {breadcrumb.map((b, i) => (
            <React.Fragment key={b.id}>
              {i > 0 && <span className="text-[var(--muted-foreground)]">/</span>}
              <button
                onClick={() => {
                  setBreadcrumb((prev) => prev.slice(0, i + 1));
                  setSearch("");
                }}
                className={`px-2 py-1 rounded-md cursor-pointer ${
                  b.id === currentFolderId && !search.trim()
                    ? "bg-[var(--primary)]/15 text-[var(--primary)] font-semibold"
                    : "hover:bg-[var(--background)] text-[var(--muted-foreground)]"
                }`}
              >
                {i === 0 ? "📁 My Drive" : b.name}
              </button>
            </React.Fragment>
          ))}
        </div>

        <div className="flex items-center gap-1.5">
          <input
            type="text"
            value={search}
            onChange={(e) => setSearch(e.target.value)}
            placeholder="Search all Drive..."
            className="bg-[var(--background)] border border-[var(--border)] rounded-lg px-2.5 py-1 text-xs w-44 focus:outline-none focus:border-[var(--primary)]"
          />
          <button
            onClick={() => loadDrive(currentFolderId, search)}
            disabled={loading}
            title="Refresh folder contents"
            className="px-2.5 py-1 rounded-lg border border-[var(--border)] hover:border-[var(--primary)] cursor-pointer"
          >
            {loading ? "..." : "↻"}
          </button>
        </div>
      </div>

      {/* Action Strip for Current Folder */}
      <div className="p-2.5 rounded-xl border border-[var(--border)] bg-[var(--background)] flex flex-wrap items-center justify-between gap-2">
        <div className="text-[var(--muted-foreground)] truncate">
          Folder: <strong className="text-[var(--foreground)]">{currentFolderName}</strong>{" "}
          {googleEmail && <span className="opacity-75">({googleEmail})</span>}
        </div>
        <div className="flex flex-wrap items-center gap-1.5">
          <button
            onClick={() => {
              setShowNewFolder((v) => !v);
              setShowNewSheet(false);
            }}
            className="px-2.5 py-1.5 rounded-lg border border-[var(--border)] bg-[var(--card)] font-medium hover:border-[var(--primary)] cursor-pointer"
          >
            + New Folder
          </button>
          <button
            onClick={() => {
              setShowNewSheet((v) => !v);
              setShowNewFolder(false);
              if (!newSheetName) setNewSheetName(`Factory_Sheet_${files.length + 1}`);
            }}
            className="px-2.5 py-1.5 rounded-lg bg-[var(--primary)] text-[var(--primary-foreground)] font-medium hover:opacity-90 cursor-pointer"
          >
            + New Google Sheet
          </button>
          <label className="px-2.5 py-1.5 rounded-lg border border-dashed border-[var(--primary)] text-[var(--primary)] bg-[var(--card)] font-medium hover:bg-[var(--primary)]/10 cursor-pointer">
            ⬆ Import Excel to Folder
            <input
              type="file"
              accept=".xlsx,.xls,.csv,.tsv,.txt"
              onChange={handleImportExcelToFolder}
              className="hidden"
            />
          </label>
        </div>
      </div>

      {/* Inline New Folder Creator */}
      {showNewFolder && (
        <div className="p-2.5 rounded-xl border border-[var(--primary)] bg-[var(--background)] flex flex-wrap items-center gap-2">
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
            className="flex-1 min-w-[180px] bg-[var(--card)] border border-[var(--border)] rounded-lg px-2.5 py-1.5 focus:outline-none focus:border-[var(--primary)]"
          />
          <button
            onClick={handleCreateFolder}
            className="px-3 py-1.5 rounded-lg bg-[var(--primary)] text-[var(--primary-foreground)] font-semibold cursor-pointer"
          >
            Create Folder
          </button>
          <button
            onClick={() => setShowNewFolder(false)}
            className="px-2.5 py-1.5 rounded-lg border border-[var(--border)] text-[var(--muted-foreground)] cursor-pointer"
          >
            Cancel
          </button>
        </div>
      )}

      {/* Inline New Sheet Creator */}
      {showNewSheet && (
        <div className="p-2.5 rounded-xl border border-[var(--primary)] bg-[var(--background)] flex flex-wrap items-center gap-2">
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
            className="flex-1 min-w-[160px] bg-[var(--card)] border border-[var(--border)] rounded-lg px-2.5 py-1.5 focus:outline-none focus:border-[var(--primary)]"
          />
          <select
            value={newSheetTemplate}
            onChange={(e) =>
              setNewSheetTemplate(e.target.value as "blank" | "spares" | "stock")
            }
            className="bg-[var(--card)] border border-[var(--border)] rounded-lg px-2 py-1.5"
          >
            <option value="blank">Blank Sheet</option>
            <option value="spares">Spare Parts Log</option>
            <option value="stock">Monthly Store Stock</option>
          </select>
          <button
            onClick={handleCreateSheetInFolder}
            className="px-3 py-1.5 rounded-lg bg-[var(--primary)] text-[var(--primary-foreground)] font-semibold cursor-pointer"
          >
            Create &amp; Open
          </button>
          <button
            onClick={() => setShowNewSheet(false)}
            className="px-2.5 py-1.5 rounded-lg border border-[var(--border)] text-[var(--muted-foreground)] cursor-pointer"
          >
            Cancel
          </button>
        </div>
      )}

      {busyMsg && (
        <div className="p-2 rounded-lg border border-[var(--primary)]/40 bg-[var(--primary)]/10 text-[var(--primary)] font-medium">
          {busyMsg}
        </div>
      )}
      {errMsg && (
        <div className="p-2 rounded-lg border border-[var(--error)]/40 bg-[var(--error)]/10 text-[var(--error)] font-medium">
          {errMsg}
        </div>
      )}

      {/* Folder & File Lists */}
      <div
        className={`space-y-3 overflow-y-auto pr-0.5 ${
          compact ? "max-h-72" : "max-h-[420px]"
        }`}
      >
        {/* Folders in Current Location */}
        <div className="space-y-1.5">
          <div className="text-[11px] font-semibold uppercase tracking-wide text-[var(--muted-foreground)]">
            {search.trim()
              ? `Matching Folders (${folders.length})`
              : `Folders in ${currentFolderName} (${folders.length})`}
          </div>
          {loading ? (
            <div className="text-[var(--muted-foreground)] py-2">Loading Drive folders...</div>
          ) : folders.length === 0 ? (
            <div className="text-[var(--muted-foreground)] py-1.5">
              No subfolders here. Click <strong>+ New Folder</strong> above to create one.
            </div>
          ) : (
            <div className="grid grid-cols-1 sm:grid-cols-2 gap-1.5">
              {folders.map((folder) => (
                <button
                  key={folder.id}
                  onClick={() => openFolder(folder)}
                  className="text-left p-2.5 rounded-lg border border-[var(--border)] bg-[var(--card)] hover:border-[var(--primary)] flex items-center justify-between gap-2 cursor-pointer"
                >
                  <div className="min-w-0 font-semibold truncate">📁 {folder.name}</div>
                  <span className="text-[var(--link)] font-medium shrink-0">Open →</span>
                </button>
              ))}
            </div>
          )}
        </div>

        {/* Spreadsheets / Excel Files in Current Location */}
        <div className="space-y-1.5">
          <div className="text-[11px] font-semibold uppercase tracking-wide text-[var(--muted-foreground)]">
            {search.trim()
              ? `Matching Sheets & Excel Files (${files.length})`
              : `Sheets & Excel Files in ${currentFolderName} (${files.length})`}
          </div>
          {loading ? null : files.length === 0 ? (
            <div className="text-[var(--muted-foreground)] py-1.5">
              No spreadsheets inside {currentFolderName}. Create a <strong>+ New Google Sheet</strong> or{" "}
              <strong>⬆ Import Excel to Folder</strong> above.
            </div>
          ) : (
            <div className="space-y-1.5">
              {files.map((f) => (
                <button
                  key={f.id}
                  disabled={Boolean(busyMsg)}
                  onClick={() => handleOpenDriveFile(f)}
                  className="w-full text-left p-2.5 rounded-lg border border-[var(--border)] bg-[var(--card)] hover:border-[var(--primary)] flex items-center justify-between gap-2 cursor-pointer disabled:opacity-60"
                >
                  <div className="min-w-0 flex items-center gap-2">
                    <span>{f.isGoogleSheet ? "📄" : "📊"}</span>
                    <span className="font-medium truncate">{f.name}</span>
                    {!f.isGoogleSheet && (
                      <span className="px-1.5 py-0.5 rounded bg-[var(--background)] border border-[var(--border)] text-[10px] text-[var(--muted-foreground)]">
                        Excel/CSV
                      </span>
                    )}
                  </div>
                  <span className="text-[var(--link)] font-semibold shrink-0">
                    Open in Studio →
                  </span>
                </button>
              ))}
            </div>
          )}
        </div>
      </div>
    </div>
  );
}
