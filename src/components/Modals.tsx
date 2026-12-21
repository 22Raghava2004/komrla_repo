"use client";

import React, { useEffect, useState } from "react";
import { DriveExplorer } from "@/components/DriveExplorer";
import type { WorkbookDTO } from "@/types/sheet";

interface NewSheetModalProps {
  open: boolean;
  defaultCount: number;
  isDirty: boolean;
  onClose: () => void;
  onSaveFirstAndCreate: (fileName: string, template: "blank" | "spares" | "stock") => Promise<void>;
  onCreate: (fileName: string, template: "blank" | "spares" | "stock") => Promise<void>;
}

export function NewSheetModal({
  open,
  defaultCount,
  isDirty,
  onClose,
  onSaveFirstAndCreate,
  onCreate,
}: NewSheetModalProps) {
  const [name, setName] = useState("");
  const [template, setTemplate] = useState<"blank" | "spares" | "stock">("blank");

  useEffect(() => {
    if (open) setName(`Factory_Sheet_${defaultCount}.gsheet`);
  }, [open, defaultCount]);

  if (!open) return null;

  return (
    <div className="fixed inset-0 z-50 bg-black/50 flex items-center justify-center p-4">
      <div className="bg-[var(--card)] border border-[var(--border)] rounded-xl max-w-md w-full p-4 space-y-3 shadow-xl text-xs">
        <div className="flex items-center justify-between border-b border-[var(--border)] pb-2">
          <h3 className="font-semibold text-sm">Create New Sheet</h3>
          <button onClick={onClose} className="text-[var(--muted-foreground)] hover:underline cursor-pointer">
            Close
          </button>
        </div>
        <div className="space-y-1">
          <label className="block font-medium text-[var(--muted-foreground)]">File Name</label>
          <input
            type="text"
            value={name}
            onChange={(e) => setName(e.target.value)}
            onKeyDown={(e) => {
              if (e.key === "Enter") onCreate(name, template);
            }}
            className="w-full px-2.5 py-1.5 rounded-lg border border-[var(--border)] bg-[var(--background)] text-xs focus:outline-none focus:border-[var(--primary)]"
          />
        </div>
        <div className="space-y-1">
          <label className="block font-medium text-[var(--muted-foreground)]">Starter Layout</label>
          <select
            value={template}
            onChange={(e) => setTemplate(e.target.value as "blank" | "spares" | "stock")}
            className="w-full px-2.5 py-1.5 rounded-lg border border-[var(--border)] bg-[var(--background)] text-xs"
          >
            <option value="blank">Blank Sheet</option>
            <option value="spares">Spare Parts Tracker (Fixed / Removed / Cost / Production)</option>
            <option value="stock">Monthly Store Stock (Opening / Inward / Used / Closing)</option>
          </select>
        </div>
        {isDirty && (
          <div className="p-2 rounded-lg border border-[var(--border)] bg-[var(--background)] text-[var(--warn)]">
            Current sheet has unsaved changes. Save first or keep it open in your recent list.
          </div>
        )}
        <div className="pt-2 border-t border-[var(--border)] flex items-center justify-end gap-2">
          {isDirty && (
            <button
              onClick={() => onSaveFirstAndCreate(name, template)}
              className="px-3 py-1.5 rounded-lg border border-[var(--border)] font-medium cursor-pointer hover:border-[var(--primary)]"
            >
              Save Current &amp; Create
            </button>
          )}
          <button
            onClick={onClose}
            className="px-3 py-1.5 rounded-lg border border-[var(--border)] text-[var(--muted-foreground)] cursor-pointer"
          >
            Cancel
          </button>
          <button
            onClick={() => onCreate(name, template)}
            className="px-3 py-1.5 rounded-lg bg-[var(--primary)] text-[var(--primary-foreground)] font-medium cursor-pointer hover:opacity-90"
          >
            Create &amp; Open
          </button>
        </div>
      </div>
    </div>
  );
}

interface DriveAndSettingsModalProps {
  open: boolean;
  workbooks: WorkbookDTO[];
  googleOAuthConfigured: boolean;
  googleConnected: boolean;
  googleEmail: string | null;
  hasClientGeminiKey: boolean;
  hasServerGeminiKey: boolean;
  onClose: () => void;
  onSelectWorkbook: (id: string) => void;
  onOpenNewSheet: () => void;
  onWorkbookReady: (wb: WorkbookDTO, location?: { id: string; name: string }[]) => Promise<void>;
  onUploadFile?: (e: React.ChangeEvent<HTMLInputElement>) => Promise<void>;
  onSaveGeminiKey: (key: string | null) => Promise<void>;
}

export function DriveAndSettingsModal({
  open,
  workbooks,
  googleOAuthConfigured,
  googleConnected,
  googleEmail,
  hasClientGeminiKey,
  hasServerGeminiKey,
  onClose,
  onSelectWorkbook,
  onOpenNewSheet,
  onWorkbookReady,
  onUploadFile,
  onSaveGeminiKey,
}: DriveAndSettingsModalProps) {
  const [byokInput, setByokInput] = useState("");
  const [keyStatus, setKeyStatus] = useState("");

  if (!open) return null;

  return (
    <div className="fixed inset-0 z-50 bg-black/50 flex items-center justify-center p-4">
      <div className="bg-[var(--card)] border border-[var(--border)] rounded-xl max-w-2xl w-full p-4 space-y-4 shadow-xl text-xs max-h-[90vh] overflow-y-auto">
        <div className="flex items-center justify-between border-b border-[var(--border)] pb-2">
          <h3 className="font-semibold text-sm">Google Drive Folders &amp; Workspace Settings</h3>
          <button onClick={onClose} className="text-[var(--muted-foreground)] hover:underline cursor-pointer">
            Close
          </button>
        </div>

        {/* Full Drive Folder Explorer (Folders, + New Folder, + New Google Sheet, Import Excel) */}
        <DriveExplorer
          compact
          googleConnected={googleConnected}
          googleOAuthConfigured={googleOAuthConfigured}
          googleEmail={googleEmail}
          onWorkbookReady={async (wb, location) => {
            await onWorkbookReady(wb, location);
            onClose();
          }}
        />

        {/* Workspace Sheets */}
        <div className="space-y-1.5">
          <div className="font-semibold text-[var(--muted-foreground)] uppercase tracking-wide">
            Workspace Spreadsheets
          </div>
          <div className="space-y-1.5 max-h-40 overflow-y-auto">
            {workbooks.map((wb) => (
              <button
                key={wb.id}
                onClick={() => {
                  onSelectWorkbook(wb.id);
                  onClose();
                }}
                className="w-full text-left p-2.5 rounded-lg border border-[var(--border)] bg-[var(--background)] hover:border-[var(--primary)] cursor-pointer flex items-center justify-between"
              >
                <div className="min-w-0">
                  <div className="font-semibold truncate">{wb.fileName}</div>
                  <div className="text-[var(--muted-foreground)] truncate">
                    {wb.tabs.map((t) => t.name).join(" • ")}
                  </div>
                </div>
                <span className="text-[var(--link)] font-medium shrink-0 ml-2">Open</span>
              </button>
            ))}
          </div>
        </div>

        {/* Optional Gemini Key */}
        <details className="p-2.5 rounded-lg border border-[var(--border)] bg-[var(--background)]">
          <summary className="font-semibold cursor-pointer select-none">
            Gemini API Key (Optional)
          </summary>
          <div className="mt-2 space-y-2">
            <p className="text-[var(--muted-foreground)]">
              {hasClientGeminiKey
                ? "Using saved client Gemini API key."
                : hasServerGeminiKey
                ? "Using server GEMINI_API_KEY."
                : "Not set — deterministic report & stock engine runs locally with zero key required."}
            </p>
            <div className="flex gap-2">
              <input
                type="password"
                value={byokInput}
                onChange={(e) => setByokInput(e.target.value)}
                placeholder="Paste AIza... Gemini API key"
                className="flex-1 px-2.5 py-1.5 rounded-lg border border-[var(--border)] bg-[var(--card)] text-xs"
              />
              <button
                onClick={async () => {
                  await onSaveGeminiKey(byokInput.trim() || null);
                  setByokInput("");
                  setKeyStatus("Saved ✓");
                  setTimeout(() => setKeyStatus(""), 2000);
                }}
                className="px-3 py-1.5 rounded-lg bg-[var(--primary)] text-[var(--primary-foreground)] font-medium cursor-pointer"
              >
                Save Key
              </button>
            </div>
            {keyStatus && <span className="text-[var(--ok)] font-medium">{keyStatus}</span>}
          </div>
        </details>

        <div className="pt-2 border-t border-[var(--border)] flex flex-wrap items-center justify-between gap-2">
          {onUploadFile && (
            <label className="px-3 py-1.5 rounded-lg border border-[var(--border)] font-medium cursor-pointer hover:border-[var(--primary)]">
              Import .xlsx / .csv
              <input
                type="file"
                accept=".xlsx,.xls,.csv,.tsv,.txt"
                onChange={async (e) => {
                  await onUploadFile(e);
                  onClose();
                }}
                className="hidden"
              />
            </label>
          )}
          <button
            onClick={() => {
              onClose();
              onOpenNewSheet();
            }}
            className="px-3 py-1.5 rounded-lg border border-[var(--border)] font-medium cursor-pointer hover:border-[var(--primary)] ml-auto"
          >
            + Create Blank Sheet
          </button>
        </div>
      </div>
    </div>
  );
}
