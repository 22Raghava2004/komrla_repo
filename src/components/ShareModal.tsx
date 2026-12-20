"use client";

import React, { useState } from "react";
import type { ShareConfig } from "@/types/sheet";

interface ShareModalProps {
  open: boolean;
  workbookId: string;
  googleFileId: string | null;
  fileName: string;
  config: ShareConfig;
  isOwner?: boolean;
  onClose: () => void;
  onSaveShare: (next: ShareConfig) => Promise<void>;
}

export function ShareModal({
  open,
  workbookId,
  fileName,
  config,
  isOwner = true,
  onClose,
  onSaveShare,
}: ShareModalProps) {
  const [emailInput, setEmailInput] = useState("");
  const [role, setRole] = useState<"editor" | "commenter" | "viewer">("editor");
  const [notify, setNotify] = useState(true);
  const [toast, setToast] = useState("");
  const [draft, setDraft] = useState<ShareConfig>(config);

  React.useEffect(() => {
    if (open) {
      setDraft(config);
      setToast("");
    }
  }, [open, config]);

  if (!open) return null;

  const showToast = (msg: string) => {
    setToast(msg);
    setTimeout(() => setToast(""), 2400);
  };

  const addPerson = () => {
    const email = emailInput.trim();
    if (!email) return;
    const existingIdx = draft.people.findIndex(
      (p) => p.email.toLowerCase() === email.toLowerCase()
    );
    const nextPeople = [...draft.people];
    if (existingIdx >= 0) {
      nextPeople[existingIdx] = { ...nextPeople[existingIdx], role };
    } else {
      nextPeople.push({
        name: email.includes("@") ? email.split("@")[0] : email,
        email,
        role,
      });
    }
    const next = { ...draft, people: nextPeople };
    setDraft(next);
    setEmailInput("");
    showToast(notify ? `Added & notified ${email}` : `Updated access for ${email}`);
  };

  const changeRole = (idx: number, nextRole: string) => {
    const nextPeople = [...draft.people];
    if (nextRole === "remove") nextPeople.splice(idx, 1);
    else nextPeople[idx] = {
      ...nextPeople[idx],
      role: nextRole as "editor" | "commenter" | "viewer",
    };
    setDraft({ ...draft, people: nextPeople });
  };

  const copyLink = () => {
    const origin = typeof window !== "undefined" ? window.location.origin : "";
    const url = `${origin}/?wb=${encodeURIComponent(workbookId)}`;
    navigator.clipboard?.writeText(url).catch(() => {});
    showToast("Link copied ✓");
  };

  const handleDone = async () => {
    if (isOwner) {
      await onSaveShare(draft);
    }
    onClose();
  };

  return (
    <div className="fixed inset-0 z-50 bg-black/50 flex items-center justify-center p-4">
      <div className="bg-[var(--card)] border border-[var(--border)] rounded-2xl max-w-lg w-full p-5 space-y-4 shadow-2xl text-xs">
        <div className="flex items-center justify-between">
          <h3 className="font-semibold text-base truncate pr-3">
            Share &quot;{fileName}&quot;
          </h3>
          <button
            onClick={onClose}
            className="px-2 py-1 rounded-lg text-[var(--muted-foreground)] hover:bg-[var(--background)] cursor-pointer"
          >
            ✕
          </button>
        </div>

        {!isOwner && (
          <div className="px-3 py-2 rounded-lg border border-[var(--border)] bg-[var(--background)] text-[var(--muted-foreground)]">
            View-only sharing settings: only <strong>{draft.owner.email}</strong> can change collaborators or link access.
          </div>
        )}

        {isOwner && (
          <div className="space-y-2">
          <div className="flex flex-wrap items-center gap-2">
            <input
              type="text"
              value={emailInput}
              onChange={(e) => setEmailInput(e.target.value)}
              onKeyDown={(e) => {
                if (e.key === "Enter") addPerson();
              }}
              placeholder="Add people, groups, or factory emails..."
              className="flex-1 min-w-[200px] px-3 py-2 rounded-lg border border-[var(--border)] bg-[var(--background)] text-xs focus:outline-none focus:border-[var(--primary)]"
            />
            <select
              value={role}
              onChange={(e) => setRole(e.target.value as "editor" | "commenter" | "viewer")}
              className="px-2.5 py-2 rounded-lg border border-[var(--border)] bg-[var(--background)] text-xs font-medium"
            >
              <option value="editor">Editor</option>
              <option value="commenter">Commenter</option>
              <option value="viewer">Viewer</option>
            </select>
            <button
              onClick={addPerson}
              className="px-3 py-2 rounded-lg bg-[var(--primary)] text-[var(--primary-foreground)] font-medium cursor-pointer hover:opacity-90"
            >
              Send
            </button>
          </div>
          <div className="flex flex-wrap items-center justify-between gap-2 text-[var(--muted-foreground)]">
            <label className="inline-flex items-center gap-1.5 cursor-pointer">
              <input
                type="checkbox"
                checked={notify}
                onChange={(e) => setNotify(e.target.checked)}
                className="accent-[var(--primary)]"
              />
              <span>Notify people</span>
            </label>
            <div className="flex flex-wrap items-center gap-1">
              <span>Quick add:</span>
              {["manager@komarla.com", "supervisor@komarla.com"].map((em) => (
                <button
                  key={em}
                  onClick={() => setEmailInput(em)}
                  className="px-1.5 py-0.5 rounded border border-[var(--border)] bg-[var(--background)] hover:border-[var(--primary)] cursor-pointer"
                >
                  {em}
                </button>
              ))}
            </div>
          </div>
        </div>
        )}

        <div className="space-y-1.5">
          <div className="font-semibold">People with access</div>
          <div className="max-h-44 overflow-y-auto divide-y divide-[var(--border)] border border-[var(--border)] rounded-xl bg-[var(--background)]/40">
            <div className="px-3 py-2 flex items-center justify-between gap-2">
              <div className="flex items-center gap-2.5 min-w-0">
                <span className="w-7 h-7 rounded-full bg-[var(--primary)] text-[var(--primary-foreground)] flex items-center justify-center font-semibold shrink-0">
                  O
                </span>
                <div className="min-w-0">
                  <div className="font-medium truncate">{draft.owner.name}</div>
                  <div className="text-[var(--muted-foreground)] truncate">{draft.owner.email}</div>
                </div>
              </div>
              <span className="text-[var(--muted-foreground)] font-medium shrink-0">Owner</span>
            </div>

            {draft.people.map((p, idx) => (
              <div key={p.email} className="px-3 py-2 flex items-center justify-between gap-2">
                <div className="flex items-center gap-2.5 min-w-0">
                  <span className="w-7 h-7 rounded-full border border-[var(--border)] bg-[var(--card)] flex items-center justify-center font-semibold shrink-0 uppercase">
                    {(p.email || p.name || "?")[0]}
                  </span>
                  <div className="min-w-0">
                    <div className="font-medium truncate">{p.name}</div>
                    <div className="text-[var(--muted-foreground)] truncate">{p.email}</div>
                  </div>
                </div>
                <select
                  value={p.role}
                  disabled={!isOwner}
                  onChange={(e) => changeRole(idx, e.target.value)}
                  className="px-2 py-1 rounded-md border border-[var(--border)] bg-[var(--card)] text-xs cursor-pointer disabled:opacity-60 disabled:cursor-not-allowed"
                >
                  <option value="editor">Editor</option>
                  <option value="commenter">Commenter</option>
                  <option value="viewer">Viewer</option>
                  <option value="remove">Remove access</option>
                </select>
              </div>
            ))}
          </div>
        </div>

        <div className="space-y-1.5">
          <div className="font-semibold">General access</div>
          <div className="p-3 rounded-xl border border-[var(--border)] bg-[var(--background)] flex items-center gap-2.5">
            <span className="w-8 h-8 rounded-full border border-[var(--border)] bg-[var(--card)] flex items-center justify-center text-sm shrink-0">
              {draft.generalAccess === "anyone" ? "🌐" : "🔒"}
            </span>
            <div className="min-w-0">
              <div className="flex flex-wrap items-center gap-1.5">
                <select
                  value={draft.generalAccess}
                  disabled={!isOwner}
                  onChange={(e) =>
                    setDraft({
                      ...draft,
                      generalAccess: e.target.value as "restricted" | "anyone",
                    })
                  }
                  className="px-2 py-1 rounded-md border border-[var(--border)] bg-[var(--card)] font-medium text-xs cursor-pointer disabled:opacity-60 disabled:cursor-not-allowed"
                >
                  <option value="restricted">Restricted</option>
                  <option value="anyone">Anyone with the link</option>
                </select>
                {draft.generalAccess === "anyone" && (
                  <select
                    value={draft.linkRole}
                    disabled={!isOwner}
                    onChange={(e) =>
                      setDraft({
                        ...draft,
                        linkRole: e.target.value as "viewer" | "commenter" | "editor",
                      })
                    }
                    className="px-2 py-1 rounded-md border border-[var(--border)] bg-[var(--card)] text-xs cursor-pointer disabled:opacity-60 disabled:cursor-not-allowed"
                  >
                    <option value="viewer">Viewer</option>
                    <option value="commenter">Commenter</option>
                    <option value="editor">Editor</option>
                  </select>
                )}
              </div>
              <p className="text-[var(--muted-foreground)] mt-1">
                {draft.generalAccess === "anyone"
                  ? `Anyone on the internet with the link can ${draft.linkRole === "editor" ? "edit" : draft.linkRole === "commenter" ? "comment" : "view"}`
                  : "Only people with access can open with the link"}
              </p>
            </div>
          </div>
        </div>

        <div className="pt-2 border-t border-[var(--border)] flex items-center justify-between gap-2">
          <div className="flex items-center gap-2">
            <button
              onClick={copyLink}
              className="px-3.5 py-1.5 rounded-full border border-[var(--border)] text-[var(--link)] font-medium hover:bg-[var(--background)] cursor-pointer inline-flex items-center gap-1.5"
            >
              🔗 Copy link
            </button>
            <span className="text-[var(--ok)] font-medium">{toast}</span>
          </div>
          <button
            onClick={handleDone}
            className="px-4 py-1.5 rounded-full bg-[var(--primary)] text-[var(--primary-foreground)] font-medium cursor-pointer hover:opacity-90"
          >
            Done
          </button>
        </div>
      </div>
    </div>
  );
}
