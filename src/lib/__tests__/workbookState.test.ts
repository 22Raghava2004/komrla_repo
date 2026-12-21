import { describe, expect, it } from "vitest";
import {
  hasStudioReportContent,
  mergeWorkbookUpdate,
  mergeWorkbooksRefresh,
  preserveWorkbookActiveTab,
} from "../workbookState";
import type { WorkbookDTO } from "../../types/sheet";

function makeWorkbook(activeTabId: string | null, tabIds = ["tab1", "tab2", "tab3"]): WorkbookDTO {
  return {
    id: "wb1",
    ownerEmail: "owner@komarla.com",
    fileName: "Operations.xlsx",
    googleFileId: "gfile_1",
    activeTabId,
    currentUserRole: "owner",
    lastSavedAt: "2026-12-21T00:00:00.000Z",
    shareConfig: {
      owner: { name: "Owner", email: "owner@komarla.com" },
      people: [],
      generalAccess: "restricted",
      linkRole: "viewer",
    },
    tabs: tabIds.map((id, idx) => ({
      id,
      workbookId: "wb1",
      name: `Sheet ${idx + 1}`,
      orderIndex: idx,
      mode: "generic",
      anchorDateCol: null,
      columns: [],
      rows: [],
      operations: [],
      suggestions: [],
      styles: { cellStyles: {}, colHeaderStyles: {} },
    })),
  };
}

describe("Workbook activeTabId preservation across auto-sync & refresh", () => {
  it("keeps the user's selected 3rd sheet tab when background sync returns stale tab 1", () => {
    const clientState = [makeWorkbook("tab3")];
    const staleSyncPayload = makeWorkbook("tab1");
    const preferredTabsByWb = { wb1: "tab3" };

    const next = mergeWorkbookUpdate(clientState, staleSyncPayload, preferredTabsByWb);
    expect(next[0].activeTabId).toBe("tab3");
  });

  it("keeps currently active tab from existing state even without a ref entry (e.g. viewer mode)", () => {
    const clientState = [makeWorkbook("tab3")];
    const staleSyncPayload = makeWorkbook("tab1");

    const next = mergeWorkbookUpdate(clientState, staleSyncPayload, {});
    expect(next[0].activeTabId).toBe("tab3");
  });

  it("falls back cleanly to server activeTabId or first tab if the preferred tab was deleted remotely", () => {
    const syncedWithoutTab3 = makeWorkbook("tab1", ["tab1", "tab2"]);
    const preserved = preserveWorkbookActiveTab(syncedWithoutTab3, "tab3");
    expect(preserved.activeTabId).toBe("tab1");

    const syncedNoActive = makeWorkbook(null, ["tab1", "tab2"]);
    expect(preserveWorkbookActiveTab(syncedNoActive, "tab999").activeTabId).toBe("tab1");
  });

  it("preserves activeTabId across refreshAll calls", () => {
    const clientState = [makeWorkbook("tab3")];
    const refreshedServerList = [makeWorkbook("tab1")];

    const next = mergeWorkbooksRefresh(clientState, refreshedServerList, { wb1: "tab3" });
    expect(next[0].activeTabId).toBe("tab3");
  });

  it("preserves local unpushed tab rows across background sync for pendingTabIds", () => {
    const localWb = makeWorkbook("tab2");
    localWb.tabs[1].rows = [{ vendor: "RK MILL" }];
    const remoteSyncWb = makeWorkbook("tab1");
    remoteSyncWb.tabs[1].rows = [{ vendor: "rk mill" }];
    remoteSyncWb.tabs[0].rows = [{ vendor: "UPDATED REMOTE" }];

    const pending = new Set(["tab2"]);
    const next = mergeWorkbookUpdate([localWb], remoteSyncWb, { wb1: "tab2" }, pending);

    expect(next[0].activeTabId).toBe("tab2");
    expect(next[0].tabs[1].rows).toEqual([{ vendor: "RK MILL" }]);
    expect(next[0].tabs[0].rows).toEqual([{ vendor: "UPDATED REMOTE" }]);
  });

  it("detects whether a StudioReportState has persisted report content", () => {
    expect(hasStudioReportContent(undefined)).toBe(false);
    expect(
      hasStudioReportContent({ dropCards: [], markedHighlight: null, markedCols: [] })
    ).toBe(false);
    expect(
      hasStudioReportContent({
        dropCards: [],
        markedHighlight: null,
        markedCols: ["costGst"],
      })
    ).toBe(true);
  });
});
