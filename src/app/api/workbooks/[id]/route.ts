import { NextResponse } from "next/server";
import { canEditRole, getSessionUser, resolveWorkbookRole } from "@/lib/auth";
import {
  addTabToGoogleSheet,
  deleteTabFromGoogleSheet,
  pushTabToGoogleSheet,
  syncShareToGoogleDrive,
  upsertDriveReportSidecar,
} from "@/lib/googleSheets";
import { hasStudioReportContent } from "@/lib/workbookState";
import { prisma } from "@/lib/prisma";
import {
  getAuthorizedWorkbook,
  listAuditEntries,
  mapWorkbookToDTO,
  recordAudit,
} from "@/lib/workbookRepo";
import type {
  ChartSuggestion,
  ColumnDef,
  ShareConfig,
  SheetRow,
  SheetStyles,
  StudioReportState,
} from "@/types/sheet";

function parseShareConfig(raw: string): ShareConfig {
  try {
    return JSON.parse(raw) as ShareConfig;
  } catch {
    return {
      generalAccess: "restricted",
      linkRole: "viewer",
      owner: { name: "Owner", email: "" },
      people: [],
    };
  }
}

export async function GET(
  req: Request,
  context: { params: Promise<{ id: string }> }
) {
  const { id } = await context.params;
  const user = await getSessionUser();
  const viaShareLink = new URL(req.url).searchParams.get("share") === "1";

  const authz = await getAuthorizedWorkbook({
    id,
    userEmail: user?.email,
    viaShareLink,
  });

  if (!authz) {
    const exists = await prisma.workbook.findUnique({
      where: { id },
      select: { id: true },
    });
    if (!exists) {
      return NextResponse.json({ error: "Workbook not found" }, { status: 404 });
    }
    return NextResponse.json(
      { error: "Access denied. Ask the owner to share this sheet with your email." },
      { status: 403 }
    );
  }

  const audits = await listAuditEntries(id);
  return NextResponse.json({ workbook: authz.workbook, audits });
}

export async function PATCH(
  req: Request,
  context: { params: Promise<{ id: string }> }
) {
  const { id } = await context.params;
  const user = await getSessionUser();
  const wb = await prisma.workbook.findUnique({
    where: { id },
    include: { tabs: true },
  });
  if (!wb) {
    return NextResponse.json({ error: "Workbook not found" }, { status: 404 });
  }

  const body = (await req.json()) as {
    action:
      | "save_workbook"
      | "save_tab_report"
      | "push_tab_to_google"
      | "rename_workbook"
      | "update_share"
      | "add_tab"
      | "delete_tab"
      | "stage_delete_tab"
      | "restore_tab"
      | "update_looker_url"
      | "set_active_tab";
    viaShareLink?: boolean;
    fileName?: string;
    activeTabId?: string;
    lookerStudioUrl?: string;
    pushActiveTab?: boolean;
    shareConfig?: ShareConfig;
    tabId?: string;
    tabName?: string;
    mode?: string;
    anchorDateCol?: string | null;
    operations?: string[];
    auditSummary?: string;
    auditSource?: string;
    columns?: ColumnDef[];
    rows?: SheetRow[];
    studioReport?: StudioReportState;
    tabs?: {
      id: string;
      name: string;
      mode: string;
      anchorDateCol: string | null;
      columns: ColumnDef[];
      rows: SheetRow[];
      operations: string[];
      suggestions: ChartSuggestion[];
      styles: SheetStyles;
    }[];
  };

  const viaShareLink =
    new URL(req.url).searchParams.get("share") === "1" || Boolean(body.viaShareLink);
  const role = resolveWorkbookRole({
    ownerEmail: wb.ownerEmail,
    shareConfig: parseShareConfig(wb.shareConfig),
    userEmail: user?.email,
    viaShareLink,
  });

  if (!role) {
    return NextResponse.json(
      { error: "Access denied. You do not have permission to access this workbook." },
      { status: 403 }
    );
  }

  if (body.action === "update_share") {
    if (role !== "owner") {
      return NextResponse.json(
        { error: "Only the workbook owner can update sharing permissions." },
        { status: 403 }
      );
    }
  } else if (body.action === "set_active_tab") {
    if (!canEditRole(role)) {
      const audits = await listAuditEntries(id);
      return NextResponse.json({ workbook: mapWorkbookToDTO(wb, role), audits });
    }
  } else if (!canEditRole(role)) {
    return NextResponse.json(
      { error: "Read-only access: viewers and commenters cannot modify this workbook." },
      { status: 403 }
    );
  }

  const actor = user?.email || "Shared Link";
  let syncError: string | null = null;

  if (body.action === "rename_workbook" && body.fileName?.trim()) {
    const nextName = body.fileName.trim();
    await prisma.workbook.update({
      where: { id },
      data: { fileName: nextName, lastSavedAt: new Date() },
    });
    await recordAudit({
      workbookId: id,
      sheetName: "Workbook",
      actor,
      source: "grid",
      summary: `Renamed file from "${wb.fileName}" to "${nextName}"`,
    });
  } else if (body.action === "update_share" && body.shareConfig) {
    await prisma.workbook.update({
      where: { id },
      data: { shareConfig: JSON.stringify(body.shareConfig), lastSavedAt: new Date() },
    });
    if (wb.googleFileId && user?.id) {
      await syncShareToGoogleDrive(user.id, wb.googleFileId, body.shareConfig).catch(() => null);
    }
    await recordAudit({
      workbookId: id,
      sheetName: "Permissions",
      actor,
      source: "grid",
      summary: `Updated sharing (${body.shareConfig.generalAccess}, ${body.shareConfig.people.length} collaborator(s))`,
    });
  } else if (body.action === "set_active_tab" && body.activeTabId) {
    await prisma.workbook.update({
      where: { id },
      data: { activeTabId: body.activeTabId },
    });
  } else if (body.action === "add_tab") {
    const nextOrder = wb.tabs.length;
    const desiredName = body.tabName?.trim() || `Sheet ${nextOrder + 1}`;
    const cols: ColumnDef[] =
      Array.isArray(body.columns) && body.columns.length > 0
        ? body.columns
        : [1, 2, 3, 4, 5].map((n) => ({
            key: `c${n}`,
            label: `Col ${n}`,
            type: "char",
            width: 115,
          }));
    const visCols = cols.filter((c) => !c.virtual);
    const blankRow: SheetRow = Object.fromEntries(visCols.map((c) => [c.key, ""]));
    const rows: SheetRow[] =
      Array.isArray(body.rows) && body.rows.length > 0
        ? body.rows
        : [{ ...blankRow }, { ...blankRow }];
    const operations = Array.isArray(body.operations) ? body.operations : [];
    const styles: SheetStyles = {
      cellStyles: {},
      colHeaderStyles: {},
      ...(body.studioReport ? { studioReport: body.studioReport } : {}),
    };

    let finalTabName = desiredName;
    if (wb.googleFileId) {
      let driveUserId =
        user && (user.googleAccessToken || user.googleRefreshToken) ? user.id : null;
      if (!driveUserId) {
        const ownerUser = await prisma.user.findUnique({
          where: { email: wb.ownerEmail },
          select: { id: true, googleAccessToken: true, googleRefreshToken: true },
        });
        if (ownerUser && (ownerUser.googleAccessToken || ownerUser.googleRefreshToken)) {
          driveUserId = ownerUser.id;
        }
      }
      if (driveUserId) {
        try {
          const added = await addTabToGoogleSheet({
            userId: driveUserId,
            spreadsheetId: wb.googleFileId,
            tabName: desiredName,
            columns: cols,
            rows,
          });
          finalTabName = added.finalTitle;
        } catch (err) {
          syncError =
            err instanceof Error
              ? err.message
              : "Created tab locally, but could not add it to Google Sheets.";
        }
      }
    }

    const newTab = await prisma.sheetTab.create({
      data: {
        workbookId: id,
        name: finalTabName,
        orderIndex: nextOrder,
        mode: body.mode || "generic",
        anchorDateCol: body.anchorDateCol ?? null,
        columnsJson: JSON.stringify(cols),
        rowsJson: JSON.stringify(rows),
        operationsJson: JSON.stringify(operations),
        suggestionsJson: "[]",
        stylesJson: JSON.stringify(styles),
      },
    });
    await prisma.workbook.update({
      where: { id },
      data: { activeTabId: newTab.id, lastSavedAt: new Date() },
    });
    await recordAudit({
      workbookId: id,
      sheetName: newTab.name,
      actor,
      source: "grid",
      summary: `Added new tab "${newTab.name}"`,
    });
  } else if (body.action === "stage_delete_tab" && body.tabId) {
    const visibleTabs = wb.tabs.filter((t) => {
      try {
        return !(JSON.parse(t.stylesJson || "{}") as SheetStyles).pendingDelete;
      } catch {
        return true;
      }
    });
    const target = wb.tabs.find((t) => t.id === body.tabId);
    if (target && visibleTabs.length > 1) {
      let existingStyles: SheetStyles = { cellStyles: {}, colHeaderStyles: {} };
      try {
        existingStyles = JSON.parse(target.stylesJson || "{}") as SheetStyles;
      } catch {
        existingStyles = { cellStyles: {}, colHeaderStyles: {} };
      }
      await prisma.sheetTab.update({
        where: { id: target.id },
        data: {
          stylesJson: JSON.stringify({ ...existingStyles, pendingDelete: true }),
        },
      });
      const remaining = visibleTabs.filter((t) => t.id !== target.id);
      if (wb.activeTabId === target.id && remaining[0]) {
        await prisma.workbook.update({
          where: { id },
          data: { activeTabId: remaining[0].id, lastSavedAt: new Date() },
        });
      }
      await recordAudit({
        workbookId: id,
        sheetName: target.name,
        actor,
        source: "grid",
        summary: `Staged tab "${target.name}" for delete in website`,
      });
    }
  } else if (body.action === "restore_tab" && body.tabId) {
    const target = wb.tabs.find((t) => t.id === body.tabId);
    if (target) {
      let existingStyles: SheetStyles = { cellStyles: {}, colHeaderStyles: {} };
      try {
        existingStyles = JSON.parse(target.stylesJson || "{}") as SheetStyles;
      } catch {
        existingStyles = { cellStyles: {}, colHeaderStyles: {} };
      }
      await prisma.sheetTab.update({
        where: { id: target.id },
        data: {
          stylesJson: JSON.stringify({ ...existingStyles, pendingDelete: false }),
        },
      });
      await prisma.workbook.update({
        where: { id },
        data: { activeTabId: target.id, lastSavedAt: new Date() },
      });
      await recordAudit({
        workbookId: id,
        sheetName: target.name,
        actor,
        source: "grid",
        summary: `Restored tab "${target.name}"`,
      });
    }
  } else if (body.action === "update_looker_url") {
    const curShare = parseShareConfig(wb.shareConfig);
    const nextUrl = (body.lookerStudioUrl || "").trim();
    const nextShare: ShareConfig = { ...curShare };
    if (nextUrl) nextShare.lookerStudioUrl = nextUrl;
    else delete nextShare.lookerStudioUrl;

    await prisma.workbook.update({
      where: { id },
      data: { shareConfig: JSON.stringify(nextShare), lastSavedAt: new Date() },
    });

    if (wb.googleFileId) {
      let driveUserId =
        user && (user.googleAccessToken || user.googleRefreshToken) ? user.id : null;
      if (!driveUserId) {
        const ownerUser = await prisma.user.findUnique({
          where: { email: wb.ownerEmail },
          select: { id: true, googleAccessToken: true, googleRefreshToken: true },
        });
        if (ownerUser && (ownerUser.googleAccessToken || ownerUser.googleRefreshToken)) {
          driveUserId = ownerUser.id;
        }
      }
      if (driveUserId) {
        const tabsByName: Record<string, StudioReportState> = {};
        for (const t of wb.tabs) {
          try {
            const st = JSON.parse(t.stylesJson || "{}") as SheetStyles;
            if (st.studioReport && hasStudioReportContent(st.studioReport)) {
              tabsByName[t.name] = st.studioReport;
            }
          } catch {
            // Skip malformed tab styles
          }
        }
        await upsertDriveReportSidecar({
          userId: driveUserId,
          sourceFileId: wb.googleFileId,
          fileName: wb.fileName,
          sidecar: {
            version: 1,
            sourceFileId: wb.googleFileId,
            fileName: wb.fileName,
            lookerStudioUrl: nextUrl || undefined,
            updatedAt: new Date().toISOString(),
            tabsByName,
          },
        }).catch(() => null);
      }
    }
    await recordAudit({
      workbookId: id,
      sheetName: "Looker Studio",
      actor,
      source: "grid",
      summary: nextUrl ? "Updated Looker Studio report link" : "Reset Looker Studio link to auto-connect",
    });
  } else if (body.action === "delete_tab" && body.tabId) {
    if (wb.tabs.length > 1) {
      const target = wb.tabs.find((t) => t.id === body.tabId);
      await prisma.sheetTab.delete({ where: { id: body.tabId } });
      const remaining = wb.tabs.filter((t) => t.id !== body.tabId);
      if (wb.activeTabId === body.tabId && remaining[0]) {
        await prisma.workbook.update({
          where: { id },
          data: { activeTabId: remaining[0].id, lastSavedAt: new Date() },
        });
      }
      if (target) {
        await recordAudit({
          workbookId: id,
          sheetName: target.name,
          actor,
          source: "grid",
          summary: `Deleted tab "${target.name}"`,
        });
      }
    }
  } else if (body.action === "save_workbook") {
    if (Array.isArray(body.tabs)) {
      for (const tab of body.tabs) {
        await prisma.sheetTab.update({
          where: { id: tab.id },
          data: {
            name: tab.name,
            mode: tab.mode,
            anchorDateCol: tab.anchorDateCol,
            columnsJson: JSON.stringify(tab.columns),
            rowsJson: JSON.stringify(tab.rows),
            operationsJson: JSON.stringify(tab.operations),
            suggestionsJson: JSON.stringify(tab.suggestions),
            stylesJson: JSON.stringify(tab.styles),
          },
        });
      }
    }
    await prisma.workbook.update({
      where: { id },
      data: {
        ...(body.fileName ? { fileName: body.fileName } : {}),
        ...(body.activeTabId ? { activeTabId: body.activeTabId } : {}),
        ...(body.shareConfig && role === "owner"
          ? { shareConfig: JSON.stringify(body.shareConfig) }
          : {}),
        lastSavedAt: new Date(),
      },
    });
    if (body.auditSummary) {
      await recordAudit({
        workbookId: id,
        sheetName: body.tabs?.[0]?.name || "Sheet",
        actor,
        source: body.auditSource || "grid",
        summary: body.auditSummary,
      });
    }
  } else if (body.action === "push_tab_to_google") {
    const pendingDeleteTabs = wb.tabs.filter((t) => {
      try {
        return Boolean((JSON.parse(t.stylesJson || "{}") as SheetStyles).pendingDelete);
      } catch {
        return false;
      }
    });

    if (!wb.googleFileId) {
      // For local/CSV workbooks without Drive linkage, commit pending deletes in DB cleanly
      if (pendingDeleteTabs.length > 0) {
        for (const dt of pendingDeleteTabs) {
          await prisma.sheetTab.delete({ where: { id: dt.id } }).catch(() => null);
        }
        await prisma.workbook.update({
          where: { id },
          data: { lastSavedAt: new Date() },
        });
        const refreshedLocal = await prisma.workbook.findUnique({
          where: { id },
          include: { tabs: { orderBy: { orderIndex: "asc" } } },
        });
        const audits = await listAuditEntries(id);
        return NextResponse.json({
          workbook: refreshedLocal ? mapWorkbookToDTO(refreshedLocal, role) : null,
          audits,
        });
      }
      return NextResponse.json(
        { error: "This workbook is not linked to Google Sheets." },
        { status: 400 }
      );
    }

    const targetTab =
      wb.tabs.find((t) => t.id === (body.tabId || wb.activeTabId)) || wb.tabs[0];
    if (!targetTab) {
      return NextResponse.json({ error: "Target sheet tab not found." }, { status: 404 });
    }
    let driveUserId =
      user && (user.googleAccessToken || user.googleRefreshToken) ? user.id : null;
    if (!driveUserId) {
      const ownerUser = await prisma.user.findUnique({
        where: { email: wb.ownerEmail },
        select: { id: true, googleAccessToken: true, googleRefreshToken: true },
      });
      if (ownerUser && (ownerUser.googleAccessToken || ownerUser.googleRefreshToken)) {
        driveUserId = ownerUser.id;
      }
    }
    if (!driveUserId) {
      return NextResponse.json(
        { error: "Google account is not connected to push changes." },
        { status: 400 }
      );
    }

    let targetIsPendingDelete = false;
    try {
      targetIsPendingDelete = Boolean(
        (JSON.parse(targetTab.stylesJson || "{}") as SheetStyles).pendingDelete
      );
    } catch {
      targetIsPendingDelete = false;
    }

    if (body.pushActiveTab !== false && !targetIsPendingDelete) {
      const colsToPush: ColumnDef[] = Array.isArray(body.columns)
        ? body.columns
        : (JSON.parse(targetTab.columnsJson) as ColumnDef[]);
      const rowsToPush: SheetRow[] = Array.isArray(body.rows)
        ? body.rows
        : (JSON.parse(targetTab.rowsJson) as SheetRow[]);

      try {
        const pushRes = await pushTabToGoogleSheet({
          userId: driveUserId,
          spreadsheetId: wb.googleFileId,
          sheetName: targetTab.name,
          columns: colsToPush,
          rows: rowsToPush,
        });
        if (!pushRes.synced) {
          return NextResponse.json(
            { error: pushRes.reason || "Could not push changes to Google Sheets." },
            { status: 400 }
          );
        }
      } catch (err) {
        return NextResponse.json(
          {
            error:
              err instanceof Error
                ? err.message
                : "Failed to write changes to Google Sheets.",
          },
          { status: 400 }
        );
      }
    }

    const deletedTabNames: string[] = [];
    for (const dt of pendingDeleteTabs) {
      try {
        await deleteTabFromGoogleSheet({
          userId: driveUserId,
          spreadsheetId: wb.googleFileId,
          tabName: dt.name,
        });
        await prisma.sheetTab.delete({ where: { id: dt.id } }).catch(() => null);
        deletedTabNames.push(dt.name);
      } catch (err) {
        return NextResponse.json(
          {
            error:
              err instanceof Error
                ? err.message
                : `Failed to delete tab "${dt.name}" from Google Sheets.`,
          },
          { status: 400 }
        );
      }
    }

    await prisma.workbook.update({
      where: { id },
      data: { lastSavedAt: new Date() },
    });
    await recordAudit({
      workbookId: id,
      sheetName: deletedTabNames.length ? deletedTabNames.join(", ") : targetTab.name,
      actor,
      source: "google_sync",
      summary: deletedTabNames.length
        ? `Deleted tab(s) ${deletedTabNames.join(", ")} in Google Sheets`
        : `Applied website changes in "${targetTab.name}" to Google Sheets`,
    });
  } else if (body.action === "save_tab_report" && body.tabId) {
    const targetTab = wb.tabs.find((t) => t.id === body.tabId);
    if (!targetTab) {
      return NextResponse.json({ error: "Target sheet tab not found." }, { status: 404 });
    }
    let existingStyles: SheetStyles = { cellStyles: {}, colHeaderStyles: {} };
    try {
      existingStyles = JSON.parse(targetTab.stylesJson || "{}") as SheetStyles;
    } catch {
      existingStyles = { cellStyles: {}, colHeaderStyles: {} };
    }
    const cleanReport: StudioReportState = {
      dropCards: Array.isArray(body.studioReport?.dropCards)
        ? body.studioReport.dropCards
        : [],
      markedHighlight: body.studioReport?.markedHighlight || null,
      markedCols: Array.isArray(body.studioReport?.markedCols)
        ? body.studioReport.markedCols
        : [],
      ...(body.studioReport?.minimalGraph
        ? { minimalGraph: body.studioReport.minimalGraph }
        : {}),
      ...(Array.isArray(body.studioReport?.minimalGraphs) &&
      body.studioReport.minimalGraphs.length > 0
        ? { minimalGraphs: body.studioReport.minimalGraphs }
        : {}),
    };
    const nextStyles: SheetStyles = {
      cellStyles: existingStyles.cellStyles || {},
      colHeaderStyles: existingStyles.colHeaderStyles || {},
      ...(existingStyles.pendingDelete ? { pendingDelete: true } : {}),
      studioReport: cleanReport,
    };

    await prisma.sheetTab.update({
      where: { id: targetTab.id },
      data: { stylesJson: JSON.stringify(nextStyles) },
    });
    await prisma.workbook.update({
      where: { id },
      data: { lastSavedAt: new Date() },
    });

    let savedToDrive = false;
    if (wb.googleFileId) {
      let driveUserId =
        user && (user.googleAccessToken || user.googleRefreshToken) ? user.id : null;
      if (!driveUserId) {
        const ownerUser = await prisma.user.findUnique({
          where: { email: wb.ownerEmail },
          select: { id: true, googleAccessToken: true, googleRefreshToken: true },
        });
        if (ownerUser && (ownerUser.googleAccessToken || ownerUser.googleRefreshToken)) {
          driveUserId = ownerUser.id;
        }
      }
      if (driveUserId) {
        const allTabs = await prisma.sheetTab.findMany({
          where: { workbookId: id },
          orderBy: { orderIndex: "asc" },
        });
        const tabsByName: Record<string, StudioReportState> = {};
        for (const t of allTabs) {
          try {
            const st = JSON.parse(t.stylesJson || "{}") as SheetStyles;
            if (st.studioReport && hasStudioReportContent(st.studioReport)) {
              tabsByName[t.name] = st.studioReport;
            }
          } catch {
            // Skip malformed tab styles
          }
        }
        const driveRes = await upsertDriveReportSidecar({
          userId: driveUserId,
          sourceFileId: wb.googleFileId,
          fileName: wb.fileName,
          sidecar: {
            version: 1,
            sourceFileId: wb.googleFileId,
            fileName: wb.fileName,
            lookerStudioUrl: parseShareConfig(wb.shareConfig).lookerStudioUrl || undefined,
            updatedAt: new Date().toISOString(),
            tabsByName,
          },
        }).catch(() => ({ saved: false }));
        savedToDrive = Boolean(driveRes?.saved);
      }
    }

    const updatedAfterReport = await prisma.workbook.findUnique({
      where: { id },
      include: { tabs: { orderBy: { orderIndex: "asc" } } },
    });
    const audits = await listAuditEntries(id);
    return NextResponse.json({
      savedToDrive,
      workbook: updatedAfterReport ? mapWorkbookToDTO(updatedAfterReport, role) : null,
      audits,
    });
  }

  const updated = await prisma.workbook.findUnique({
    where: { id },
    include: { tabs: { orderBy: { orderIndex: "asc" } } },
  });
  const audits = await listAuditEntries(id);
  return NextResponse.json({
    syncError,
    workbook: updated ? mapWorkbookToDTO(updated, role) : null,
    audits,
  });
}

export async function DELETE(
  _req: Request,
  context: { params: Promise<{ id: string }> }
) {
  const { id } = await context.params;
  const user = await getSessionUser();
  const wb = await prisma.workbook.findUnique({
    where: { id },
    select: { id: true, ownerEmail: true, shareConfig: true },
  });
  if (!wb) {
    return NextResponse.json({ error: "Workbook not found" }, { status: 404 });
  }

  const role = resolveWorkbookRole({
    ownerEmail: wb.ownerEmail,
    shareConfig: parseShareConfig(wb.shareConfig),
    userEmail: user?.email,
  });

  if (role !== "owner") {
    return NextResponse.json(
      { error: "Only the workbook owner can delete this workbook." },
      { status: 403 }
    );
  }

  await prisma.workbook.delete({ where: { id } }).catch(() => null);
  return NextResponse.json({ deleted: true });
}
