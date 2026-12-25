import { NextResponse } from "next/server";
import { getSessionUser } from "@/lib/auth";
import { fetchGoogleSpreadsheet } from "@/lib/googleSheets";
import { prisma } from "@/lib/prisma";
import {
  getAuthorizedWorkbook,
  hydrateWorkbookFromDriveSidecar,
  listAuditEntries,
  mapWorkbookToDTO,
  recordAudit,
} from "@/lib/workbookRepo";
import { inferColumnTypes } from "@/lib/formulaEngine";

export async function POST(
  req: Request,
  context: { params: Promise<{ id: string }> }
) {
  const { id } = await context.params;
  const user = await getSessionUser();
  const url = new URL(req.url);
  const viaShareLink = url.searchParams.get("share") === "1";

  const authz = await getAuthorizedWorkbook({
    id,
    userEmail: user?.email,
    viaShareLink,
  });

  if (!authz) {
    return NextResponse.json({ error: "Access denied" }, { status: 403 });
  }

  const wb = await prisma.workbook.findUnique({
    where: { id },
    include: { tabs: { orderBy: { orderIndex: "asc" } } },
  });
  if (!wb || !wb.googleFileId) {
    return NextResponse.json({ synced: false, workbook: authz.workbook });
  }

  let driveUserId = user?.id;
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
    return NextResponse.json({ synced: false, workbook: authz.workbook });
  }

  try {
    const skipTabIds = new Set(
      (url.searchParams.get("skipTabIds") || "")
        .split(",")
        .map((s) => s.trim())
        .filter(Boolean)
    );
    const remote = await fetchGoogleSpreadsheet(driveUserId, wb.googleFileId);
    const existingByName = new Map(
      wb.tabs.map((t) => [t.name.trim().toLowerCase(), t])
    );

    for (let i = 0; i < remote.tabs.length; i++) {
      const rTab = remote.tabs[i];
      const typedCols = inferColumnTypes(rTab.columns, rTab.rows);
      const match = existingByName.get(rTab.name.trim().toLowerCase()) || wb.tabs[i];
      if (match) {
        if (skipTabIds.has(match.id)) continue;
        try {
          const st = JSON.parse(match.stylesJson || "{}") as { pendingDelete?: boolean };
          if (st.pendingDelete) continue;
        } catch {
          // ignore malformed stylesJson
        }
        await prisma.sheetTab.update({
          where: { id: match.id },
          data: {
            name: rTab.name,
            orderIndex: i,
            columnsJson: JSON.stringify(typedCols),
            rowsJson: JSON.stringify(rTab.rows),
          },
        });
      } else {
        await prisma.sheetTab.create({
          data: {
            workbookId: wb.id,
            name: rTab.name,
            orderIndex: i,
            mode: "generic",
            columnsJson: JSON.stringify(typedCols),
            rowsJson: JSON.stringify(rTab.rows),
            operationsJson: "[]",
            suggestionsJson: "[]",
            stylesJson: JSON.stringify({ cellStyles: {}, colHeaderStyles: {} }),
          },
        });
      }
    }

    await prisma.workbook.update({
      where: { id: wb.id },
      data: { fileName: remote.fileName, lastSavedAt: new Date() },
    });

    await recordAudit({
      workbookId: wb.id,
      sheetName: remote.tabs[0]?.name || "Sheet",
      actor: user?.email || "Auto-Sync",
      source: "google_sync",
      summary: "Auto-synced live data from Google Sheets",
    });

    await hydrateWorkbookFromDriveSidecar(wb.id, driveUserId, wb.googleFileId);

    const refreshed = await prisma.workbook.findUnique({
      where: { id: wb.id },
      include: { tabs: { orderBy: { orderIndex: "asc" } } },
    });
    const audits = await listAuditEntries(wb.id);
    return NextResponse.json({
      synced: true,
      workbook: refreshed ? mapWorkbookToDTO(refreshed, authz.role) : authz.workbook,
      audits,
    });
  } catch (err) {
    return NextResponse.json(
      {
        synced: false,
        workbook: authz.workbook,
        error: err instanceof Error ? err.message : "Sync failed",
      },
      { status: 200 }
    );
  }
}
