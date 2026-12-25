import { prisma } from "@/lib/prisma";
import { resolveWorkbookRole } from "@/lib/auth";
import { inferColumnTypes } from "@/lib/formulaEngine";
import { readDriveReportSidecar } from "@/lib/googleSheets";
import { SEED_WORKBOOKS } from "@/lib/seedData";
import { hasStudioReportContent } from "@/lib/workbookState";
import type {
  AccessRole,
  AuditEntryDTO,
  ChartSuggestion,
  ColumnDef,
  ShareConfig,
  SheetRow,
  SheetStyles,
  SheetTabDTO,
  StudioReportState,
  WorkbookDTO,
} from "@/types/sheet";

function safeJson<T>(raw: string | null | undefined, fallback: T): T {
  if (!raw) return fallback;
  try {
    return JSON.parse(raw) as T;
  } catch {
    return fallback;
  }
}

export function mapTabToDTO(tab: {
  id: string;
  workbookId: string;
  name: string;
  orderIndex: number;
  mode: string;
  anchorDateCol: string | null;
  columnsJson: string;
  rowsJson: string;
  operationsJson: string;
  suggestionsJson: string;
  stylesJson: string;
}): SheetTabDTO {
  return {
    id: tab.id,
    workbookId: tab.workbookId,
    name: tab.name,
    orderIndex: tab.orderIndex,
    mode: (tab.mode as SheetTabDTO["mode"]) || "generic",
    anchorDateCol: tab.anchorDateCol,
    columns: safeJson<ColumnDef[]>(tab.columnsJson, []),
    rows: safeJson<SheetRow[]>(tab.rowsJson, []),
    operations: safeJson<string[]>(tab.operationsJson, []),
    suggestions: safeJson<ChartSuggestion[]>(tab.suggestionsJson, []),
    styles: safeJson<SheetStyles>(tab.stylesJson, { cellStyles: {}, colHeaderStyles: {} }),
  };
}

export function mapWorkbookToDTO(
  wb: {
    id: string;
    ownerEmail: string;
    fileName: string;
    googleFileId: string | null;
    activeTabId: string | null;
    shareConfig: string;
    lastSavedAt: Date;
    tabs: Parameters<typeof mapTabToDTO>[0][];
  },
  role?: AccessRole
): WorkbookDTO {
  const defaultShare: ShareConfig = {
    owner: { name: wb.ownerEmail.split("@")[0] || "Owner", email: wb.ownerEmail },
    people: [],
    generalAccess: "restricted",
    linkRole: "viewer",
  };
  return {
    id: wb.id,
    ownerEmail: wb.ownerEmail,
    fileName: wb.fileName,
    googleFileId: wb.googleFileId,
    activeTabId: wb.activeTabId,
    shareConfig: safeJson<ShareConfig>(wb.shareConfig, defaultShare),
    currentUserRole: role,
    lastSavedAt: wb.lastSavedAt.toISOString(),
    tabs: wb.tabs.sort((a, b) => a.orderIndex - b.orderIndex).map(mapTabToDTO),
  };
}

export async function listAccessibleWorkbooks(params: {
  userEmail?: string | null;
  sharedWorkbookId?: string | null;
}): Promise<WorkbookDTO[]> {
  const rows = await prisma.workbook.findMany({
    orderBy: { updatedAt: "desc" },
    include: { tabs: true },
  });

  const results: WorkbookDTO[] = [];
  for (const wb of rows) {
    const shareConfig = safeJson<ShareConfig>(wb.shareConfig, {
      owner: { name: wb.ownerEmail, email: wb.ownerEmail },
      people: [],
      generalAccess: "restricted",
      linkRole: "viewer",
    });
    const viaShareLink = Boolean(params.sharedWorkbookId && params.sharedWorkbookId === wb.id);
    const role = resolveWorkbookRole({
      ownerEmail: wb.ownerEmail,
      shareConfig,
      userEmail: params.userEmail,
      viaShareLink,
    });
    if (role) {
      results.push(mapWorkbookToDTO(wb, role));
    }
  }
  return results;
}

export async function getAuthorizedWorkbook(params: {
  id: string;
  userEmail?: string | null;
  viaShareLink?: boolean;
}): Promise<{ workbook: WorkbookDTO; role: Exclude<AccessRole, null> } | null> {
  const wb = await prisma.workbook.findUnique({
    where: { id: params.id },
    include: { tabs: true },
  });
  if (!wb) return null;

  const shareConfig = safeJson<ShareConfig>(wb.shareConfig, {
    owner: { name: wb.ownerEmail, email: wb.ownerEmail },
    people: [],
    generalAccess: "restricted",
    linkRole: "viewer",
  });

  const role = resolveWorkbookRole({
    ownerEmail: wb.ownerEmail,
    shareConfig,
    userEmail: params.userEmail,
    viaShareLink: params.viaShareLink,
  });
  if (!role) return null;

  return { workbook: mapWorkbookToDTO(wb, role), role };
}

export async function recordAudit(params: {
  workbookId: string;
  sheetName: string;
  actor: string;
  source?: string;
  summary: string;
  diff?: unknown;
}): Promise<AuditEntryDTO> {
  const entry = await prisma.auditEntry.create({
    data: {
      workbookId: params.workbookId,
      sheetName: params.sheetName,
      actor: params.actor,
      source: params.source || "grid",
      summary: params.summary,
      diffJson: JSON.stringify(params.diff ?? {}),
    },
  });
  return {
    id: entry.id,
    workbookId: entry.workbookId,
    sheetName: entry.sheetName,
    actor: entry.actor,
    source: entry.source,
    summary: entry.summary,
    createdAt: entry.createdAt.toISOString(),
  };
}

export async function listAuditEntries(workbookId: string): Promise<AuditEntryDTO[]> {
  const rows = await prisma.auditEntry.findMany({
    where: { workbookId },
    orderBy: { createdAt: "desc" },
    take: 50,
  });
  return rows.map((r) => ({
    id: r.id,
    workbookId: r.workbookId,
    sheetName: r.sheetName,
    actor: r.actor,
    source: r.source,
    summary: r.summary,
    createdAt: r.createdAt.toISOString(),
  }));
}

export async function createWorkbookFromTemplate(params: {
  ownerEmail: string;
  ownerName?: string | null;
  fileName: string;
  template: "blank" | "spares" | "stock";
}): Promise<WorkbookDTO> {
  const fileName = params.fileName.trim() || `Factory_Sheet_${Date.now()}.gsheet`;
  let tabDef: {
    name: string;
    mode: string;
    anchorDateCol: string | null;
    columns: ColumnDef[];
    rows: SheetRow[];
    operations: string[];
    suggestions: ChartSuggestion[];
  } = {
    name: "Sheet 1",
    mode: "generic",
    anchorDateCol: null,
    columns: [1, 2, 3, 4, 5].map((n) => ({
      key: `c${n}`,
      label: `Col ${n}`,
      type: "char" as const,
      width: 115,
    })),
    rows: [1, 2, 3, 4, 5].map(() => ({ c1: "", c2: "", c3: "", c4: "", c5: "" })),
    operations: [],
    suggestions: [],
  };

  if (params.template === "spares") {
    const src = SEED_WORKBOOKS[0].tabs[0];
    tabDef = {
      name: "Spares Log",
      mode: "spares",
      anchorDateCol: "fixed",
      columns: src.columns,
      rows: [{ date: "", material: "", fixed: "", removed: "", reason: "", production: "", costGst: "", costMts: "" }],
      operations: src.operations,
      suggestions: [],
    };
  } else if (params.template === "stock") {
    const src = SEED_WORKBOOKS[1].tabs[1];
    tabDef = {
      name: "Store Stock",
      mode: "stock",
      anchorDateCol: null,
      columns: src.columns,
      rows: [{ sl: 1, material: "", uos: "NOS", opening: 0, inward: 0, total: 0, used: 0, closing: 0 }],
      operations: src.operations,
      suggestions: [],
    };
  }

  const created = await prisma.workbook.create({
    data: {
      ownerEmail: params.ownerEmail,
      fileName,
      shareConfig: JSON.stringify({
        owner: { name: params.ownerName || params.ownerEmail.split("@")[0], email: params.ownerEmail },
        people: [],
        generalAccess: "restricted",
        linkRole: "viewer",
      } satisfies ShareConfig),
      tabs: {
        create: [
          {
            name: tabDef.name,
            orderIndex: 0,
            mode: tabDef.mode,
            anchorDateCol: tabDef.anchorDateCol,
            columnsJson: JSON.stringify(tabDef.columns),
            rowsJson: JSON.stringify(tabDef.rows),
            operationsJson: JSON.stringify(tabDef.operations),
            suggestionsJson: JSON.stringify(tabDef.suggestions),
            stylesJson: JSON.stringify({ cellStyles: {}, colHeaderStyles: {} }),
          },
        ],
      },
    },
    include: { tabs: true },
  });

  const final = await prisma.workbook.update({
    where: { id: created.id },
    data: { activeTabId: created.tabs[0]?.id },
    include: { tabs: true },
  });

  await recordAudit({
    workbookId: final.id,
    sheetName: tabDef.name,
    actor: params.ownerEmail,
    source: "grid",
    summary: `Created spreadsheet "${fileName}" (${params.template})`,
  });

  return mapWorkbookToDTO(final, "owner");
}

export async function createWorkbookFromImport(params: {
  ownerEmail: string;
  ownerName?: string | null;
  fileName: string;
  tabs: { name: string; columns: ColumnDef[]; rows: SheetRow[] }[];
  googleFileId?: string | null;
}): Promise<WorkbookDTO> {
  if (params.googleFileId) {
    const existing = await prisma.workbook.findFirst({
      where: { ownerEmail: params.ownerEmail, googleFileId: params.googleFileId },
      include: { tabs: true },
    });
    if (existing) return mapWorkbookToDTO(existing, "owner");
  }

  const created = await prisma.workbook.create({
    data: {
      ownerEmail: params.ownerEmail,
      fileName: params.fileName,
      googleFileId: params.googleFileId ?? null,
      shareConfig: JSON.stringify({
        owner: { name: params.ownerName || params.ownerEmail.split("@")[0], email: params.ownerEmail },
        people: [],
        generalAccess: "restricted",
        linkRole: "viewer",
      } satisfies ShareConfig),
      tabs: {
        create: params.tabs.map((t, idx) => {
          const typedCols = inferColumnTypes(t.columns, t.rows);
          return {
            name: t.name || `Sheet ${idx + 1}`,
            orderIndex: idx,
            mode: "generic",
            anchorDateCol: typedCols.find((c) => c.type === "date")?.key ?? null,
            columnsJson: JSON.stringify(typedCols),
            rowsJson: JSON.stringify(t.rows.length ? t.rows : [{}]),
            operationsJson: "[]",
            suggestionsJson: "[]",
            stylesJson: JSON.stringify({ cellStyles: {}, colHeaderStyles: {} }),
          };
        }),
      },
    },
    include: { tabs: true },
  });

  const final = await prisma.workbook.update({
    where: { id: created.id },
    data: { activeTabId: created.tabs[0]?.id },
    include: { tabs: true },
  });

  await recordAudit({
    workbookId: final.id,
    sheetName: final.tabs[0]?.name || "Sheet 1",
    actor: params.ownerEmail,
    source: "sync",
    summary: `Imported "${params.fileName}" (${params.tabs.length} tab${params.tabs.length === 1 ? "" : "s"})`,
  });

  return mapWorkbookToDTO(final, "owner");
}

/**
 * Hydrates per-tab Report Studio configurations from `<SheetName>.komarla-report.json`
 * stored inside the spreadsheet's Google Drive folder whenever a tab lacks local
 * report state or the Drive report file is newer.
 */
export async function hydrateWorkbookFromDriveSidecar(
  workbookId: string,
  userId: string,
  googleFileId: string
): Promise<boolean> {
  try {
    const [wb, sidecar] = await Promise.all([
      prisma.workbook.findUnique({
        where: { id: workbookId },
        include: { tabs: { orderBy: { orderIndex: "asc" } } },
      }),
      readDriveReportSidecar(userId, googleFileId).catch(() => null),
    ]);
    if (!wb) return false;

    let tabsByName = sidecar?.tabsByName ? { ...sidecar.tabsByName } : {};
    let sidecarUpdatedMs = Date.parse(sidecar?.updatedAt || "");

    // Fallback: if the Drive sidecar isn't readable (e.g. legacy single-file share before permission mirroring),
    // check peer workbooks linked to the same googleFileId after Google Drive access was already verified.
    if (Object.keys(tabsByName).length === 0) {
      const peerWorkbooks = await prisma.workbook.findMany({
        where: { googleFileId, id: { not: workbookId } },
        orderBy: { lastSavedAt: "desc" },
        include: { tabs: { orderBy: { orderIndex: "asc" } } },
        take: 3,
      });
      for (const peer of peerWorkbooks) {
        let foundInPeer = false;
        for (const pTab of peer.tabs) {
          const pStyles = safeJson<SheetStyles>(pTab.stylesJson, {
            cellStyles: {},
            colHeaderStyles: {},
          });
          if (pStyles.studioReport && hasStudioReportContent(pStyles.studioReport)) {
            tabsByName[pTab.name] = pStyles.studioReport;
            foundInPeer = true;
          }
        }
        if (foundInPeer) {
          sidecarUpdatedMs = peer.lastSavedAt.getTime();
          break;
        }
      }
    }

    let anyUpdated = false;
    if (sidecar?.lookerStudioUrl) {
      const curShare = safeJson<Record<string, unknown>>(wb.shareConfig, {});
      if (!curShare.lookerStudioUrl) {
        await prisma.workbook.update({
          where: { id: wb.id },
          data: {
            shareConfig: JSON.stringify({
              ...curShare,
              lookerStudioUrl: sidecar.lookerStudioUrl,
            }),
          },
        });
        anyUpdated = true;
      }
    }

    if (Object.keys(tabsByName).length === 0) return anyUpdated;

    const wbSavedMs = wb.lastSavedAt.getTime();
    const sidecarIsNewer =
      Number.isFinite(sidecarUpdatedMs) && sidecarUpdatedMs > wbSavedMs;
    for (const tab of wb.tabs) {
      const sidecarReport =
        tabsByName[tab.name] ||
        Object.entries(tabsByName).find(
          ([k]) => k.trim().toLowerCase() === tab.name.trim().toLowerCase()
        )?.[1];
      if (!sidecarReport || !hasStudioReportContent(sidecarReport)) continue;

      const curStyles = safeJson<SheetStyles>(tab.stylesJson, {
        cellStyles: {},
        colHeaderStyles: {},
      });
      const localHasReport = hasStudioReportContent(curStyles.studioReport);
      if (!localHasReport || sidecarIsNewer) {
        const nextStyles: SheetStyles = {
          cellStyles: curStyles.cellStyles || {},
          colHeaderStyles: curStyles.colHeaderStyles || {},
          studioReport: {
            dropCards: Array.isArray(sidecarReport.dropCards)
              ? sidecarReport.dropCards
              : [],
            markedHighlight: sidecarReport.markedHighlight || null,
            markedCols: Array.isArray(sidecarReport.markedCols)
              ? sidecarReport.markedCols
              : [],
            ...(sidecarReport.minimalGraph
              ? { minimalGraph: sidecarReport.minimalGraph }
              : {}),
          } satisfies StudioReportState,
        };
        await prisma.sheetTab.update({
          where: { id: tab.id },
          data: { stylesJson: JSON.stringify(nextStyles) },
        });
        anyUpdated = true;
      }
    }
    return anyUpdated;
  } catch {
    return false;
  }
}
