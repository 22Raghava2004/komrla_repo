import { NextResponse } from "next/server";
import { canEditRole, getSessionUser, resolveWorkbookRole } from "@/lib/auth";
import { prisma } from "@/lib/prisma";
import { listAuditEntries, mapWorkbookToDTO, recordAudit } from "@/lib/workbookRepo";
import type { ColumnDef, ShareConfig, SheetRow } from "@/types/sheet";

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

export async function POST(
  req: Request,
  context: { params: Promise<{ id: string }> }
) {
  const { id } = await context.params;
  const user = await getSessionUser();
  const body = (await req.json()) as {
    sourceTabId?: string;
    nextTabName?: string;
    viaShareLink?: boolean;
  };

  const wb = await prisma.workbook.findUnique({
    where: { id },
    include: { tabs: true },
  });
  if (!wb) return NextResponse.json({ error: "Workbook not found" }, { status: 404 });

  const viaShareLink =
    new URL(req.url).searchParams.get("share") === "1" || Boolean(body.viaShareLink);
  const role = resolveWorkbookRole({
    ownerEmail: wb.ownerEmail,
    shareConfig: parseShareConfig(wb.shareConfig),
    userEmail: user?.email,
    viaShareLink,
  });

  if (!canEditRole(role)) {
    return NextResponse.json(
      { error: "Read-only access: only owners or editors can run month-end rollover." },
      { status: 403 }
    );
  }

  const sourceTab =
    wb.tabs.find((t) => t.id === (body.sourceTabId || wb.activeTabId)) || wb.tabs[0];
  if (!sourceTab) return NextResponse.json({ error: "No source sheet tab" }, { status: 400 });

  const cols = JSON.parse(sourceTab.columnsJson) as ColumnDef[];
  const rows = JSON.parse(sourceTab.rowsJson) as SheetRow[];

  const findColKey = (matcher: RegExp, fallbackIdx: number) =>
    cols.find((c) => matcher.test(c.label))?.key || cols[fallbackIdx]?.key;

  const openingKey = findColKey(/opening/i, 3);
  const inwardKey = findColKey(/inw/i, 4);
  const totalKey = findColKey(/total/i, 5);
  const usedKey = findColKey(/used|iss/i, 6);
  const closingKey = findColKey(/clos/i, 7);

  const rolledRows: SheetRow[] = rows.map((row) => {
    const next = { ...row };
    const closingVal = closingKey ? Number(row[closingKey]) || 0 : 0;
    if (openingKey) next[openingKey] = closingVal;
    if (inwardKey) next[inwardKey] = 0;
    if (totalKey) next[totalKey] = closingVal;
    if (usedKey) next[usedKey] = 0;
    if (closingKey) next[closingKey] = closingVal;
    return next;
  });

  const nextName =
    body.nextTabName?.trim() || `${sourceTab.name.replace(/\s*\(.*?\)/g, "")} (Next Month)`;

  const createdTab = await prisma.sheetTab.create({
    data: {
      workbookId: id,
      name: nextName,
      orderIndex: wb.tabs.length,
      mode: sourceTab.mode,
      anchorDateCol: sourceTab.anchorDateCol,
      columnsJson: sourceTab.columnsJson,
      rowsJson: JSON.stringify(rolledRows),
      operationsJson: sourceTab.operationsJson,
      suggestionsJson: sourceTab.suggestionsJson,
      stylesJson: JSON.stringify({ cellStyles: {}, colHeaderStyles: {} }),
    },
  });

  await prisma.workbook.update({
    where: { id },
    data: { activeTabId: createdTab.id, lastSavedAt: new Date() },
  });

  await recordAudit({
    workbookId: id,
    sheetName: nextName,
    actor: user?.email || "Shared Link",
    source: "rollover",
    summary: `Monthly rollover from "${sourceTab.name}" → "${nextName}" (${rolledRows.length} items carried forward)`,
  });

  const updated = await prisma.workbook.findUnique({ where: { id }, include: { tabs: true } });
  const audits = await listAuditEntries(id);
  return NextResponse.json({
    workbook: updated ? mapWorkbookToDTO(updated, role) : null,
    audits,
  });
}
