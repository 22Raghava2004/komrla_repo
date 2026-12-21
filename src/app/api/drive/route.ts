import { NextResponse } from "next/server";
import { getSessionUser } from "@/lib/auth";
import {
  createDriveFolder,
  createGoogleSpreadsheetInFolder,
  fetchDriveExcelAsTabs,
  fetchGoogleSpreadsheet,
  listDriveWorkspace,
} from "@/lib/googleSheets";
import { SEED_WORKBOOKS } from "@/lib/seedData";
import {
  createWorkbookFromImport,
  getAuthorizedWorkbook,
  hydrateWorkbookFromDriveSidecar,
} from "@/lib/workbookRepo";
import type { ColumnDef, SheetRow } from "@/types/sheet";

function getTemplateTabs(template: "blank" | "spares" | "stock" = "blank"): {
  name: string;
  columns: ColumnDef[];
  rows: SheetRow[];
}[] {
  if (template === "spares") {
    const src = SEED_WORKBOOKS[0].tabs[0];
    return [
      {
        name: "Spares Log",
        columns: src.columns,
        rows: [
          {
            date: "",
            material: "",
            fixed: "",
            removed: "",
            reason: "",
            production: "",
            costGst: "",
            costMts: "",
          },
        ],
      },
    ];
  }
  if (template === "stock") {
    const src = SEED_WORKBOOKS[1].tabs[1];
    return [
      {
        name: "Store Stock",
        columns: src.columns,
        rows: [
          {
            sl: 1,
            material: "",
            uos: "NOS",
            opening: 0,
            inward: 0,
            total: 0,
            used: 0,
            closing: 0,
          },
        ],
      },
    ];
  }
  return [
    {
      name: "Sheet 1",
      columns: [1, 2, 3, 4, 5].map((n) => ({
        key: `c${n}`,
        label: `Col ${n}`,
        type: "char" as const,
        width: 120,
      })),
      rows: [],
    },
  ];
}

export async function GET(req: Request) {
  try {
    const user = await getSessionUser();
    if (!user) {
      return NextResponse.json({ connected: false, folders: [], files: [] });
    }
    const url = new URL(req.url);
    const folderId = url.searchParams.get("folderId") || "root";
    const query = url.searchParams.get("q") || "";
    const ws = await listDriveWorkspace(user.id, { folderId, query });
    if (!ws) {
      return NextResponse.json({ connected: false, folders: [], files: [] });
    }
    return NextResponse.json({
      connected: true,
      folderId,
      folders: ws.folders,
      files: ws.files,
    });
  } catch (err) {
    return NextResponse.json(
      {
        connected: false,
        folders: [],
        files: [],
        error: err instanceof Error ? err.message : "Drive fetch failed",
      },
      { status: 500 }
    );
  }
}

export async function POST(req: Request) {
  const user = await getSessionUser();
  if (!user) {
    return NextResponse.json(
      { error: "Please sign in with Google before using Google Drive." },
      { status: 401 }
    );
  }

  try {
    const body = (await req.json()) as {
      action?: "create_folder" | "create_sheet" | "import_excel_to_folder" | "link_file";
      name?: string;
      parentId?: string;
      folderId?: string;
      fileName?: string;
      template?: "blank" | "spares" | "stock";
      tabs?: { name: string; columns: ColumnDef[]; rows: SheetRow[] }[];
      spreadsheetId?: string;
      mimeType?: string;
    };

    if (body.action === "create_folder") {
      const folder = await createDriveFolder({
        userId: user.id,
        name: body.name || "New Folder",
        parentId: body.parentId,
      });
      return NextResponse.json({ folder }, { status: 201 });
    }

    if (body.action === "create_sheet") {
      const created = await createGoogleSpreadsheetInFolder({
        userId: user.id,
        title: body.fileName || `Factory_Sheet_${Date.now()}`,
        folderId: body.folderId,
        tabs: getTemplateTabs(body.template || "blank"),
      });
      const workbook = await createWorkbookFromImport({
        ownerEmail: user.email,
        ownerName: user.name,
        fileName: created.fileName,
        tabs: created.tabs,
        googleFileId: created.spreadsheetId,
      });
      return NextResponse.json({ workbook }, { status: 201 });
    }

    if (body.action === "import_excel_to_folder") {
      const tabs = Array.isArray(body.tabs) && body.tabs.length > 0
        ? body.tabs
        : getTemplateTabs("blank");
      const created = await createGoogleSpreadsheetInFolder({
        userId: user.id,
        title: body.fileName || "Imported_Excel",
        folderId: body.folderId,
        tabs,
      });
      const workbook = await createWorkbookFromImport({
        ownerEmail: user.email,
        ownerName: user.name,
        fileName: created.fileName,
        tabs: created.tabs,
        googleFileId: created.spreadsheetId,
      });
      return NextResponse.json({ workbook }, { status: 201 });
    }

    if (!body.spreadsheetId) {
      return NextResponse.json({ error: "Missing spreadsheetId" }, { status: 400 });
    }

    const isExcelOrCsv =
      body.mimeType &&
      body.mimeType !== "application/vnd.google-apps.spreadsheet";

    if (isExcelOrCsv) {
      const excel = await fetchDriveExcelAsTabs(user.id, body.spreadsheetId);
      const workbook = await createWorkbookFromImport({
        ownerEmail: user.email,
        ownerName: user.name,
        fileName: excel.fileName,
        tabs: excel.tabs,
      });
      return NextResponse.json({ workbook }, { status: 201 });
    }

    const imported = await fetchGoogleSpreadsheet(user.id, body.spreadsheetId);
    const workbook = await createWorkbookFromImport({
      ownerEmail: user.email,
      ownerName: user.name,
      fileName: imported.fileName,
      tabs: imported.tabs,
      googleFileId: body.spreadsheetId,
    });
    const hydratedChanged = await hydrateWorkbookFromDriveSidecar(
      workbook.id,
      user.id,
      body.spreadsheetId
    );
    if (hydratedChanged) {
      const authz = await getAuthorizedWorkbook({
        id: workbook.id,
        userEmail: user.email,
      });
      if (authz?.workbook) {
        return NextResponse.json({ workbook: authz.workbook }, { status: 201 });
      }
    }
    return NextResponse.json({ workbook }, { status: 201 });
  } catch (err) {
    return NextResponse.json(
      { error: err instanceof Error ? err.message : "Drive operation failed" },
      { status: 500 }
    );
  }
}
