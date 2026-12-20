import { NextResponse } from "next/server";
import { getSessionUser } from "@/lib/auth";
import { getEffectiveGeminiKey } from "@/lib/gemini";
import { isGoogleOAuthConfigured } from "@/lib/googleSheets";
import {
  createWorkbookFromImport,
  createWorkbookFromTemplate,
  listAccessibleWorkbooks,
} from "@/lib/workbookRepo";
import type { ColumnDef, SheetRow } from "@/types/sheet";

export async function GET(req: Request) {
  const user = await getSessionUser();
  const url = new URL(req.url);
  const shareId = url.searchParams.get("shareId") || undefined;

  const [workbooks, geminiKey] = await Promise.all([
    listAccessibleWorkbooks({
      userEmail: user?.email,
      sharedWorkbookId: shareId,
    }),
    getEffectiveGeminiKey(user?.id),
  ]);

  return NextResponse.json({
    workbooks,
    status: {
      signedIn: Boolean(user),
      userName: user?.name ?? null,
      googleOAuthConfigured: isGoogleOAuthConfigured(),
      googleConnected: Boolean(user?.googleRefreshToken || user?.googleAccessToken),
      googleEmail: user?.email ?? null,
      hasGeminiKey: Boolean(geminiKey),
      usingClientGeminiKey: Boolean(user?.clientGeminiApiKey),
    },
  });
}

export async function POST(req: Request) {
  const user = await getSessionUser();
  if (!user) {
    return NextResponse.json(
      { error: "Please sign in with Google before creating or importing sheets." },
      { status: 401 }
    );
  }

  const body = (await req.json()) as {
    kind?: "template" | "import";
    fileName?: string;
    template?: "blank" | "spares" | "stock";
    tabs?: { name: string; columns: ColumnDef[]; rows: SheetRow[] }[];
  };

  if (body.kind === "import" && Array.isArray(body.tabs) && body.tabs.length > 0) {
    const wb = await createWorkbookFromImport({
      ownerEmail: user.email,
      ownerName: user.name,
      fileName: body.fileName || "Imported_Sheet.gsheet",
      tabs: body.tabs,
    });
    return NextResponse.json({ workbook: wb }, { status: 201 });
  }

  const wb = await createWorkbookFromTemplate({
    ownerEmail: user.email,
    ownerName: user.name,
    fileName: body.fileName || "Factory_Sheet.gsheet",
    template: body.template || "blank",
  });
  return NextResponse.json({ workbook: wb }, { status: 201 });
}
