import { NextResponse } from "next/server";
import { getSessionUser } from "@/lib/auth";
import { analyzeSheetWithGemini } from "@/lib/gemini";
import type { ColumnDef, SheetRow } from "@/types/sheet";

export async function POST(req: Request) {
  const user = await getSessionUser();
  const body = (await req.json()) as {
    sheetName: string;
    columns: ColumnDef[];
    rows: SheetRow[];
  };
  const result = await analyzeSheetWithGemini({
    userId: user?.id,
    sheetName: body.sheetName || "Sheet",
    columns: body.columns || [],
    rows: body.rows || [],
  });
  return NextResponse.json(result);
}
