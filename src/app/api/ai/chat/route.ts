import { NextResponse } from "next/server";
import { getSessionUser } from "@/lib/auth";
import { interpretChatWithGemini } from "@/lib/gemini";
import type { ColumnDef, SheetRow } from "@/types/sheet";

export async function POST(req: Request) {
  const user = await getSessionUser();
  const body = (await req.json()) as {
    prompt: string;
    sheetName: string;
    mode: string;
    columns: ColumnDef[];
    rows: SheetRow[];
  };
  const result = await interpretChatWithGemini({
    userId: user?.id,
    prompt: body.prompt || "",
    sheetName: body.sheetName || "Sheet",
    mode: body.mode || "generic",
    columns: body.columns || [],
    rows: body.rows || [],
  });
  return NextResponse.json(result);
}
