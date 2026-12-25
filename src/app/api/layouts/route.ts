import { NextResponse } from "next/server";
import { getSessionUser } from "@/lib/auth";
import { readDriveLayoutsFile, upsertDriveLayoutsFile } from "@/lib/googleSheets";
import type { SavedLayout } from "@/lib/savedLayouts";

export async function GET() {
  try {
    const user = await getSessionUser();
    if (!user || (!user.googleAccessToken && !user.googleRefreshToken)) {
      return NextResponse.json({ layouts: [], syncedToDrive: false });
    }
    const layouts = await readDriveLayoutsFile(user.id);
    return NextResponse.json({ layouts, syncedToDrive: true });
  } catch (err) {
    console.error("GET /api/layouts failed", err);
    return NextResponse.json({ layouts: [], syncedToDrive: false });
  }
}

export async function POST(request: Request) {
  try {
    const user = await getSessionUser();
    const body = (await request.json()) as { layouts?: SavedLayout[]; layout?: SavedLayout };

    let nextLayouts: SavedLayout[] = Array.isArray(body.layouts) ? body.layouts : [];
    if (body.layout) {
      nextLayouts = [
        body.layout,
        ...nextLayouts.filter((l) => l.id !== body.layout?.id),
      ];
    }

    if (!user || (!user.googleAccessToken && !user.googleRefreshToken)) {
      return NextResponse.json({ savedToDrive: false, layouts: nextLayouts });
    }

    const existing = await readDriveLayoutsFile(user.id).catch(() => []);
    const byId = new Map<string, SavedLayout>();
    for (const item of existing) {
      if (item?.id && !item.builtIn) byId.set(item.id, item);
    }
    for (const item of nextLayouts) {
      if (item?.id && !item.builtIn) byId.set(item.id, item);
    }
    const merged = Array.from(byId.values()).sort((a, b) =>
      (b.createdAt || "").localeCompare(a.createdAt || "")
    );

    const res = await upsertDriveLayoutsFile(user.id, merged);
    return NextResponse.json({ savedToDrive: res.saved, layouts: merged });
  } catch (err) {
    console.error("POST /api/layouts failed", err);
    return NextResponse.json({ error: "Failed to save layout" }, { status: 500 });
  }
}

export async function DELETE(request: Request) {
  try {
    const user = await getSessionUser();
    const body = (await request.json()) as { layoutId?: string; layouts?: SavedLayout[] };
    const nextLayouts = Array.isArray(body.layouts)
      ? body.layouts.filter((l) => l.id !== body.layoutId && !l.builtIn)
      : [];

    if (!user || (!user.googleAccessToken && !user.googleRefreshToken)) {
      return NextResponse.json({ savedToDrive: false, layouts: nextLayouts });
    }

    const existing = await readDriveLayoutsFile(user.id).catch(() => []);
    const source = existing.length > 0 ? existing : nextLayouts;
    const filtered = source.filter((l) => l.id !== body.layoutId && !l.builtIn);
    const res = await upsertDriveLayoutsFile(user.id, filtered);
    return NextResponse.json({ savedToDrive: res.saved, layouts: filtered });
  } catch (err) {
    console.error("DELETE /api/layouts failed", err);
    return NextResponse.json({ error: "Failed to delete layout" }, { status: 500 });
  }
}
