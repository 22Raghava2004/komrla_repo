import { NextResponse } from "next/server";
import { getSessionUser } from "@/lib/auth";
import { isGoogleOAuthConfigured } from "@/lib/googleSheets";
import { prisma } from "@/lib/prisma";

export async function GET() {
  const user = await getSessionUser();
  return NextResponse.json({
    signedIn: Boolean(user),
    googleOAuthConfigured: isGoogleOAuthConfigured(),
    googleConnected: Boolean(user?.googleRefreshToken || user?.googleAccessToken),
    googleEmail: user?.email ?? null,
    hasClientGeminiKey: Boolean(user?.clientGeminiApiKey),
    hasServerGeminiKey: Boolean(process.env.GEMINI_API_KEY),
  });
}

export async function POST(req: Request) {
  const user = await getSessionUser();
  if (!user) {
    return NextResponse.json(
      { error: "Please sign in with Google before updating personal settings." },
      { status: 401 }
    );
  }

  const body = (await req.json()) as {
    clientGeminiApiKey?: string | null;
    disconnectGoogle?: boolean;
  };

  await prisma.user.update({
    where: { id: user.id },
    data: {
      ...(body.clientGeminiApiKey !== undefined
        ? { clientGeminiApiKey: body.clientGeminiApiKey || null }
        : {}),
      ...(body.disconnectGoogle
        ? {
            googleAccessToken: null,
            googleRefreshToken: null,
            googleTokenExpiry: null,
          }
        : {}),
    },
  });

  return NextResponse.json({ ok: true });
}
