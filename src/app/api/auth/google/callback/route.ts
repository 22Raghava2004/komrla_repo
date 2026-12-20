import { NextResponse } from "next/server";
import { google } from "googleapis";
import { setSessionCookie } from "@/lib/auth";
import { createOAuth2Client, isGoogleOAuthConfigured } from "@/lib/googleSheets";
import { prisma } from "@/lib/prisma";

export async function GET(req: Request) {
  const url = new URL(req.url);
  const code = url.searchParams.get("code");
  if (!code || !isGoogleOAuthConfigured()) {
    return NextResponse.redirect(new URL("/?google_error=missing_code", req.url));
  }

  try {
    const client = createOAuth2Client();
    const { tokens } = await client.getToken(code);
    client.setCredentials(tokens);

    const oauth2 = google.oauth2({ version: "v2", auth: client });
    const userInfo = await oauth2.userinfo.get().catch(() => null);
    const email = userInfo?.data?.email?.trim().toLowerCase();

    if (!email) {
      return NextResponse.redirect(new URL("/?google_error=missing_email", req.url));
    }

    const user = await prisma.user.upsert({
      where: { email },
      create: {
        email,
        name: userInfo?.data?.name ?? null,
        googleAccessToken: tokens.access_token ?? null,
        googleRefreshToken: tokens.refresh_token ?? null,
        googleTokenExpiry: tokens.expiry_date ? new Date(tokens.expiry_date) : null,
      },
      update: {
        ...(userInfo?.data?.name ? { name: userInfo.data.name } : {}),
        googleAccessToken: tokens.access_token ?? null,
        ...(tokens.refresh_token ? { googleRefreshToken: tokens.refresh_token } : {}),
        googleTokenExpiry: tokens.expiry_date ? new Date(tokens.expiry_date) : null,
      },
    });

    await setSessionCookie({ id: user.id, email: user.email });
    return NextResponse.redirect(new URL("/?google_connected=1", req.url));
  } catch {
    return NextResponse.redirect(new URL("/?google_error=oauth_failed", req.url));
  }
}
