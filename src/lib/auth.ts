import crypto from "node:crypto";
import { cookies } from "next/headers";
import { prisma } from "@/lib/prisma";
import type { AccessRole, ShareConfig } from "@/types/sheet";

export const SESSION_COOKIE_NAME = "komarla_session";
const SESSION_MAX_AGE_SEC = 60 * 60 * 24 * 14; // 14 days

export interface SessionPayload {
  userId: string;
  email: string;
  exp: number;
}

function getSecret(): string {
  return process.env.SESSION_SECRET || "komarla-liveops-dev-session-secret-change-me";
}

function base64UrlEncode(input: string): string {
  return Buffer.from(input, "utf8").toString("base64url");
}

function base64UrlDecode(input: string): string {
  return Buffer.from(input, "base64url").toString("utf8");
}

export function signSessionToken(payload: Omit<SessionPayload, "exp">, ttlSec = SESSION_MAX_AGE_SEC): string {
  const full: SessionPayload = {
    userId: payload.userId,
    email: payload.email.trim().toLowerCase(),
    exp: Math.floor(Date.now() / 1000) + ttlSec,
  };
  const body = base64UrlEncode(JSON.stringify(full));
  const sig = crypto.createHmac("sha256", getSecret()).update(body).digest("base64url");
  return `${body}.${sig}`;
}

export function verifySessionToken(token: string | undefined | null): SessionPayload | null {
  if (!token || !token.includes(".")) return null;
  const [body, sig] = token.split(".");
  if (!body || !sig) return null;

  const expectedSig = crypto.createHmac("sha256", getSecret()).update(body).digest("base64url");
  const sigBuf = Buffer.from(sig);
  const expBuf = Buffer.from(expectedSig);
  if (sigBuf.length !== expBuf.length || !crypto.timingSafeEqual(sigBuf, expBuf)) {
    return null;
  }

  try {
    const parsed = JSON.parse(base64UrlDecode(body)) as SessionPayload;
    if (!parsed.userId || !parsed.email || parsed.exp < Math.floor(Date.now() / 1000)) {
      return null;
    }
    return parsed;
  } catch {
    return null;
  }
}

export async function getSessionUser() {
  const cookieStore = await cookies();
  const raw = cookieStore.get(SESSION_COOKIE_NAME)?.value;
  const payload = verifySessionToken(raw);
  if (!payload) return null;

  const user = await prisma.user.findUnique({
    where: { id: payload.userId },
  });
  return user || null;
}

export async function setSessionCookie(user: { id: string; email: string }) {
  const token = signSessionToken({ userId: user.id, email: user.email });
  const cookieStore = await cookies();
  const isHttps =
    Boolean(process.env.VERCEL) ||
    (process.env.GOOGLE_REDIRECT_URI || "").startsWith("https://");
  cookieStore.set(SESSION_COOKIE_NAME, token, {
    httpOnly: true,
    sameSite: "lax",
    secure: isHttps,
    path: "/",
    maxAge: SESSION_MAX_AGE_SEC,
  });
}

export async function clearSessionCookie() {
  const cookieStore = await cookies();
  cookieStore.delete(SESSION_COOKIE_NAME);
}

export function resolveWorkbookRole(params: {
  ownerEmail: string;
  shareConfig: ShareConfig;
  userEmail?: string | null;
  viaShareLink?: boolean;
}): AccessRole {
  const normalizedUser = params.userEmail?.trim().toLowerCase() || "";
  if (normalizedUser && params.ownerEmail.toLowerCase() === normalizedUser) {
    return "owner";
  }

  if (normalizedUser) {
    const invited = (params.shareConfig.people || []).find(
      (p) => p.email.trim().toLowerCase() === normalizedUser
    );
    if (invited) return invited.role;
  }

  if (params.viaShareLink && params.shareConfig.generalAccess === "anyone") {
    return params.shareConfig.linkRole || "viewer";
  }

  return null;
}

export function canEditRole(role: AccessRole): boolean {
  return role === "owner" || role === "editor";
}
