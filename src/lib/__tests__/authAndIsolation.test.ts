import { describe, expect, it } from "vitest";
import {
  canEditRole,
  resolveWorkbookRole,
  signSessionToken,
  verifySessionToken,
} from "../auth";
import type { ShareConfig } from "../../types/sheet";

describe("Signed Session Cookie Tokens", () => {
  it("signs and verifies a valid session payload", () => {
    const token = signSessionToken({ userId: "u_123", email: "Owner@Komarla.com" });
    const parsed = verifySessionToken(token);
    expect(parsed).not.toBeNull();
    expect(parsed?.userId).toBe("u_123");
    expect(parsed?.email).toBe("owner@komarla.com");
    expect(parsed?.exp).toBeGreaterThan(Math.floor(Date.now() / 1000));
  });

  it("rejects tampered tokens", () => {
    const token = signSessionToken({ userId: "u_123", email: "owner@komarla.com" });
    const [b64, sig] = token.split(".");
    const tamperedPayload = Buffer.from(
      JSON.stringify({ userId: "u_999", email: "hacker@evil.com", exp: Date.now() + 60_000 })
    ).toString("base64url");
    expect(verifySessionToken(`${tamperedPayload}.${sig}`)).toBeNull();
    expect(verifySessionToken(`${b64}.wrongsig`)).toBeNull();
    expect(verifySessionToken("malformed")).toBeNull();
    expect(verifySessionToken(null)).toBeNull();
  });

  it("rejects expired tokens", () => {
    const expiredToken = signSessionToken({ userId: "u_123", email: "owner@komarla.com" }, -10);
    expect(verifySessionToken(expiredToken)).toBeNull();
  });
});

describe("Workbook Access Control & Share Role Enforcement", () => {
  const baseShare: ShareConfig = {
    generalAccess: "restricted",
    linkRole: "viewer",
    owner: { name: "Owner", email: "owner@komarla.com" },
    people: [
      { name: "Manager", email: "manager@komarla.com", role: "editor" },
      { name: "Auditor", email: "auditor@komarla.com", role: "viewer" },
      { name: "QA", email: "qa@komarla.com", role: "commenter" },
    ],
  };

  it("assigns owner full edit permissions", () => {
    const role = resolveWorkbookRole({
      ownerEmail: "owner@komarla.com",
      shareConfig: baseShare,
      userEmail: "OWNER@KOMARLA.COM",
    });
    expect(role).toBe("owner");
    expect(canEditRole(role)).toBe(true);
  });

  it("grants editor write access and blocks viewer/commenter edits", () => {
    const editorRole = resolveWorkbookRole({
      ownerEmail: "owner@komarla.com",
      shareConfig: baseShare,
      userEmail: "manager@komarla.com",
    });
    const viewerRole = resolveWorkbookRole({
      ownerEmail: "owner@komarla.com",
      shareConfig: baseShare,
      userEmail: "auditor@komarla.com",
    });
    const commenterRole = resolveWorkbookRole({
      ownerEmail: "owner@komarla.com",
      shareConfig: baseShare,
      userEmail: "qa@komarla.com",
    });

    expect(editorRole).toBe("editor");
    expect(canEditRole(editorRole)).toBe(true);
    expect(viewerRole).toBe("viewer");
    expect(canEditRole(viewerRole)).toBe(false);
    expect(commenterRole).toBe("commenter");
    expect(canEditRole(commenterRole)).toBe(false);
  });

  it("isolates private workbooks from strangers even with share link when restricted", () => {
    expect(
      resolveWorkbookRole({
        ownerEmail: "owner@komarla.com",
        shareConfig: baseShare,
        userEmail: "stranger@other.com",
        viaShareLink: true,
      })
    ).toBeNull();
    expect(
      resolveWorkbookRole({
        ownerEmail: "owner@komarla.com",
        shareConfig: baseShare,
        userEmail: null,
        viaShareLink: true,
      })
    ).toBeNull();
  });

  it("permits Anyone-with-link access only when viaShareLink is true", () => {
    const linkShare: ShareConfig = {
      ...baseShare,
      generalAccess: "anyone",
      linkRole: "viewer",
    };
    expect(
      resolveWorkbookRole({
        ownerEmail: "owner@komarla.com",
        shareConfig: linkShare,
        userEmail: "stranger@other.com",
        viaShareLink: false,
      })
    ).toBeNull();
    const linkRole = resolveWorkbookRole({
      ownerEmail: "owner@komarla.com",
      shareConfig: linkShare,
      userEmail: null,
      viaShareLink: true,
    });
    expect(linkRole).toBe("viewer");
    expect(canEditRole(linkRole)).toBe(false);
  });
});
