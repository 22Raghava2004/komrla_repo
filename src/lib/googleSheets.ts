import { google } from "googleapis";
import * as XLSX from "xlsx";
import { prisma } from "@/lib/prisma";
import { colIdxToLetters } from "@/lib/formulaEngine";
import { normalizeBannerMatrix } from "@/lib/studioEngine";
import type { ColumnDef, ShareConfig, SheetRow, StudioReportState } from "@/types/sheet";

const SCOPES = [
  "https://www.googleapis.com/auth/userinfo.email",
  "https://www.googleapis.com/auth/userinfo.profile",
  "https://www.googleapis.com/auth/drive.file",
  "https://www.googleapis.com/auth/drive.readonly",
  "https://www.googleapis.com/auth/spreadsheets",
];

export function isGoogleOAuthConfigured(): boolean {
  const id = (process.env.GOOGLE_CLIENT_ID || "").trim();
  const secret = (process.env.GOOGLE_CLIENT_SECRET || "").trim();
  if (!id || !secret) return false;
  if (
    id.startsWith("your-") ||
    id.includes("your-client-id") ||
    secret.startsWith("your-") ||
    secret.includes("your-client-secret")
  ) {
    return false;
  }
  return id.endsWith(".apps.googleusercontent.com");
}

export function createOAuth2Client() {
  const defaultRedirect = process.env.VERCEL_PROJECT_PRODUCTION_URL
    ? `https://${process.env.VERCEL_PROJECT_PRODUCTION_URL}/api/auth/google/callback`
    : "http://localhost:3000/api/auth/google/callback";
  return new google.auth.OAuth2(
    process.env.GOOGLE_CLIENT_ID,
    process.env.GOOGLE_CLIENT_SECRET,
    (process.env.GOOGLE_REDIRECT_URI || "").trim() || defaultRedirect
  );
}

export function getGoogleAuthUrl(): string {
  const client = createOAuth2Client();
  return client.generateAuthUrl({
    access_type: "offline",
    prompt: "consent",
    scope: SCOPES,
  });
}

export async function getAuthedGoogleClientForUser(userId: string) {
  if (!isGoogleOAuthConfigured()) return null;
  const user = await prisma.user.findUnique({ where: { id: userId } });
  if (!user?.googleRefreshToken && !user?.googleAccessToken) return null;

  const client = createOAuth2Client();
  client.setCredentials({
    access_token: user.googleAccessToken ?? undefined,
    refresh_token: user.googleRefreshToken ?? undefined,
    expiry_date: user.googleTokenExpiry ? user.googleTokenExpiry.getTime() : undefined,
  });

  client.on("tokens", async (tokens) => {
    await prisma.user.update({
      where: { id: userId },
      data: {
        googleAccessToken: tokens.access_token ?? undefined,
        ...(tokens.refresh_token ? { googleRefreshToken: tokens.refresh_token } : {}),
        googleTokenExpiry: tokens.expiry_date ? new Date(tokens.expiry_date) : undefined,
      },
    });
  });

  return client;
}

export interface DriveFolderDTO {
  id: string;
  name: string;
  parentId: string;
  modifiedTime: string;
}

export interface DriveFileDTO {
  id: string;
  name: string;
  mimeType: string;
  isGoogleSheet: boolean;
  modifiedTime: string;
  webViewLink: string;
  folderId: string;
  folderName: string;
  hasSavedReport?: boolean;
}

export interface DriveReportSidecar {
  version: number;
  sourceFileId: string;
  fileName?: string;
  updatedAt: string;
  tabsByName: Record<string, StudioReportState>;
}

export async function listDriveWorkspace(
  userId: string,
  options?: { folderId?: string; query?: string }
): Promise<{
  folders: DriveFolderDTO[];
  files: DriveFileDTO[];
} | null> {
  const auth = await getAuthedGoogleClientForUser(userId);
  if (!auth) return null;
  const drive = google.drive({ version: "v3", auth });

  const folderId =
    (options?.folderId || "root").replace(/[^a-zA-Z0-9_-]/g, "") || "root";
  const searchQ = (options?.query || "").trim().replace(/'/g, "");

  const fileMimeClause =
    "(mimeType='application/vnd.google-apps.spreadsheet' or mimeType='application/vnd.openxmlformats-officedocument.spreadsheetml.sheet' or mimeType='application/vnd.ms-excel' or mimeType='text/csv')";

  const foldersQ = searchQ
    ? `name contains '${searchQ}' and mimeType='application/vnd.google-apps.folder' and trashed=false`
    : `'${folderId}' in parents and mimeType='application/vnd.google-apps.folder' and trashed=false`;

  const filesQ = searchQ
    ? `name contains '${searchQ}' and ${fileMimeClause} and trashed=false`
    : `'${folderId}' in parents and ${fileMimeClause} and trashed=false`;

  const [foldersRes, filesRes, reportsRes] = await Promise.all([
    drive.files.list({
      q: foldersQ,
      fields: "files(id, name, parents, modifiedTime)",
      orderBy: "name",
      pageSize: 200,
    }),
    drive.files.list({
      q: filesQ,
      fields: "files(id, name, mimeType, modifiedTime, webViewLink, parents)",
      orderBy: "modifiedTime desc",
      pageSize: 200,
    }),
    drive.files
      .list({
        q: "appProperties has { key='kind' and value='komarla-report' } and trashed=false",
        fields: "files(id, name, appProperties)",
        pageSize: 200,
      })
      .catch(() => ({ data: { files: [] } })),
  ]);

  const reportSourceIds = new Set(
    (reportsRes.data.files || [])
      .map((rf) => rf.appProperties?.sourceFileId)
      .filter((sid): sid is string => Boolean(sid))
  );

  const folders: DriveFolderDTO[] = (foldersRes.data.files || [])
    .filter((f) => Boolean(f.id && f.name))
    .map((f) => ({
      id: f.id!,
      name: f.name!,
      parentId: folderId,
      modifiedTime: f.modifiedTime || "",
    }));

  const files: DriveFileDTO[] = (filesRes.data.files || [])
    .filter((f) => Boolean(f.id && f.name))
    .map((f) => {
      const mimeType = f.mimeType || "application/vnd.google-apps.spreadsheet";
      return {
        id: f.id!,
        name: f.name!,
        mimeType,
        isGoogleSheet: mimeType === "application/vnd.google-apps.spreadsheet",
        modifiedTime: f.modifiedTime || "",
        webViewLink: f.webViewLink || "",
        folderId,
        folderName: folderId === "root" ? "My Drive" : "Folder",
        hasSavedReport: reportSourceIds.has(f.id!),
      };
    });

  return { folders, files };
}

export async function listDriveSpreadsheets(userId: string) {
  const ws = await listDriveWorkspace(userId);
  return ws ? ws.files : null;
}

export async function createDriveFolder(params: {
  userId: string;
  name: string;
  parentId?: string;
}): Promise<DriveFolderDTO> {
  const auth = await getAuthedGoogleClientForUser(params.userId);
  if (!auth) throw new Error("Google account not connected.");
  const drive = google.drive({ version: "v3", auth });
  const cleanName = params.name.trim() || "New Folder";
  const parentId =
    params.parentId && params.parentId !== "root" ? params.parentId : undefined;

  const res = await drive.files.create({
    requestBody: {
      name: cleanName,
      mimeType: "application/vnd.google-apps.folder",
      ...(parentId ? { parents: [parentId] } : {}),
    },
    fields: "id, name, parents, modifiedTime",
  });

  return {
    id: res.data.id || "",
    name: res.data.name || cleanName,
    parentId: res.data.parents?.[0] || "root",
    modifiedTime: res.data.modifiedTime || new Date().toISOString(),
  };
}

export async function createGoogleSpreadsheetInFolder(params: {
  userId: string;
  title: string;
  folderId?: string;
  tabs: { name: string; columns: ColumnDef[]; rows: SheetRow[] }[];
}): Promise<{
  spreadsheetId: string;
  fileName: string;
  tabs: { name: string; columns: ColumnDef[]; rows: SheetRow[] }[];
}> {
  const auth = await getAuthedGoogleClientForUser(params.userId);
  if (!auth) throw new Error("Google account not connected.");
  const drive = google.drive({ version: "v3", auth });
  const sheetsApi = google.sheets({ version: "v4", auth });

  const cleanTitle =
    params.title.trim().replace(/\.(gsheet|xlsx|xls|csv)$/i, "") ||
    `Komarla_Sheet_${Date.now()}`;
  const parentId =
    params.folderId && params.folderId !== "root" ? params.folderId : undefined;

  const fileRes = await drive.files.create({
    requestBody: {
      name: cleanTitle,
      mimeType: "application/vnd.google-apps.spreadsheet",
      ...(parentId ? { parents: [parentId] } : {}),
    },
    fields: "id, name",
  });

  const spreadsheetId = fileRes.data.id;
  if (!spreadsheetId) {
    throw new Error("Google Drive did not return a spreadsheet ID.");
  }

  const tabs: { name: string; columns: ColumnDef[]; rows: SheetRow[] }[] = params.tabs.length
    ? params.tabs
    : [
        {
          name: "Sheet1",
          columns: [1, 2, 3, 4].map((n) => ({
            key: `col_${n - 1}`,
            label: `COL ${colIdxToLetters(n - 1)}`,
            type: "char" as const,
            width: 125,
          })),
          rows: [],
        },
      ];

  const meta = await sheetsApi.spreadsheets.get({
    spreadsheetId,
    includeGridData: false,
  });
  const firstSheetId = meta.data.sheets?.[0]?.properties?.sheetId ?? 0;

  const requests: Record<string, unknown>[] = [
    {
      updateSheetProperties: {
        properties: { sheetId: firstSheetId, title: tabs[0].name },
        fields: "title",
      },
    },
  ];

  for (let i = 1; i < tabs.length; i++) {
    requests.push({
      addSheet: {
        properties: { title: tabs[i].name },
      },
    });
  }

  await sheetsApi.spreadsheets.batchUpdate({
    spreadsheetId,
    requestBody: { requests },
  });

  for (const tab of tabs) {
    const visCols = tab.columns.filter((c) => !c.virtual);
    const values = [
      visCols.map((c) => c.label),
      ...tab.rows.map((r) => visCols.map((c) => r[c.key] ?? "")),
    ];
    await sheetsApi.spreadsheets.values.update({
      spreadsheetId,
      range: `'${tab.name.replace(/'/g, "''")}'!A1`,
      valueInputOption: "USER_ENTERED",
      requestBody: { values },
    });
  }

  return {
    spreadsheetId,
    fileName: `${cleanTitle}.gsheet`,
    tabs,
  };
}

export async function fetchDriveExcelAsTabs(
  userId: string,
  fileId: string,
  fallbackName = "Excel_Import.xlsx"
) {
  const auth = await getAuthedGoogleClientForUser(userId);
  if (!auth) throw new Error("Google account not connected.");
  const drive = google.drive({ version: "v3", auth });

  const [meta, media] = await Promise.all([
    drive.files.get({ fileId, fields: "name" }),
    drive.files.get(
      { fileId, alt: "media" },
      { responseType: "arraybuffer" }
    ),
  ]);

  const buf = Buffer.from(media.data as ArrayBuffer);
  const wb = XLSX.read(buf, { cellDates: true });
  const tabs = wb.SheetNames.map((name) => {
    const sheet = wb.Sheets[name];
    const matrix = XLSX.utils.sheet_to_json<(string | number | boolean)[]>(sheet, {
      header: 1,
      defval: "",
    });
    const { columns, rows } = normalizeBannerMatrix(matrix);
    return { name, columns, rows };
  });

  return {
    fileName: meta.data.name || fallbackName,
    tabs,
  };
}

export async function fetchGoogleSpreadsheet(userId: string, spreadsheetId: string) {
  const auth = await getAuthedGoogleClientForUser(userId);
  if (!auth) throw new Error("Google account not connected.");
  const sheetsApi = google.sheets({ version: "v4", auth });
  const meta = await sheetsApi.spreadsheets.get({
    spreadsheetId,
    includeGridData: false,
  });
  const fileName = `${meta.data.properties?.title || "Google_Sheet"}.gsheet`;
  const sheetList = meta.data.sheets || [];

  const tabs: { name: string; columns: ColumnDef[]; rows: SheetRow[] }[] = [];
  for (const s of sheetList) {
    const title = s.properties?.title || "Sheet1";
    const valRes = await sheetsApi.spreadsheets.values.get({
      spreadsheetId,
      range: `'${title.replace(/'/g, "''")}'!A1:Z1000`,
    });
    const values = valRes.data.values || [];
    const { columns, rows } = normalizeBannerMatrix(values);
    tabs.push({ name: title, columns, rows });
  }

  return { fileName, tabs };
}

export async function pushTabToGoogleSheet(params: {
  userId: string;
  spreadsheetId: string;
  sheetName: string;
  columns: ColumnDef[];
  rows: SheetRow[];
}) {
  const auth = await getAuthedGoogleClientForUser(params.userId);
  if (!auth) return { synced: false, reason: "Google account not connected" };
  const sheetsApi = google.sheets({ version: "v4", auth });
  const visCols = params.columns.filter((c) => !c.virtual);
  const values = [
    visCols.map((c) => c.label),
    ...params.rows.map((r) => visCols.map((c) => r[c.key] ?? "")),
  ];
  await sheetsApi.spreadsheets.values.update({
    spreadsheetId: params.spreadsheetId,
    range: `'${params.sheetName.replace(/'/g, "''")}'!A1`,
    valueInputOption: "USER_ENTERED",
    requestBody: { values },
  });
  return { synced: true };
}

async function findDriveReportSidecarFile(
  drive: ReturnType<typeof google.drive>,
  sourceFileId: string
) {
  const safeId = sourceFileId.replace(/[^a-zA-Z0-9_-]/g, "");
  if (!safeId) return null;
  const res = await drive.files.list({
    q: `appProperties has { key='kind' and value='komarla-report' } and appProperties has { key='sourceFileId' and value='${safeId}' } and trashed=false`,
    fields: "files(id, name, parents, modifiedTime)",
    pageSize: 5,
  });
  return res.data.files?.[0] || null;
}

export async function readDriveReportSidecar(
  userId: string,
  sourceFileId: string
): Promise<DriveReportSidecar | null> {
  const auth = await getAuthedGoogleClientForUser(userId);
  if (!auth) return null;
  const drive = google.drive({ version: "v3", auth });
  const sidecarFile = await findDriveReportSidecarFile(drive, sourceFileId);
  if (!sidecarFile?.id) return null;

  const media = await drive.files.get(
    { fileId: sidecarFile.id, alt: "media" },
    { responseType: "text" }
  );
  const raw =
    typeof media.data === "string" ? media.data : JSON.stringify(media.data);
  const parsed = JSON.parse(raw) as DriveReportSidecar;
  if (!parsed || typeof parsed.tabsByName !== "object") return null;
  return parsed;
}

export async function upsertDriveReportSidecar(params: {
  userId: string;
  sourceFileId: string;
  fileName: string;
  sidecar: DriveReportSidecar;
}): Promise<{ saved: boolean; driveFileId?: string; reason?: string }> {
  const auth = await getAuthedGoogleClientForUser(params.userId);
  if (!auth) return { saved: false, reason: "Google account not connected" };
  const drive = google.drive({ version: "v3", auth });

  const existing = await findDriveReportSidecarFile(drive, params.sourceFileId);
  const jsonBody = JSON.stringify(params.sidecar, null, 2);

  if (existing?.id) {
    await drive.files.update({
      fileId: existing.id,
      media: { mimeType: "application/json", body: jsonBody },
      fields: "id",
    });
    return { saved: true, driveFileId: existing.id };
  }

  const srcMeta = await drive.files
    .get({ fileId: params.sourceFileId, fields: "name, parents" })
    .catch(() => null);
  const baseTitle = (srcMeta?.data.name || params.fileName || "Sheet").replace(
    /\.(gsheet|xlsx|xls|csv)$/i,
    ""
  );
  const reportFileName = `${baseTitle}.komarla-report.json`;
  const parents = srcMeta?.data.parents?.length ? srcMeta.data.parents : undefined;

  const created = await drive.files.create({
    requestBody: {
      name: reportFileName,
      mimeType: "application/json",
      ...(parents ? { parents } : {}),
      appProperties: {
        kind: "komarla-report",
        sourceFileId: params.sourceFileId,
      },
    },
    media: { mimeType: "application/json", body: jsonBody },
    fields: "id",
  });
  return { saved: true, driveFileId: created.data.id || undefined };
}

export async function syncShareToGoogleDrive(
  userId: string,
  spreadsheetId: string,
  config: ShareConfig
) {
  const auth = await getAuthedGoogleClientForUser(userId);
  if (!auth) return { synced: false, reason: "Google account not connected" };
  const drive = google.drive({ version: "v3", auth });

  if (config.generalAccess === "anyone") {
    await drive.permissions.create({
      fileId: spreadsheetId,
      requestBody: {
        type: "anyone",
        role:
          config.linkRole === "editor"
            ? "writer"
            : config.linkRole === "commenter"
            ? "commenter"
            : "reader",
      },
    });
  }

  for (const person of config.people) {
    if (!person.email.includes("@")) continue;
    await drive.permissions.create({
      fileId: spreadsheetId,
      sendNotificationEmail: false,
      requestBody: {
        type: "user",
        emailAddress: person.email,
        role:
          person.role === "editor"
            ? "writer"
            : person.role === "commenter"
            ? "commenter"
            : "reader",
      },
    });
  }

  return { synced: true };
}
