import { DriveFileItem } from '../types/normalizer';

export const DEFAULT_DRIVE_FOLDER_URL =
  'https://drive.google.com/drive/folders/1nu7S3Z7ZZ4VXTTt3qLdoQmbAGb-anw-P';

const FOLDER_MIME = 'application/vnd.google-apps.folder';
const GSHEET_MIME = 'application/vnd.google-apps.spreadsheet';
const XLSX_MIME =
  'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet';

export function extractDriveFolderId(urlOrId: string): string {
  const trimmed = urlOrId.trim();
  const folderMatch = trimmed.match(/\/folders\/([A-Za-z0-9_-]+)/);
  if (folderMatch) return folderMatch[1];
  const idParamMatch = trimmed.match(/[?&]id=([A-Za-z0-9_-]+)/);
  if (idParamMatch) return idParamMatch[1];
  return trimmed;
}

function isSupportedFile(name: string, mimeType: string): boolean {
  if (mimeType === GSHEET_MIME) return true;
  const low = name.toLowerCase();
  return low.endsWith('.csv') || low.endsWith('.xlsx') || low.endsWith('.xls');
}

interface DriveApiListResponse {
  files?: Array<{
    id: string;
    name: string;
    mimeType: string;
    size?: string;
    modifiedTime?: string;
  }>;
  nextPageToken?: string;
  error?: { message?: string };
}

async function listFolderPage(
  folderId: string,
  accessToken: string,
  pageToken?: string
): Promise<DriveApiListResponse> {
  const params = new URLSearchParams({
    q: `'${folderId}' in parents and trashed = false`,
    fields: 'nextPageToken, files(id, name, mimeType, size, modifiedTime)',
    pageSize: '200',
    supportsAllDrives: 'true',
    includeItemsFromAllDrives: 'true',
    orderBy: 'folder,name',
  });
  if (pageToken) params.set('pageToken', pageToken);

  const res = await fetch(
    `https://www.googleapis.com/drive/v3/files?${params.toString()}`,
    {
      headers: { Authorization: `Bearer ${accessToken}` },
    }
  );
  const data = (await res.json()) as DriveApiListResponse;
  if (!res.ok) {
    throw new Error(data.error?.message || `Erro HTTP ${res.status} ao listar pasta do Drive.`);
  }
  return data;
}

export async function listDriveFolderRecursive(
  rootFolderId: string,
  accessToken: string,
  maxDepth = 4
): Promise<DriveFileItem[]> {
  const results: DriveFileItem[] = [];
  const visited = new Set<string>();

  async function walk(folderId: string, pathPrefix: string, depth: number) {
    if (depth > maxDepth || visited.has(folderId)) return;
    visited.add(folderId);

    let pageToken: string | undefined;
    const subFolders: Array<{ id: string; path: string }> = [];

    do {
      const page = await listFolderPage(folderId, accessToken, pageToken);
      for (const f of page.files || []) {
        const isFolder = f.mimeType === FOLDER_MIME;
        const currentPath = pathPrefix ? `${pathPrefix}/${f.name}` : f.name;
        if (isFolder) {
          subFolders.push({ id: f.id, path: currentPath });
          results.push({
            id: f.id,
            name: f.name,
            mimeType: f.mimeType,
            modifiedTime: f.modifiedTime,
            folderPath: pathPrefix || 'Raiz',
            isFolder: true,
            isSupportedData: false,
            isGoogleSheet: false,
          });
        } else {
          results.push({
            id: f.id,
            name: f.name,
            mimeType: f.mimeType,
            size: f.size,
            modifiedTime: f.modifiedTime,
            folderPath: pathPrefix || 'Raiz',
            isFolder: false,
            isSupportedData: isSupportedFile(f.name, f.mimeType),
            isGoogleSheet: f.mimeType === GSHEET_MIME,
          });
        }
      }
      pageToken = page.nextPageToken;
    } while (pageToken);

    for (const sub of subFolders) {
      await walk(sub.id, sub.path, depth + 1);
    }
  }

  await walk(rootFolderId, '', 0);
  return results;
}

export async function downloadDriveFile(
  item: DriveFileItem,
  accessToken: string
): Promise<{ kind: 'csv'; text: string } | { kind: 'xlsx'; buffer: ArrayBuffer }> {
  if (item.isGoogleSheet) {
    const res = await fetch(
      `https://www.googleapis.com/drive/v3/files/${item.id}/export?mimeType=${encodeURIComponent(
        XLSX_MIME
      )}`,
      { headers: { Authorization: `Bearer ${accessToken}` } }
    );
    if (!res.ok) {
      throw new Error(`Falha ao exportar Planilha Google '${item.name}' (${res.status}).`);
    }
    return { kind: 'xlsx', buffer: await res.arrayBuffer() };
  }

  const res = await fetch(
    `https://www.googleapis.com/drive/v3/files/${item.id}?alt=media&supportsAllDrives=true`,
    { headers: { Authorization: `Bearer ${accessToken}` } }
  );
  if (!res.ok) {
    throw new Error(`Falha ao baixar arquivo '${item.name}' (${res.status}).`);
  }

  if (item.name.toLowerCase().endsWith('.csv')) {
    return { kind: 'csv', text: await res.text() };
  }
  return { kind: 'xlsx', buffer: await res.arrayBuffer() };
}
