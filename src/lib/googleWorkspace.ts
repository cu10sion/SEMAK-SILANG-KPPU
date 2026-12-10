import * as XLSX from 'xlsx';
import {
  DriveFileSummary,
  DriveScanResult,
  MAX_COLS,
  MasterSheetData,
  ScannedXlsxFile,
  SheetTabInfo,
  XlsxRowData,
} from '../types/audit';

export class GoogleAuthExpiredError extends Error {
  constructor(
    message = 'Sesi log masuk Google telah tamat tempoh. Sila log masuk semula.'
  ) {
    super(message);
    this.name = 'GoogleAuthExpiredError';
  }
}

async function fetchGoogleJson<T>(
  url: string,
  accessToken: string,
  signal?: AbortSignal
): Promise<T> {
  const response = await fetch(url, {
    headers: {
      Authorization: `Bearer ${accessToken}`,
    },
    signal,
  });

  if (response.status === 401) {
    throw new GoogleAuthExpiredError();
  }

  if (!response.ok) {
    let errorMessage = `Ralat API Google (${response.status})`;
    try {
      const errData = await response.json();
      if (errData?.error?.message) {
        errorMessage = errData.error.message;
      }
    } catch {
      // Ignore parse error
    }
    throw new Error(errorMessage);
  }

  return response.json() as Promise<T>;
}

async function fetchGoogleArrayBuffer(
  url: string,
  accessToken: string,
  signal?: AbortSignal
): Promise<ArrayBuffer> {
  const response = await fetch(url, {
    headers: {
      Authorization: `Bearer ${accessToken}`,
    },
    signal,
  });

  if (response.status === 401) {
    throw new GoogleAuthExpiredError();
  }

  if (!response.ok) {
    throw new Error(`Gagal memuat turun fail (.xlsx) — Kod ${response.status}`);
  }

  return response.arrayBuffer();
}

export function extractGoogleId(input: string): string {
  const trimmed = input.trim();
  if (!trimmed) return '';

  const docMatch = trimmed.match(/\/d\/([a-zA-Z0-9_-]{10,})/);
  if (docMatch) return docMatch[1];

  const folderMatch = trimmed.match(/\/folders\/([a-zA-Z0-9_-]{10,})/);
  if (folderMatch) return folderMatch[1];

  const queryMatch = trimmed.match(/[?&]id=([a-zA-Z0-9_-]{10,})/);
  if (queryMatch) return queryMatch[1];

  return trimmed.replace(/[^a-zA-Z0-9_-]/g, '');
}

function escapeDriveQueryString(val: string): string {
  return val.replace(/\\/g, '\\\\').replace(/'/g, "\\'");
}

export function padRowToAP(row: unknown[]): string[] {
  const cols: string[] = [];
  for (let i = 0; i < MAX_COLS; i++) {
    const raw = row[i];
    cols.push(raw === undefined || raw === null ? '' : String(raw).trim());
  }
  return cols;
}

export async function listSpreadsheets(
  accessToken: string,
  searchQuery = ''
): Promise<DriveFileSummary[]> {
  const filters = [
    "mimeType = 'application/vnd.google-apps.spreadsheet'",
    'trashed = false',
  ];
  if (searchQuery.trim()) {
    filters.push(
      `name contains '${escapeDriveQueryString(searchQuery.trim())}'`
    );
  }

  const params = new URLSearchParams({
    q: filters.join(' and '),
    fields: 'files(id,name,mimeType,webViewLink,modifiedTime,parents)',
    orderBy: 'modifiedTime desc',
    pageSize: '40',
    includeItemsFromAllDrives: 'true',
    supportsAllDrives: 'true',
  });

  const data = await fetchGoogleJson<{ files?: DriveFileSummary[] }>(
    `https://www.googleapis.com/drive/v3/files?${params.toString()}`,
    accessToken
  );

  return data.files ?? [];
}

export async function listDriveFolders(
  accessToken: string,
  options: {
    parentId?: string;
    searchQuery?: string;
    sharedWithMe?: boolean;
  } = {}
): Promise<DriveFileSummary[]> {
  const filters = [
    "mimeType = 'application/vnd.google-apps.folder'",
    'trashed = false',
  ];

  if (options.searchQuery?.trim()) {
    filters.push(
      `name contains '${escapeDriveQueryString(options.searchQuery.trim())}'`
    );
  } else if (options.sharedWithMe) {
    filters.push('sharedWithMe = true');
  } else {
    const parent = options.parentId || 'root';
    filters.push(`'${escapeDriveQueryString(parent)}' in parents`);
  }

  const params = new URLSearchParams({
    q: filters.join(' and '),
    fields: 'files(id,name,mimeType,webViewLink,modifiedTime,parents)',
    orderBy: 'name',
    pageSize: '100',
    includeItemsFromAllDrives: 'true',
    supportsAllDrives: 'true',
  });

  const data = await fetchGoogleJson<{ files?: DriveFileSummary[] }>(
    `https://www.googleapis.com/drive/v3/files?${params.toString()}`,
    accessToken
  );

  return data.files ?? [];
}

export async function getFolderMetadata(
  accessToken: string,
  folderId: string
): Promise<DriveFileSummary> {
  if (folderId === 'root') {
    return {
      id: 'root',
      name: 'My Drive',
      mimeType: 'application/vnd.google-apps.folder',
      webViewLink: 'https://drive.google.com/drive/my-drive',
    };
  }

  const params = new URLSearchParams({
    fields: 'id,name,mimeType,webViewLink,modifiedTime,parents',
    supportsAllDrives: 'true',
  });

  const file = await fetchGoogleJson<DriveFileSummary>(
    `https://www.googleapis.com/drive/v3/files/${encodeURIComponent(
      folderId
    )}?${params.toString()}`,
    accessToken
  );

  if (file.mimeType !== 'application/vnd.google-apps.folder') {
    throw new Error(
      `ID yang dipilih ("${file.name}") bukan folder Google Drive.`
    );
  }

  return file;
}

export async function getSpreadsheetMetadata(
  accessToken: string,
  spreadsheetId: string
): Promise<{
  spreadsheetId: string;
  title: string;
  url: string;
  tabs: SheetTabInfo[];
}> {
  const params = new URLSearchParams({
    fields:
      'spreadsheetId,spreadsheetUrl,properties.title,sheets(properties(sheetId,title,gridProperties(rowCount,columnCount)))',
  });

  const data = await fetchGoogleJson<{
    spreadsheetId: string;
    spreadsheetUrl?: string;
    properties?: { title?: string };
    sheets?: Array<{
      properties?: {
        sheetId?: number;
        title?: string;
        gridProperties?: { rowCount?: number; columnCount?: number };
      };
    }>;
  }>(
    `https://sheets.googleapis.com/v4/spreadsheets/${encodeURIComponent(
      spreadsheetId
    )}?${params.toString()}`,
    accessToken
  );

  const tabs: SheetTabInfo[] = (data.sheets ?? []).map((s, idx) => ({
    sheetId: s.properties?.sheetId ?? idx,
    title: s.properties?.title ?? `Sheet${idx + 1}`,
    rowCount: s.properties?.gridProperties?.rowCount ?? 0,
    columnCount: s.properties?.gridProperties?.columnCount ?? 0,
  }));

  return {
    spreadsheetId: data.spreadsheetId,
    title: data.properties?.title ?? 'Tanpa Tajuk',
    url:
      data.spreadsheetUrl ??
      `https://docs.google.com/spreadsheets/d/${spreadsheetId}/edit`,
    tabs,
  };
}

export async function getSheetValuesAP(
  accessToken: string,
  spreadsheetId: string,
  tabTitle: string
): Promise<string[][]> {
  const escapedTab = tabTitle.replace(/'/g, "''");
  const range = `'${escapedTab}'!A:P`;
  const params = new URLSearchParams({
    valueRenderOption: 'FORMATTED_VALUE',
    dateTimeRenderOption: 'FORMATTED_STRING',
  });

  const data = await fetchGoogleJson<{ values?: string[][] }>(
    `https://sheets.googleapis.com/v4/spreadsheets/${encodeURIComponent(
      spreadsheetId
    )}/values/${encodeURIComponent(range)}?${params.toString()}`,
    accessToken
  );

  return (data.values ?? []).map((row) => padRowToAP(row));
}

export async function loadMasterSpreadsheet(
  accessToken: string,
  spreadsheetId: string,
  preferredTab?: string
): Promise<MasterSheetData> {
  const meta = await getSpreadsheetMetadata(accessToken, spreadsheetId);
  if (meta.tabs.length === 0) {
    throw new Error('Google Sheet ini tidak mempunyai sebarang tab helaian.');
  }

  const selectedTab =
    preferredTab && meta.tabs.some((t) => t.title === preferredTab)
      ? preferredTab
      : meta.tabs[0].title;

  const rawRows = await getSheetValuesAP(
    accessToken,
    meta.spreadsheetId,
    selectedTab
  );

  return {
    spreadsheetId: meta.spreadsheetId,
    title: meta.title,
    url: meta.url,
    tabs: meta.tabs,
    selectedTab,
    rawRows,
  };
}

export interface ScanProgress {
  foldersScanned: number;
  xlsxFilesFound: number;
  xlsxFilesParsed: number;
  totalRowsRead: number;
  currentPath: string;
}

interface RawDriveListItem {
  id: string;
  name: string;
  mimeType: string;
  webViewLink?: string;
  modifiedTime?: string;
  size?: string;
  shortcutDetails?: {
    targetId?: string;
    targetMimeType?: string;
  };
}

function isExcelFile(name: string, mimeType: string): boolean {
  const lower = name.toLowerCase();
  return (
    lower.endsWith('.xlsx') ||
    lower.endsWith('.xlsm') ||
    lower.endsWith('.xls') ||
    mimeType ===
      'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet' ||
    mimeType === 'application/vnd.ms-excel'
  );
}

function parseXlsxBuffer(
  buffer: ArrayBuffer,
  meta: {
    fileId: string;
    fileName: string;
    folderPath: string;
    webViewLink?: string;
  }
): { sheetNames: string[]; rows: XlsxRowData[] } {
  const workbook = XLSX.read(buffer, { type: 'array' });
  const rows: XlsxRowData[] = [];

  for (const sheetName of workbook.SheetNames) {
    const worksheet = workbook.Sheets[sheetName];
    if (!worksheet) continue;

    const matrix = XLSX.utils.sheet_to_json<unknown[]>(worksheet, {
      header: 1,
      defval: '',
      raw: false,
    });

    matrix.forEach((rawRow, idx) => {
      const cols = padRowToAP(Array.isArray(rawRow) ? rawRow : []);
      const hasAnyContent = cols.some((c) => c !== '');
      if (!hasAnyContent) return;

      rows.push({
        fileId: meta.fileId,
        fileName: meta.fileName,
        folderPath: meta.folderPath,
        webViewLink: meta.webViewLink,
        xlsxSheetName: sheetName,
        rowNumber: idx + 1,
        cols,
      });
    });
  }

  return {
    sheetNames: workbook.SheetNames,
    rows,
  };
}

export async function scanDriveXlsxRecursive(
  accessToken: string,
  rootFolderId: string,
  onProgress?: (progress: ScanProgress) => void,
  signal?: AbortSignal
): Promise<DriveScanResult> {
  const rootMeta = await getFolderMetadata(accessToken, rootFolderId);

  const visitedFolders = new Set<string>();
  const folderQueue: Array<{
    id: string;
    name: string;
    path: string;
    depth: number;
  }> = [
    {
      id: rootMeta.id,
      name: rootMeta.name,
      path: rootMeta.name,
      depth: 0,
    },
  ];

  const pendingXlsxFiles: Array<{
    id: string;
    name: string;
    folderPath: string;
    folderId: string;
    depth: number;
    webViewLink?: string;
    modifiedTime?: string;
    sizeBytes?: number;
  }> = [];

  let foldersScanned = 0;
  let totalFilesFound = 0;

  while (folderQueue.length > 0) {
    if (signal?.aborted) {
      throw new DOMException('Imbasan dibatalkan oleh pengguna.', 'AbortError');
    }

    const current = folderQueue.shift()!;
    if (visitedFolders.has(current.id)) continue;
    visitedFolders.add(current.id);

    foldersScanned++;
    onProgress?.({
      foldersScanned,
      xlsxFilesFound: pendingXlsxFiles.length,
      xlsxFilesParsed: 0,
      totalRowsRead: 0,
      currentPath: current.path,
    });

    let pageToken: string | undefined;

    do {
      if (signal?.aborted) {
        throw new DOMException(
          'Imbasan dibatalkan oleh pengguna.',
          'AbortError'
        );
      }

      const params = new URLSearchParams({
        q: `'${escapeDriveQueryString(current.id)}' in parents and trashed = false`,
        fields:
          'nextPageToken,files(id,name,mimeType,webViewLink,modifiedTime,size,shortcutDetails(targetId,targetMimeType))',
        pageSize: '1000',
        orderBy: 'folder,name',
        includeItemsFromAllDrives: 'true',
        supportsAllDrives: 'true',
      });
      if (pageToken) {
        params.set('pageToken', pageToken);
      }

      const page = await fetchGoogleJson<{
        nextPageToken?: string;
        files?: RawDriveListItem[];
      }>(
        `https://www.googleapis.com/drive/v3/files?${params.toString()}`,
        accessToken,
        signal
      );

      for (const raw of page.files ?? []) {
        const isShortcut =
          raw.mimeType === 'application/vnd.google-apps.shortcut';
        const effectiveId =
          isShortcut && raw.shortcutDetails?.targetId
            ? raw.shortcutDetails.targetId
            : raw.id;
        const effectiveMime =
          isShortcut && raw.shortcutDetails?.targetMimeType
            ? raw.shortcutDetails.targetMimeType
            : raw.mimeType;

        if (effectiveMime === 'application/vnd.google-apps.folder') {
          if (!visitedFolders.has(effectiveId)) {
            folderQueue.push({
              id: effectiveId,
              name: raw.name,
              path: `${current.path} / ${raw.name}`,
              depth: current.depth + 1,
            });
          }
        } else {
          totalFilesFound++;
          if (isExcelFile(raw.name, effectiveMime)) {
            pendingXlsxFiles.push({
              id: effectiveId,
              name: raw.name,
              folderPath: current.path,
              folderId: current.id,
              depth: current.depth + 1,
              webViewLink: raw.webViewLink,
              modifiedTime: raw.modifiedTime,
              sizeBytes: raw.size ? Number(raw.size) : undefined,
            });
          }
        }
      }

      pageToken = page.nextPageToken;
    } while (pageToken);
  }

  // Download and parse each discovered .xlsx file
  const xlsxFiles: ScannedXlsxFile[] = [];
  let totalRowsRead = 0;

  for (let i = 0; i < pendingXlsxFiles.length; i++) {
    if (signal?.aborted) {
      throw new DOMException('Imbasan dibatalkan oleh pengguna.', 'AbortError');
    }

    const file = pendingXlsxFiles[i];
    onProgress?.({
      foldersScanned,
      xlsxFilesFound: pendingXlsxFiles.length,
      xlsxFilesParsed: i,
      totalRowsRead,
      currentPath: `${file.folderPath} / ${file.name}`,
    });

    try {
      const buffer = await fetchGoogleArrayBuffer(
        `https://www.googleapis.com/drive/v3/files/${encodeURIComponent(
          file.id
        )}?alt=media&supportsAllDrives=true`,
        accessToken,
        signal
      );

      const parsed = parseXlsxBuffer(buffer, {
        fileId: file.id,
        fileName: file.name,
        folderPath: file.folderPath,
        webViewLink: file.webViewLink,
      });

      totalRowsRead += parsed.rows.length;
      xlsxFiles.push({
        ...file,
        sheetNames: parsed.sheetNames,
        rows: parsed.rows,
      });
    } catch (err) {
      if (err instanceof GoogleAuthExpiredError) {
        throw err;
      }
      if (err instanceof DOMException && err.name === 'AbortError') {
        throw err;
      }
      xlsxFiles.push({
        ...file,
        sheetNames: [],
        rows: [],
        parseError:
          err instanceof Error ? err.message : 'Gagal membaca fail .xlsx',
      });
    }
  }

  onProgress?.({
    foldersScanned,
    xlsxFilesFound: pendingXlsxFiles.length,
    xlsxFilesParsed: pendingXlsxFiles.length,
    totalRowsRead,
    currentPath: rootMeta.name,
  });

  return {
    rootFolder: {
      id: rootMeta.id,
      name: rootMeta.name,
      webViewLink: rootMeta.webViewLink,
    },
    xlsxFiles,
    totalFoldersScanned: foldersScanned,
    totalFilesFound,
    scannedAt: new Date().toISOString(),
  };
}
