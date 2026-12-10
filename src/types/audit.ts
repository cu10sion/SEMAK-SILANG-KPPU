export const COL_LETTERS = [
  'A', 'B', 'C', 'D', 'E', 'F', 'G', 'H',
  'I', 'J', 'K', 'L', 'M', 'N', 'O', 'P',
] as const;

export const MAX_COLS = 16; // Columns A through P

export interface DriveFileSummary {
  id: string;
  name: string;
  mimeType: string;
  webViewLink?: string;
  modifiedTime?: string;
  size?: string;
  parents?: string[];
}

export interface XlsxRowData {
  fileId: string;
  fileName: string;
  folderPath: string;
  webViewLink?: string;
  xlsxSheetName: string;
  rowNumber: number; // 1-based row inside the xlsx sheet
  cols: string[]; // Length 16 (A..P)
}

export interface ScannedXlsxFile {
  id: string;
  name: string;
  folderPath: string;
  folderId: string;
  depth: number;
  webViewLink?: string;
  modifiedTime?: string;
  sizeBytes?: number;
  sheetNames: string[];
  rows: XlsxRowData[];
  parseError?: string;
}

export interface DriveScanResult {
  rootFolder: {
    id: string;
    name: string;
    webViewLink?: string;
  };
  xlsxFiles: ScannedXlsxFile[];
  totalFoldersScanned: number;
  totalFilesFound: number;
  scannedAt: string;
}

export interface SheetTabInfo {
  sheetId: number;
  title: string;
  rowCount: number;
  columnCount: number;
}

export interface MasterSheetData {
  spreadsheetId: string;
  title: string;
  url: string;
  tabs: SheetTabInfo[];
  selectedTab: string;
  /** Rows sliced/padded to columns A..P (16 columns) */
  rawRows: string[][];
}

export interface CrossCheckConfig {
  headerRowIndex: number; // 0-based (0 = Baris 1)
  /** 0..15 for Col A..P, or -1 for full row A..P exact match */
  keyColumnIndex: number;
  ignoreCaseAndWhitespace: boolean;
  xlsxHasHeaderRow: boolean;
  /** Treat "BANDAR KEPALA BATAS SEKSYEN 2" and "SEKSYEN 2" as matching (word-boundary contains) */
  allowPartialMatch: boolean;
}

export type AuditRowStatus = 'MATCHED' | 'DIFF' | 'MISSING';

export interface ColumnDiff {
  colIndex: number;
  colLetter: string;
  headerName: string;
  sheetValue: string;
  xlsxValue: string;
}

export interface XlsxRowMatch {
  xlsxRow: XlsxRowData;
  diffs: ColumnDiff[];
  partialMatchedCols: number[]; // indices 0..15 matched via partial containment
  isExactAllCols: boolean;
}

export interface MasterAuditRow {
  rowNumber: number; // 1-based sheet row number
  keyValue: string;
  cols: string[]; // Length 16 (A..P)
  status: AuditRowStatus;
  matches: XlsxRowMatch[];
  bestMatch?: XlsxRowMatch;
}

export interface XlsxFileStat {
  fileId: string;
  fileName: string;
  folderPath: string;
  webViewLink?: string;
  sheetNames: string[];
  totalDataRows: number;
  matchedRows: number;
  diffRows: number;
  extraRows: number;
  parseError?: string;
}

export interface AuditSummary {
  totalMasterRows: number;
  matchedCount: number; // 100% same across A..P
  diffCount: number; // Key matched, but 1+ cols A..P differ
  missingCount: number; // In Google Sheet, missing in XLSX
  extraInXlsxCount: number; // In XLSX, missing in Google Sheet
  totalXlsxFiles: number;
  totalXlsxRows: number;
  totalFoldersScanned: number;
  matchRatePercent: number;
  executedAt: string;
}

export interface CrossCheckResult {
  summary: AuditSummary;
  headers: string[]; // Length 16 (A..P)
  keyHeader: string;
  masterRows: MasterAuditRow[];
  extraXlsxRows: XlsxRowData[];
  fileStats: XlsxFileStat[];
}
