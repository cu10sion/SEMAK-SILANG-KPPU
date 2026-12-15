export type SecondSourceType = 'gsheet' | 'drive_xlsx';

export interface DriveFileSummary {
  id: string;
  name: string;
  mimeType: string;
  webViewLink?: string;
  modifiedTime?: string;
  size?: string;
  parents?: string[];
}

export interface ComparisonRowData {
  sourceId: string;
  sourceName: string; // File name or Spreadsheet title
  sourceLocation: string; // Folder path or Sheet tab name
  webViewLink?: string;
  sheetTabName: string;
  rowNumber: number; // 1-based row inside source sheet/xlsx
  /** Full row cells (all columns present in the source) */
  allCols: string[];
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
  rows: ComparisonRowData[];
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
  /** All rows & columns returned from the selected tab */
  rawRows: string[][];
  maxColCount: number;
}

export interface CrossCheckConfig {
  secondSourceType: SecondSourceType;
  headerRowIndex: number; // 0-based for Sheet 1 (0 = Baris 1)
  secondHeaderRowIndex: number; // 0-based for Sheet 2 / XLSX
  /** Inclusive 0-based column range on Sheet 1 (e.g. 0='A', 15='P') */
  startColIndex: number;
  endColIndex: number;
  /** 0-based starting column index on Source 2 (defaults to same as startColIndex) */
  secondStartColIndex: number;
  /** Offset 0..(colCount-1) within selected range, or -1 for full selected range match */
  keyOffsetInRange: number;
  ignoreCaseAndWhitespace: boolean;
  secondSourceHasHeaderRow: boolean;
  /** Treat "BANDAR KEPALA BATAS SEKSYEN 2" and "SEKSYEN 2" as matching (word-boundary contains) */
  allowPartialMatch: boolean;
  /** Ignore leading zeros on numbers (0003575 ≈ 3575) and allow matching last 4 digits on key column */
  matchLast4Digits: boolean;
}

export type AuditRowStatus = 'MATCHED' | 'DIFF' | 'MISSING';

export interface ColumnDiff {
  offsetIndex: number; // 0-based offset inside selected range
  col1Letter: string;
  col2Letter: string;
  headerName: string;
  sheet1Value: string;
  source2Value: string;
}

export interface Source2RowMatch {
  source2Row: ComparisonRowData;
  /** Sliced values aligned with Sheet 1 range [startColIndex..endColIndex] */
  slicedCols: string[];
  diffs: ColumnDiff[];
  partialMatchedOffsets: number[];
  isExactAllCols: boolean;
}

export interface MasterAuditRow {
  rowNumber: number; // 1-based Sheet 1 row number
  keyValue: string;
  /** Sliced values for Sheet 1 selected range [startColIndex..endColIndex] */
  slicedCols: string[];
  status: AuditRowStatus;
  matches: Source2RowMatch[];
  bestMatch?: Source2RowMatch;
}

export interface ExtraSource2Row {
  row: ComparisonRowData;
  slicedCols: string[];
}

export interface SourceBreakdownStat {
  sourceId: string;
  sourceName: string;
  sourceLocation: string;
  webViewLink?: string;
  sheetNames: string[];
  totalDataRows: number;
  matchedRows: number;
  diffRows: number;
  extraRows: number;
  parseError?: string;
}

export interface AuditSummary {
  secondSourceType: SecondSourceType;
  range1Label: string; // e.g. "A–P"
  range2Label: string; // e.g. "A–P"
  colCount: number;
  totalMasterRows: number;
  matchedCount: number;
  diffCount: number;
  missingCount: number;
  extraInSource2Count: number;
  totalSource2Files: number;
  totalSource2Rows: number;
  totalFoldersScanned: number;
  matchRatePercent: number;
  executedAt: string;
}

export interface CrossCheckResult {
  summary: AuditSummary;
  col1Letters: string[];
  col2Letters: string[];
  headers: string[];
  keyHeader: string;
  masterRows: MasterAuditRow[];
  extraSource2Rows: ExtraSource2Row[];
  sourceStats: SourceBreakdownStat[];
}
