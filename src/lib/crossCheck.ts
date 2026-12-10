import {
  COL_LETTERS,
  ColumnDiff,
  CrossCheckConfig,
  CrossCheckResult,
  DriveScanResult,
  MAX_COLS,
  MasterAuditRow,
  MasterSheetData,
  XlsxFileStat,
  XlsxRowData,
  XlsxRowMatch,
} from '../types/audit';

export function normalizeCell(
  value: string,
  ignoreCaseAndWhitespace: boolean
): string {
  const cleaned = String(value ?? '')
    .replace(/\s+/g, ' ')
    .trim();
  return ignoreCaseAndWhitespace ? cleaned.toLowerCase() : cleaned;
}

export function getSheetHeadersAP(
  rawRows: string[][],
  headerRowIndex: number
): string[] {
  const headerRow = rawRows[headerRowIndex] ?? [];
  const headers: string[] = [];
  for (let i = 0; i < MAX_COLS; i++) {
    const val = String(headerRow[i] ?? '').trim();
    headers.push(val || `Kolum ${COL_LETTERS[i]}`);
  }
  return headers;
}

function getRowSignatureAP(
  cols: string[],
  ignoreCaseAndWhitespace: boolean
): string {
  const parts: string[] = [];
  for (let i = 0; i < MAX_COLS; i++) {
    parts.push(normalizeCell(cols[i] ?? '', ignoreCaseAndWhitespace));
  }
  return parts.join('\u0001');
}

function escapeRegExp(str: string): string {
  return str.replace(/[.*+?^${}()|[\]\\]/g, '\\$&');
}

function hasWordBoundaryMatch(longer: string, shorter: string): boolean {
  if (!shorter || !longer) return false;
  const pattern = new RegExp(
    `(?:^|[\\s,;/()\\-])${escapeRegExp(shorter)}(?:[\\s,;/()\\-]|$)`,
    'u'
  );
  return pattern.test(longer);
}

export function compareCellValues(
  sheetVal: string,
  xlsxVal: string,
  ignoreCaseAndWhitespace: boolean,
  allowPartialMatch: boolean
): 'exact' | 'partial' | 'diff' {
  const na = normalizeCell(sheetVal, ignoreCaseAndWhitespace);
  const nb = normalizeCell(xlsxVal, ignoreCaseAndWhitespace);

  if (na === nb) return 'exact';

  if (allowPartialMatch && na !== '' && nb !== '') {
    const shorter = na.length <= nb.length ? na : nb;
    const longer = na.length <= nb.length ? nb : na;
    if (hasWordBoundaryMatch(longer, shorter)) {
      return 'partial';
    }
  }

  return 'diff';
}

function computeColumnDiffs(
  sheetCols: string[],
  xlsxCols: string[],
  headers: string[],
  ignoreCaseAndWhitespace: boolean,
  allowPartialMatch: boolean
): { diffs: ColumnDiff[]; partialMatchedCols: number[] } {
  const diffs: ColumnDiff[] = [];
  const partialMatchedCols: number[] = [];

  for (let i = 0; i < MAX_COLS; i++) {
    const sVal = String(sheetCols[i] ?? '').trim();
    const xVal = String(xlsxCols[i] ?? '').trim();
    const res = compareCellValues(
      sVal,
      xVal,
      ignoreCaseAndWhitespace,
      allowPartialMatch
    );

    if (res === 'partial') {
      partialMatchedCols.push(i);
    } else if (res === 'diff') {
      diffs.push({
        colIndex: i,
        colLetter: COL_LETTERS[i],
        headerName: headers[i],
        sheetValue: sVal,
        xlsxValue: xVal,
      });
    }
  }
  return { diffs, partialMatchedCols };
}

function makeXlsxRowId(row: XlsxRowData): string {
  return `${row.fileId}::${row.xlsxSheetName}::${row.rowNumber}`;
}

export function runCrossCheckAP(
  sheet: MasterSheetData,
  driveScan: DriveScanResult,
  config: CrossCheckConfig
): CrossCheckResult {
  const headers = getSheetHeadersAP(sheet.rawRows, config.headerRowIndex);
  const keyHeader =
    config.keyColumnIndex === -1
      ? 'Keseluruhan Baris (A–P)'
      : `${headers[config.keyColumnIndex]} (${COL_LETTERS[config.keyColumnIndex]})`;

  const ignoreCW = config.ignoreCaseAndWhitespace;
  const allowPartial = config.allowPartialMatch;

  // 1. Collect Master Sheet data rows (Columns A..P)
  const masterDataRows: Array<{ rowNumber: number; cols: string[] }> = [];
  for (let i = config.headerRowIndex + 1; i < sheet.rawRows.length; i++) {
    const cols = sheet.rawRows[i] ?? [];
    const hasAnyValue = cols.some((c) => String(c ?? '').trim() !== '');
    if (!hasAnyValue) continue;
    masterDataRows.push({
      rowNumber: i + 1,
      cols,
    });
  }

  // 2. Collect XLSX data rows across all scanned files
  const allXlsxDataRows: XlsxRowData[] = [];
  const xlsxByKey = new Map<string, XlsxRowData[]>();

  for (const file of driveScan.xlsxFiles) {
    for (const row of file.rows) {
      if (config.xlsxHasHeaderRow && row.rowNumber <= config.headerRowIndex + 1) {
        continue;
      }
      allXlsxDataRows.push(row);

      const lookupKey =
        config.keyColumnIndex === -1
          ? getRowSignatureAP(row.cols, ignoreCW)
          : normalizeCell(row.cols[config.keyColumnIndex] ?? '', ignoreCW);

      if (lookupKey) {
        const list = xlsxByKey.get(lookupKey) ?? [];
        list.push(row);
        xlsxByKey.set(lookupKey, list);
      }
    }
  }

  // Track which XLSX rows were matched (and whether exact or diff)
  const xlsxRowOutcome = new Map<string, 'MATCHED' | 'DIFF'>();
  const masterRows: MasterAuditRow[] = [];

  for (const mRow of masterDataRows) {
    const keyValue =
      config.keyColumnIndex === -1
        ? mRow.cols.find((c) => c !== '') ?? `Baris ${mRow.rowNumber}`
        : String(mRow.cols[config.keyColumnIndex] ?? '').trim();

    const lookupKey =
      config.keyColumnIndex === -1
        ? getRowSignatureAP(mRow.cols, ignoreCW)
        : normalizeCell(keyValue, ignoreCW);

    let candidateXlsxRows = lookupKey ? xlsxByKey.get(lookupKey) ?? [] : [];

    // Fallback to safe word-boundary partial match on key column if enabled
    if (
      candidateXlsxRows.length === 0 &&
      allowPartial &&
      config.keyColumnIndex >= 0 &&
      lookupKey
    ) {
      candidateXlsxRows = allXlsxDataRows.filter(
        (xRow) =>
          compareCellValues(
            keyValue,
            xRow.cols[config.keyColumnIndex] ?? '',
            ignoreCW,
            true
          ) !== 'diff'
      );
    }

    // Fallback to row-wide partial match when matching full row A..P
    if (
      candidateXlsxRows.length === 0 &&
      allowPartial &&
      config.keyColumnIndex === -1
    ) {
      candidateXlsxRows = allXlsxDataRows.filter((xRow) => {
        const { diffs } = computeColumnDiffs(
          mRow.cols,
          xRow.cols,
          headers,
          ignoreCW,
          true
        );
        return diffs.length === 0;
      });
    }

    if (candidateXlsxRows.length === 0) {
      masterRows.push({
        rowNumber: mRow.rowNumber,
        keyValue: keyValue || '(Kosong)',
        cols: mRow.cols,
        status: 'MISSING',
        matches: [],
      });
      continue;
    }

    const matches: XlsxRowMatch[] = candidateXlsxRows.map((xRow) => {
      const { diffs, partialMatchedCols } = computeColumnDiffs(
        mRow.cols,
        xRow.cols,
        headers,
        ignoreCW,
        allowPartial
      );
      return {
        xlsxRow: xRow,
        diffs,
        partialMatchedCols,
        isExactAllCols: diffs.length === 0,
      };
    });

    // Sort so fewest diffs (and fewest partial matches) appear first
    matches.sort(
      (a, b) =>
        a.diffs.length - b.diffs.length ||
        a.partialMatchedCols.length - b.partialMatchedCols.length
    );
    const bestMatch = matches[0];
    const isMatched = bestMatch.isExactAllCols;

    for (const match of matches) {
      const id = makeXlsxRowId(match.xlsxRow);
      const prev = xlsxRowOutcome.get(id);
      if (match.isExactAllCols) {
        xlsxRowOutcome.set(id, 'MATCHED');
      } else if (prev !== 'MATCHED') {
        xlsxRowOutcome.set(id, 'DIFF');
      }
    }

    masterRows.push({
      rowNumber: mRow.rowNumber,
      keyValue: keyValue || '(Kosong)',
      cols: mRow.cols,
      status: isMatched ? 'MATCHED' : 'DIFF',
      matches,
      bestMatch,
    });
  }

  // 3. Identify extra rows inside XLSX files that did not match any Google Sheet row
  const extraXlsxRows: XlsxRowData[] = allXlsxDataRows.filter(
    (xRow) => !xlsxRowOutcome.has(makeXlsxRowId(xRow))
  );

  // 4. Per-file breakdown stats
  const fileStats: XlsxFileStat[] = driveScan.xlsxFiles.map((file) => {
    const dataRows = file.rows.filter(
      (r) => !(config.xlsxHasHeaderRow && r.rowNumber <= config.headerRowIndex + 1)
    );
    let matchedRows = 0;
    let diffRows = 0;
    let extraRows = 0;

    for (const r of dataRows) {
      const outcome = xlsxRowOutcome.get(makeXlsxRowId(r));
      if (outcome === 'MATCHED') matchedRows++;
      else if (outcome === 'DIFF') diffRows++;
      else extraRows++;
    }

    return {
      fileId: file.id,
      fileName: file.name,
      folderPath: file.folderPath,
      webViewLink: file.webViewLink,
      sheetNames: file.sheetNames,
      totalDataRows: dataRows.length,
      matchedRows,
      diffRows,
      extraRows,
      parseError: file.parseError,
    };
  });

  const matchedCount = masterRows.filter((r) => r.status === 'MATCHED').length;
  const diffCount = masterRows.filter((r) => r.status === 'DIFF').length;
  const missingCount = masterRows.filter((r) => r.status === 'MISSING').length;
  const totalMasterRows = masterRows.length;

  return {
    summary: {
      totalMasterRows,
      matchedCount,
      diffCount,
      missingCount,
      extraInXlsxCount: extraXlsxRows.length,
      totalXlsxFiles: driveScan.xlsxFiles.length,
      totalXlsxRows: allXlsxDataRows.length,
      totalFoldersScanned: driveScan.totalFoldersScanned,
      matchRatePercent:
        totalMasterRows > 0
          ? Math.round((matchedCount / totalMasterRows) * 1000) / 10
          : 0,
      executedAt: new Date().toISOString(),
    },
    headers,
    keyHeader,
    masterRows,
    extraXlsxRows,
    fileStats,
  };
}

function escapeCsvCell(value: string): string {
  const str = String(value ?? '');
  if (/[",\n\r]/.test(str)) {
    return `"${str.replace(/"/g, '""')}"`;
  }
  return str;
}

export function exportAuditToCsv(
  result: CrossCheckResult,
  mode: 'all' | 'diff' | 'missing' | 'extra'
): void {
  const lines: string[] = [];

  if (mode === 'extra') {
    const headerRow = [
      'Fail XLSX',
      'Laluan Folder',
      'Tab XLSX',
      'Baris XLSX',
      ...result.headers.map((h, i) => `${COL_LETTERS[i]}: ${h}`),
    ];
    lines.push(headerRow.map(escapeCsvCell).join(','));

    for (const row of result.extraXlsxRows) {
      lines.push(
        [
          row.fileName,
          row.folderPath,
          row.xlsxSheetName,
          String(row.rowNumber),
          ...row.cols,
        ]
          .map(escapeCsvCell)
          .join(',')
      );
    }
  } else {
    const rowsToExport = result.masterRows.filter((r) => {
      if (mode === 'diff') return r.status === 'DIFF';
      if (mode === 'missing') return r.status === 'MISSING';
      return true;
    });

    const headerRow = [
      'Baris Sheet',
      'Status Semakan',
      'Fail XLSX Padan',
      'Laluan Folder Drive',
      'Perbezaan Kolum (A-P)',
      ...result.headers.map((h, i) => `${COL_LETTERS[i]}: ${h}`),
    ];
    lines.push(headerRow.map(escapeCsvCell).join(','));

    for (const row of rowsToExport) {
      const statusText =
        row.status === 'MATCHED'
          ? 'Sama (A-P)'
          : row.status === 'DIFF'
          ? 'Data Berbeza'
          : 'Tiada Dalam XLSX';

      const fileName = row.bestMatch?.xlsxRow.fileName ?? '';
      const folderPath = row.bestMatch?.xlsxRow.folderPath ?? '';
      const diffSummary = row.bestMatch
        ? row.bestMatch.diffs
            .map(
              (d) =>
                `${d.colLetter} (${d.headerName}): Sheet="${d.sheetValue}" vs XLSX="${d.xlsxValue}"`
            )
            .join(' | ')
        : '';

      lines.push(
        [
          String(row.rowNumber),
          statusText,
          fileName,
          folderPath,
          diffSummary,
          ...row.cols,
        ]
          .map(escapeCsvCell)
          .join(',')
      );
    }
  }

  const csvContent = '\uFEFF' + lines.join('\r\n');
  const blob = new Blob([csvContent], { type: 'text/csv;charset=utf-8;' });
  const url = URL.createObjectURL(blob);
  const link = document.createElement('a');
  const dateTag = new Date().toISOString().slice(0, 10);
  link.href = url;
  link.download = `semak-silang-AP-${mode}-${dateTag}.csv`;
  document.body.appendChild(link);
  link.click();
  document.body.removeChild(link);
  URL.revokeObjectURL(url);
}
