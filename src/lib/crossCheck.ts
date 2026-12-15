import {
  ColumnDiff,
  ComparisonRowData,
  CrossCheckConfig,
  CrossCheckResult,
  DriveScanResult,
  ExtraSource2Row,
  MasterAuditRow,
  MasterSheetData,
  Source2RowMatch,
  SourceBreakdownStat,
} from '../types/audit';
import {
  indexToColLetter,
  masterSheetToComparisonRows,
} from './googleWorkspace';

export function normalizeCell(
  value: string,
  ignoreCaseAndWhitespace: boolean
): string {
  const cleaned = String(value ?? '')
    .replace(/\s+/g, ' ')
    .trim();
  return ignoreCaseAndWhitespace ? cleaned.toLowerCase() : cleaned;
}

export function getSheetHeadersRange(
  rawRows: string[][],
  headerRowIndex: number,
  startColIndex: number,
  endColIndex: number
): string[] {
  const headerRow = rawRows[headerRowIndex] ?? [];
  const headers: string[] = [];
  for (let c = startColIndex; c <= endColIndex; c++) {
    const val = String(headerRow[c] ?? '').trim();
    headers.push(val || `Kolum ${indexToColLetter(c)}`);
  }
  return headers;
}

export function getAllSheetHeaders(
  rawRows: string[][],
  headerRowIndex: number,
  maxColCount: number
): string[] {
  const headerRow = rawRows[headerRowIndex] ?? [];
  const headers: string[] = [];
  for (let c = 0; c < maxColCount; c++) {
    const val = String(headerRow[c] ?? '').trim();
    headers.push(val || `Kolum ${indexToColLetter(c)}`);
  }
  return headers;
}

function sliceCols(
  allCols: string[],
  startCol: number,
  colCount: number
): string[] {
  const sliced: string[] = [];
  for (let offset = 0; offset < colCount; offset++) {
    sliced.push(String(allCols[startCol + offset] ?? '').trim());
  }
  return sliced;
}

function isBoundaryChar(ch: string | undefined): boolean {
  if (!ch) return true;
  return (
    ch === ' ' ||
    ch === '\t' ||
    ch === ',' ||
    ch === ';' ||
    ch === '/' ||
    ch === '(' ||
    ch === ')' ||
    ch === '-'
  );
}

function hasWordBoundaryMatch(longer: string, shorter: string): boolean {
  if (!shorter || !longer || shorter.length > longer.length) return false;
  let idx = longer.indexOf(shorter);
  while (idx !== -1) {
    const before = idx === 0 ? undefined : longer[idx - 1];
    const after =
      idx + shorter.length >= longer.length
        ? undefined
        : longer[idx + shorter.length];
    if (isBoundaryChar(before) && isBoundaryChar(after)) {
      return true;
    }
    idx = longer.indexOf(shorter, idx + 1);
  }
  return false;
}

function tokenizeNormalized(norm: string): string[] {
  if (!norm) return [];
  return norm.split(/[\s,;/()\-]+/).filter(Boolean);
}

function getLongestToken(tokens: string[]): string {
  let best = '';
  for (const t of tokens) {
    if (t.length > best.length) best = t;
  }
  return best;
}

function stripNumericLeadingZeros(val: string): string {
  if (/^\d+$/.test(val)) {
    return val.replace(/^0+(?=\d)/, '');
  }
  return val;
}

function getTrailing4Digits(val: string): string | null {
  if (/^\d{4,}$/.test(val)) {
    return val.slice(-4);
  }
  return null;
}

function compareNormalizedValues(
  na: string,
  nb: string,
  allowPartialMatch: boolean,
  matchLast4Digits: boolean,
  allowLast4Suffix = false
): 'exact' | 'partial' | 'diff' {
  if (na === nb) return 'exact';

  if (matchLast4Digits && na !== '' && nb !== '') {
    const za = stripNumericLeadingZeros(na);
    const zb = stripNumericLeadingZeros(nb);
    if (za === zb) {
      return 'partial';
    }
    if (allowLast4Suffix) {
      const l4a = getTrailing4Digits(na);
      const l4b = getTrailing4Digits(nb);
      if (l4a && l4b && l4a === l4b) {
        return 'partial';
      }
    }
  }

  if (allowPartialMatch && na !== '' && nb !== '') {
    const shorter = na.length <= nb.length ? na : nb;
    const longer = na.length <= nb.length ? nb : na;
    if (hasWordBoundaryMatch(longer, shorter)) {
      return 'partial';
    }
  }

  return 'diff';
}

function computeColumnDiffsFromNorm(
  sheet1Raw: string[],
  sheet1Norm: string[],
  source2Raw: string[],
  source2Norm: string[],
  headers: string[],
  col1Letters: string[],
  col2Letters: string[],
  allowPartialMatch: boolean,
  matchLast4Digits: boolean,
  keyOffsetInRange: number
): { diffs: ColumnDiff[]; partialMatchedOffsets: number[] } {
  const diffs: ColumnDiff[] = [];
  const partialMatchedOffsets: number[] = [];

  for (let i = 0; i < headers.length; i++) {
    const res = compareNormalizedValues(
      sheet1Norm[i],
      source2Norm[i],
      allowPartialMatch,
      matchLast4Digits,
      matchLast4Digits && i === keyOffsetInRange
    );

    if (res === 'partial') {
      partialMatchedOffsets.push(i);
    } else if (res === 'diff') {
      diffs.push({
        offsetIndex: i,
        col1Letter: col1Letters[i],
        col2Letter: col2Letters[i],
        headerName: headers[i],
        sheet1Value: String(sheet1Raw[i] ?? '').trim(),
        source2Value: String(source2Raw[i] ?? '').trim(),
      });
    }
  }
  return { diffs, partialMatchedOffsets };
}

function makeRowId(row: ComparisonRowData): string {
  return `${row.sourceId}::${row.sheetTabName}::${row.rowNumber}`;
}

function yieldToMain(): Promise<void> {
  return new Promise((resolve) => setTimeout(resolve, 0));
}

export async function runCrossCheck(
  sheet1: MasterSheetData,
  secondSource:
    | { type: 'gsheet'; sheet2: MasterSheetData }
    | { type: 'drive_xlsx'; driveScan: DriveScanResult },
  config: CrossCheckConfig
): Promise<CrossCheckResult> {
  const start1 = Math.max(0, config.startColIndex);
  const end1 = Math.max(start1, config.endColIndex);
  const colCount = end1 - start1 + 1;
  const start2 = Math.max(0, config.secondStartColIndex);

  const col1Letters: string[] = [];
  const col2Letters: string[] = [];
  for (let i = 0; i < colCount; i++) {
    col1Letters.push(indexToColLetter(start1 + i));
    col2Letters.push(indexToColLetter(start2 + i));
  }

  const range1Label =
    colCount === 1
      ? col1Letters[0]
      : `${col1Letters[0]}–${col1Letters[colCount - 1]}`;
  const range2Label =
    colCount === 1
      ? col2Letters[0]
      : `${col2Letters[0]}–${col2Letters[colCount - 1]}`;

  const headers = getSheetHeadersRange(
    sheet1.rawRows,
    config.headerRowIndex,
    start1,
    end1
  );

  const keyOffset =
    config.keyOffsetInRange >= 0 && config.keyOffsetInRange < colCount
      ? config.keyOffsetInRange
      : -1;

  const keyHeader =
    keyOffset === -1
      ? `Semua Kolum (${range1Label})`
      : `${headers[keyOffset]} (${col1Letters[keyOffset]})`;

  const ignoreCW = config.ignoreCaseAndWhitespace;
  const allowPartial = config.allowPartialMatch;
  const matchLast4 = config.matchLast4Digits;

  // 1. Collect Sheet 1 data rows sliced to [start1..end1]
  const masterDataRows: Array<{
    rowNumber: number;
    slicedCols: string[];
    normCols: string[];
  }> = [];

  for (let i = config.headerRowIndex + 1; i < sheet1.rawRows.length; i++) {
    const rawRow = sheet1.rawRows[i] ?? [];
    const slicedCols = sliceCols(rawRow, start1, colCount);
    if (!slicedCols.some((c) => c !== '')) continue;

    const normCols = slicedCols.map((c) => normalizeCell(c, ignoreCW));
    masterDataRows.push({
      rowNumber: i + 1,
      slicedCols,
      normCols,
    });
  }

  // 2. Gather Source 2 rows (either Google Sheet 2 OR Drive .xlsx files)
  const source2RawList: ComparisonRowData[] =
    secondSource.type === 'gsheet'
      ? masterSheetToComparisonRows(secondSource.sheet2)
      : secondSource.driveScan.xlsxFiles.flatMap((f) => f.rows);

  const allSource2Rows: Array<{
    row: ComparisonRowData;
    slicedCols: string[];
    normCols: string[];
  }> = [];

  const source2ByKey = new Map<string, number[]>();
  const source2ByZeroStrippedKey = new Map<string, number[]>();
  const source2ByLast4Key = new Map<string, number[]>();
  const tokenToRowIndices = new Map<string, number[]>();
  const longestTokenToRowIndices = new Map<string, number[]>();
  const anchorOffsetForFullRow = 0;

  for (const row of source2RawList) {
    if (
      config.secondSourceHasHeaderRow &&
      row.rowNumber <= config.secondHeaderRowIndex + 1
    ) {
      continue;
    }

    const slicedCols = sliceCols(row.allCols, start2, colCount);
    if (!slicedCols.some((c) => c !== '')) continue;

    const normCols = slicedCols.map((c) => normalizeCell(c, ignoreCW));
    const idx = allSource2Rows.length;
    allSource2Rows.push({ row, slicedCols, normCols });

    const lookupKey =
      keyOffset === -1 ? normCols.join('\u0001') : normCols[keyOffset];

    if (lookupKey) {
      const list = source2ByKey.get(lookupKey);
      if (list) list.push(idx);
      else source2ByKey.set(lookupKey, [idx]);

      if (matchLast4 && keyOffset >= 0) {
        const zKey = stripNumericLeadingZeros(lookupKey);
        if (zKey) {
          const zList = source2ByZeroStrippedKey.get(zKey);
          if (zList) zList.push(idx);
          else source2ByZeroStrippedKey.set(zKey, [idx]);
        }
        const last4 = getTrailing4Digits(lookupKey);
        if (last4) {
          const l4List = source2ByLast4Key.get(last4);
          if (l4List) l4List.push(idx);
          else source2ByLast4Key.set(last4, [idx]);
        }
      }
    }

    if (allowPartial) {
      const colToIndex =
        keyOffset === -1
          ? normCols[anchorOffsetForFullRow]
          : normCols[keyOffset];

      if (colToIndex) {
        const tokens = tokenizeNormalized(colToIndex);
        const uniqueTokens = new Set(tokens);
        for (const tok of uniqueTokens) {
          const bucket = tokenToRowIndices.get(tok);
          if (bucket) bucket.push(idx);
          else tokenToRowIndices.set(tok, [idx]);
        }
        const longest = getLongestToken(tokens);
        if (longest) {
          const lBucket = longestTokenToRowIndices.get(longest);
          if (lBucket) lBucket.push(idx);
          else longestTokenToRowIndices.set(longest, [idx]);
        }
      }
    }
  }

  // 3. Cross-check Sheet 1 rows against Source 2 rows
  const source2RowOutcome = new Map<string, 'MATCHED' | 'DIFF'>();
  const masterRows: MasterAuditRow[] = [];

  for (let mIdx = 0; mIdx < masterDataRows.length; mIdx++) {
    if (mIdx > 0 && mIdx % 400 === 0) {
      await yieldToMain();
    }

    const mRow = masterDataRows[mIdx];
    const keyValue =
      keyOffset === -1
        ? mRow.slicedCols.find((c) => c !== '') ?? `Baris ${mRow.rowNumber}`
        : mRow.slicedCols[keyOffset] || '';

    const lookupKey =
      keyOffset === -1 ? mRow.normCols.join('\u0001') : mRow.normCols[keyOffset];

    let candidateIndices = lookupKey ? source2ByKey.get(lookupKey) ?? [] : [];

    // Fast O(1) leading-zero & last-4-digit lookup fallback
    if (
      candidateIndices.length === 0 &&
      matchLast4 &&
      keyOffset >= 0 &&
      lookupKey
    ) {
      const zKey = stripNumericLeadingZeros(lookupKey);
      if (zKey) {
        candidateIndices = source2ByZeroStrippedKey.get(zKey) ?? [];
      }
      if (candidateIndices.length === 0) {
        const last4 = getTrailing4Digits(lookupKey);
        if (last4) {
          candidateIndices = source2ByLast4Key.get(last4) ?? [];
        }
      }
    }

    // Fast O(1) inverted-index partial match fallback on key column
    if (
      candidateIndices.length === 0 &&
      allowPartial &&
      keyOffset >= 0 &&
      lookupKey
    ) {
      const mTokens = tokenizeNormalized(lookupKey);
      const mLongest = getLongestToken(mTokens);
      const candidateSet = new Set<number>();

      if (mLongest) {
        for (const rowIdx of tokenToRowIndices.get(mLongest) ?? []) {
          candidateSet.add(rowIdx);
        }
      }
      for (const tok of mTokens) {
        for (const rowIdx of longestTokenToRowIndices.get(tok) ?? []) {
          candidateSet.add(rowIdx);
        }
      }

      const matchedIdx: number[] = [];
      for (const rowIdx of candidateSet) {
        const s2Norm = allSource2Rows[rowIdx].normCols[keyOffset];
        if (
          compareNormalizedValues(lookupKey, s2Norm, true, matchLast4, true) !==
          'diff'
        ) {
          matchedIdx.push(rowIdx);
        }
      }
      candidateIndices = matchedIdx;
    }

    // Fast O(1) inverted-index partial match fallback for full range
    if (
      candidateIndices.length === 0 &&
      (allowPartial || matchLast4) &&
      keyOffset === -1
    ) {
      const anchorNorm = mRow.normCols[anchorOffsetForFullRow];
      const candidateSet = new Set<number>();

      if (anchorNorm) {
        const mTokens = tokenizeNormalized(anchorNorm);
        const mLongest = getLongestToken(mTokens);
        if (mLongest) {
          for (const rowIdx of tokenToRowIndices.get(mLongest) ?? []) {
            candidateSet.add(rowIdx);
          }
        }
        for (const tok of mTokens) {
          for (const rowIdx of longestTokenToRowIndices.get(tok) ?? []) {
            candidateSet.add(rowIdx);
          }
        }
      }

      const matchedIdx: number[] = [];
      for (const rowIdx of candidateSet) {
        const s2Entry = allSource2Rows[rowIdx];
        const { diffs } = computeColumnDiffsFromNorm(
          mRow.slicedCols,
          mRow.normCols,
          s2Entry.slicedCols,
          s2Entry.normCols,
          headers,
          col1Letters,
          col2Letters,
          allowPartial,
          matchLast4,
          -1
        );
        if (diffs.length === 0) {
          matchedIdx.push(rowIdx);
        }
      }
      candidateIndices = matchedIdx;
    }

    if (candidateIndices.length === 0) {
      masterRows.push({
        rowNumber: mRow.rowNumber,
        keyValue: keyValue || '(Kosong)',
        slicedCols: mRow.slicedCols,
        status: 'MISSING',
        matches: [],
      });
      continue;
    }

    const matches: Source2RowMatch[] = candidateIndices.map((rowIdx) => {
      const s2Entry = allSource2Rows[rowIdx];
      const { diffs, partialMatchedOffsets } = computeColumnDiffsFromNorm(
        mRow.slicedCols,
        mRow.normCols,
        s2Entry.slicedCols,
        s2Entry.normCols,
        headers,
        col1Letters,
        col2Letters,
        allowPartial,
        matchLast4,
        keyOffset
      );
      return {
        source2Row: s2Entry.row,
        slicedCols: s2Entry.slicedCols,
        diffs,
        partialMatchedOffsets,
        isExactAllCols: diffs.length === 0,
      };
    });

    matches.sort(
      (a, b) =>
        a.diffs.length - b.diffs.length ||
        a.partialMatchedOffsets.length - b.partialMatchedOffsets.length
    );
    const bestMatch = matches[0];
    const isMatched = bestMatch.isExactAllCols;

    for (const match of matches) {
      const id = makeRowId(match.source2Row);
      const prev = source2RowOutcome.get(id);
      if (match.isExactAllCols) {
        source2RowOutcome.set(id, 'MATCHED');
      } else if (prev !== 'MATCHED') {
        source2RowOutcome.set(id, 'DIFF');
      }
    }

    masterRows.push({
      rowNumber: mRow.rowNumber,
      keyValue: keyValue || '(Kosong)',
      slicedCols: mRow.slicedCols,
      status: isMatched ? 'MATCHED' : 'DIFF',
      matches,
      bestMatch,
    });
  }

  // 4. Identify extra rows in Source 2 that did not match any Sheet 1 row
  const extraSource2Rows: ExtraSource2Row[] = allSource2Rows
    .filter((entry) => !source2RowOutcome.has(makeRowId(entry.row)))
    .map((entry) => ({
      row: entry.row,
      slicedCols: entry.slicedCols,
    }));

  // 5. Breakdown stats by source (Sheet 2 or individual .xlsx files)
  let sourceStats: SourceBreakdownStat[] = [];
  if (secondSource.type === 'gsheet') {
    const s2 = secondSource.sheet2;
    let matchedRows = 0;
    let diffRows = 0;
    let extraRows = 0;
    for (const entry of allSource2Rows) {
      const outcome = source2RowOutcome.get(makeRowId(entry.row));
      if (outcome === 'MATCHED') matchedRows++;
      else if (outcome === 'DIFF') diffRows++;
      else extraRows++;
    }
    sourceStats = [
      {
        sourceId: s2.spreadsheetId,
        sourceName: s2.title,
        sourceLocation: `Tab: ${s2.selectedTab}`,
        webViewLink: s2.url,
        sheetNames: [s2.selectedTab],
        totalDataRows: allSource2Rows.length,
        matchedRows,
        diffRows,
        extraRows,
      },
    ];
  } else {
    sourceStats = secondSource.driveScan.xlsxFiles.map((file) => {
      const dataRows = allSource2Rows.filter((e) => e.row.sourceId === file.id);
      let matchedRows = 0;
      let diffRows = 0;
      let extraRows = 0;
      for (const entry of dataRows) {
        const outcome = source2RowOutcome.get(makeRowId(entry.row));
        if (outcome === 'MATCHED') matchedRows++;
        else if (outcome === 'DIFF') diffRows++;
        else extraRows++;
      }
      return {
        sourceId: file.id,
        sourceName: file.name,
        sourceLocation: file.folderPath,
        webViewLink: file.webViewLink,
        sheetNames: file.sheetNames,
        totalDataRows: dataRows.length,
        matchedRows,
        diffRows,
        extraRows,
        parseError: file.parseError,
      };
    });
  }

  const matchedCount = masterRows.filter((r) => r.status === 'MATCHED').length;
  const diffCount = masterRows.filter((r) => r.status === 'DIFF').length;
  const missingCount = masterRows.filter((r) => r.status === 'MISSING').length;
  const totalMasterRows = masterRows.length;

  return {
    summary: {
      secondSourceType: secondSource.type,
      range1Label,
      range2Label,
      colCount,
      totalMasterRows,
      matchedCount,
      diffCount,
      missingCount,
      extraInSource2Count: extraSource2Rows.length,
      totalSource2Files:
        secondSource.type === 'gsheet'
          ? 1
          : secondSource.driveScan.xlsxFiles.length,
      totalSource2Rows: allSource2Rows.length,
      totalFoldersScanned:
        secondSource.type === 'gsheet'
          ? 0
          : secondSource.driveScan.totalFoldersScanned,
      matchRatePercent:
        totalMasterRows > 0
          ? Math.round((matchedCount / totalMasterRows) * 1000) / 10
          : 0,
      executedAt: new Date().toISOString(),
    },
    col1Letters,
    col2Letters,
    headers,
    keyHeader,
    masterRows,
    extraSource2Rows,
    sourceStats,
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
      'Sumber 2',
      'Lokasi / Tab',
      'Baris Sumber 2',
      ...result.headers.map((h, i) => `${result.col2Letters[i]}: ${h}`),
    ];
    lines.push(headerRow.map(escapeCsvCell).join(','));

    for (const item of result.extraSource2Rows) {
      lines.push(
        [
          item.row.sourceName,
          `${item.row.sourceLocation} (${item.row.sheetTabName})`,
          String(item.row.rowNumber),
          ...item.slicedCols,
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
      'Baris Sheet 1',
      'Status Semakan',
      'Sumber 2 Padan',
      'Lokasi / Tab Sumber 2',
      'Baris Sumber 2',
      `Perbezaan Kolum (${result.summary.range1Label})`,
      ...result.headers.map((h, i) => `${result.col1Letters[i]}: ${h}`),
    ];
    lines.push(headerRow.map(escapeCsvCell).join(','));

    for (const row of rowsToExport) {
      const statusText =
        row.status === 'MATCHED'
          ? `Sama (${result.summary.range1Label})`
          : row.status === 'DIFF'
          ? 'Data Berbeza'
          : 'Tiada Dalam Sumber 2';

      const sourceName = row.bestMatch?.source2Row.sourceName ?? '';
      const sourceLoc = row.bestMatch?.source2Row.sourceLocation ?? '';
      const sourceRowNum = row.bestMatch
        ? String(row.bestMatch.source2Row.rowNumber)
        : '';
      const diffSummary = row.bestMatch
        ? row.bestMatch.diffs
            .map(
              (d) =>
                `${d.col1Letter} (${d.headerName}): Sheet1="${d.sheet1Value}" vs Sumber2="${d.source2Value}"`
            )
            .join(' | ')
        : '';

      lines.push(
        [
          String(row.rowNumber),
          statusText,
          sourceName,
          sourceLoc,
          sourceRowNum,
          diffSummary,
          ...row.slicedCols,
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
  link.download = `semak-silang-${result.summary.range1Label}-${mode}-${dateTag}.csv`;
  document.body.appendChild(link);
  link.click();
  document.body.removeChild(link);
  URL.revokeObjectURL(url);
}
