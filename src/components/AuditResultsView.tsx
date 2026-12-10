import React, { useMemo, useState } from 'react';
import {
  AlertTriangle,
  CheckCircle2,
  ChevronDown,
  ChevronRight,
  Download,
  ExternalLink,
  FileSpreadsheet,
  Search,
  XCircle,
} from 'lucide-react';
import {
  COL_LETTERS,
  CrossCheckResult,
  MasterAuditRow,
} from '../types/audit';
import { exportAuditToCsv } from '../lib/crossCheck';

type ResultTab =
  | 'all'
  | 'diff'
  | 'missing'
  | 'matched'
  | 'extra'
  | 'files';

interface AuditResultsViewProps {
  result: CrossCheckResult;
  sheetTitle: string;
  sheetTab: string;
  rootFolderName: string;
}

export const AuditResultsView: React.FC<AuditResultsViewProps> = ({
  result,
  sheetTitle,
  sheetTab,
  rootFolderName,
}) => {
  const [activeTab, setActiveTab] = useState<ResultTab>(() =>
    result.summary.diffCount > 0
      ? 'diff'
      : result.summary.missingCount > 0
      ? 'missing'
      : 'all'
  );
  const [searchQuery, setSearchQuery] = useState('');
  const [fileFilter, setFileFilter] = useState<string>('ALL');
  const [expandedRows, setExpandedRows] = useState<Record<number, boolean>>({});
  const [selectedMatchIdx, setSelectedMatchIdx] = useState<
    Record<number, number>
  >({});

  const filteredMasterRows = useMemo(() => {
    const q = searchQuery.trim().toLowerCase();
    return result.masterRows.filter((row) => {
      if (activeTab === 'diff' && row.status !== 'DIFF') return false;
      if (activeTab === 'missing' && row.status !== 'MISSING') return false;
      if (activeTab === 'matched' && row.status !== 'MATCHED') return false;

      if (fileFilter !== 'ALL') {
        const hasFile = row.matches.some((m) => m.xlsxRow.fileId === fileFilter);
        if (!hasFile) return false;
      }

      if (!q) return true;
      const inCols = row.cols.some((c) => c.toLowerCase().includes(q));
      const inFile = row.matches.some(
        (m) =>
          m.xlsxRow.fileName.toLowerCase().includes(q) ||
          m.xlsxRow.folderPath.toLowerCase().includes(q)
      );
      return inCols || inFile;
    });
  }, [result.masterRows, activeTab, searchQuery, fileFilter]);

  const filteredExtraRows = useMemo(() => {
    const q = searchQuery.trim().toLowerCase();
    return result.extraXlsxRows.filter((row) => {
      if (fileFilter !== 'ALL' && row.fileId !== fileFilter) return false;
      if (!q) return true;
      return (
        row.fileName.toLowerCase().includes(q) ||
        row.folderPath.toLowerCase().includes(q) ||
        row.cols.some((c) => c.toLowerCase().includes(q))
      );
    });
  }, [result.extraXlsxRows, searchQuery, fileFilter]);

  const filteredFiles = useMemo(() => {
    const q = searchQuery.trim().toLowerCase();
    if (!q) return result.fileStats;
    return result.fileStats.filter(
      (f) =>
        f.fileName.toLowerCase().includes(q) ||
        f.folderPath.toLowerCase().includes(q)
    );
  }, [result.fileStats, searchQuery]);

  const toggleRow = (rowNumber: number) => {
    setExpandedRows((prev) => ({
      ...prev,
      [rowNumber]: !prev[rowNumber],
    }));
  };

  const renderStatus = (row: MasterAuditRow) => {
    if (row.status === 'MATCHED') {
      return (
        <span className="inline-flex items-center gap-1.5 text-xs font-medium text-emerald-700 whitespace-nowrap">
          <CheckCircle2 className="w-3.5 h-3.5 shrink-0" />
          Sama (A–P)
        </span>
      );
    }
    if (row.status === 'DIFF') {
      const diffLen = row.bestMatch?.diffs.length ?? 0;
      return (
        <span className="inline-flex items-center gap-1.5 text-xs font-medium text-amber-700 whitespace-nowrap">
          <AlertTriangle className="w-3.5 h-3.5 shrink-0" />
          Berbeza ({diffLen} kolum)
        </span>
      );
    }
    return (
      <span className="inline-flex items-center gap-1.5 text-xs font-medium text-red-700 whitespace-nowrap">
        <XCircle className="w-3.5 h-3.5 shrink-0" />
        Tiada Dalam XLSX
      </span>
    );
  };

  const { summary } = result;

  return (
    <section aria-label="Keputusan Semak Silang A hingga P" className="space-y-6">
      {/* Context & Export Bar */}
      <div className="flex flex-wrap items-center justify-between gap-4 border-b border-slate-200 pb-4">
        <div>
          <h2 className="text-lg font-semibold text-slate-900">
            Keputusan Semak Silang (Kolum A–P)
          </h2>
          <p className="text-xs text-slate-500 mt-1 flex flex-wrap items-center gap-2">
            <span>Sheet: {sheetTitle} ({sheetTab})</span>
            <span aria-hidden="true">·</span>
            <span>Folder Drive: {rootFolderName}</span>
            <span aria-hidden="true">·</span>
            <span className="tabular-nums">
              {summary.totalXlsxFiles} fail .xlsx dalam{' '}
              {summary.totalFoldersScanned} folder
            </span>
          </p>
        </div>

        <div className="flex flex-wrap items-center gap-2">
          {summary.diffCount > 0 && (
            <button
              type="button"
              onClick={() => exportAuditToCsv(result, 'diff')}
              className="px-3 py-2 text-xs font-medium text-slate-700 bg-white border border-slate-200 hover:bg-slate-50 rounded-md transition-colors inline-flex items-center gap-1.5 whitespace-nowrap shrink-0"
            >
              <Download className="w-3.5 h-3.5" />
              CSV Berbeza ({summary.diffCount})
            </button>
          )}
          {summary.missingCount > 0 && (
            <button
              type="button"
              onClick={() => exportAuditToCsv(result, 'missing')}
              className="px-3 py-2 text-xs font-medium text-slate-700 bg-white border border-slate-200 hover:bg-slate-50 rounded-md transition-colors inline-flex items-center gap-1.5 whitespace-nowrap shrink-0"
            >
              <Download className="w-3.5 h-3.5" />
              CSV Tiada ({summary.missingCount})
            </button>
          )}
          <button
            type="button"
            onClick={() => exportAuditToCsv(result, 'all')}
            className="px-3.5 py-2 text-xs font-medium text-white bg-slate-900 hover:bg-slate-800 rounded-md transition-colors inline-flex items-center gap-1.5 whitespace-nowrap shrink-0"
          >
            <Download className="w-3.5 h-3.5" />
            Eksport Laporan Penuh CSV
          </button>
        </div>
      </div>

      {/* 4-Column KPI Strip */}
      <div className="grid grid-cols-2 lg:grid-cols-4 border border-slate-200 bg-white rounded-lg divide-y lg:divide-y-0 lg:divide-x divide-slate-200">
        <div className="p-5">
          <div className="text-xs font-medium text-slate-500">
            Baris Google Sheet (A–P)
          </div>
          <div className="mt-2 flex items-baseline justify-between gap-2">
            <span className="text-2xl font-semibold text-slate-900 tabular-nums font-mono">
              {summary.totalMasterRows}
            </span>
            <span className="text-xs text-slate-500 tabular-nums">
              {summary.totalXlsxRows} baris .xlsx
            </span>
          </div>
        </div>

        <div className="p-5">
          <div className="text-xs font-medium text-slate-500">
            Sama Sepenuhnya (A–P)
          </div>
          <div className="mt-2 flex items-baseline justify-between gap-2">
            <span className="text-2xl font-semibold text-emerald-700 tabular-nums font-mono">
              {summary.matchedCount}
            </span>
            <span className="text-xs font-medium text-emerald-700 tabular-nums">
              {summary.matchRatePercent}% tepat
            </span>
          </div>
        </div>

        <div className="p-5">
          <div className="text-xs font-medium text-slate-500">
            Data Berbeza (Tidak Sama)
          </div>
          <div className="mt-2 flex items-baseline justify-between gap-2">
            <span className="text-2xl font-semibold text-amber-700 tabular-nums font-mono">
              {summary.diffCount}
            </span>
            <span className="text-xs text-slate-500">
              Ada sel A–P berbeza
            </span>
          </div>
        </div>

        <div className="p-5">
          <div className="text-xs font-medium text-slate-500">
            Tiada / Ekstra di XLSX
          </div>
          <div className="mt-2 flex items-baseline justify-between gap-2">
            <span className="text-2xl font-semibold text-red-700 tabular-nums font-mono">
              {summary.missingCount}
            </span>
            <span className="text-xs text-slate-500 tabular-nums">
              {summary.extraInXlsxCount} ekstra di XLSX
            </span>
          </div>
        </div>
      </div>

      {/* Filter Toolbar */}
      <div className="flex flex-col xl:flex-row xl:items-center justify-between gap-4">
        <div className="flex items-center gap-1 p-1 bg-slate-100 rounded-lg overflow-x-auto">
          <button
            type="button"
            onClick={() => setActiveTab('all')}
            className={`px-3 py-1.5 text-xs font-medium rounded-md transition-colors whitespace-nowrap shrink-0 ${
              activeTab === 'all'
                ? 'bg-white text-slate-900 shadow-xs'
                : 'text-slate-600 hover:text-slate-900'
            }`}
          >
            Semua ({summary.totalMasterRows})
          </button>
          <button
            type="button"
            onClick={() => setActiveTab('diff')}
            className={`px-3 py-1.5 text-xs font-medium rounded-md transition-colors whitespace-nowrap shrink-0 ${
              activeTab === 'diff'
                ? 'bg-white text-amber-700 shadow-xs'
                : 'text-slate-600 hover:text-slate-900'
            }`}
          >
            Berbeza ({summary.diffCount})
          </button>
          <button
            type="button"
            onClick={() => setActiveTab('missing')}
            className={`px-3 py-1.5 text-xs font-medium rounded-md transition-colors whitespace-nowrap shrink-0 ${
              activeTab === 'missing'
                ? 'bg-white text-red-700 shadow-xs'
                : 'text-slate-600 hover:text-slate-900'
            }`}
          >
            Tiada Dalam XLSX ({summary.missingCount})
          </button>
          <button
            type="button"
            onClick={() => setActiveTab('matched')}
            className={`px-3 py-1.5 text-xs font-medium rounded-md transition-colors whitespace-nowrap shrink-0 ${
              activeTab === 'matched'
                ? 'bg-white text-emerald-700 shadow-xs'
                : 'text-slate-600 hover:text-slate-900'
            }`}
          >
            Sama ({summary.matchedCount})
          </button>
          <button
            type="button"
            onClick={() => setActiveTab('extra')}
            className={`px-3 py-1.5 text-xs font-medium rounded-md transition-colors whitespace-nowrap shrink-0 ${
              activeTab === 'extra'
                ? 'bg-white text-slate-900 shadow-xs'
                : 'text-slate-600 hover:text-slate-900'
            }`}
          >
            Ekstra Dalam XLSX ({summary.extraInXlsxCount})
          </button>
          <button
            type="button"
            onClick={() => setActiveTab('files')}
            className={`px-3 py-1.5 text-xs font-medium rounded-md transition-colors whitespace-nowrap shrink-0 ${
              activeTab === 'files'
                ? 'bg-white text-slate-900 shadow-xs'
                : 'text-slate-600 hover:text-slate-900'
            }`}
          >
            Fail XLSX ({summary.totalXlsxFiles})
          </button>
        </div>

        <div className="flex flex-wrap items-center gap-3">
          {activeTab !== 'files' && result.fileStats.length > 1 && (
            <select
              value={fileFilter}
              onChange={(e) => setFileFilter(e.target.value)}
              aria-label="Tapis mengikut fail XLSX"
              className="px-3 py-2 text-xs bg-white border border-slate-200 rounded-md text-slate-700 max-w-[240px] focus:outline-none focus:ring-2 focus:ring-blue-600"
            >
              <option value="ALL">Semua Fail .xlsx</option>
              {result.fileStats.map((f) => (
                <option key={f.fileId} value={f.fileId}>
                  {f.fileName}
                </option>
              ))}
            </select>
          )}

          <div className="relative min-w-[220px] flex-1 sm:flex-initial">
            <Search className="w-4 h-4 text-slate-400 absolute left-3 top-1/2 -translate-y-1/2 pointer-events-none" />
            <input
              type="text"
              value={searchQuery}
              onChange={(e) => setSearchQuery(e.target.value)}
              placeholder="Cari data A–P atau nama fail..."
              className="w-full pl-9 pr-3 py-2 text-xs bg-white border border-slate-200 rounded-md focus:outline-none focus:ring-2 focus:ring-blue-600"
            />
          </div>
        </div>
      </div>

      {/* Main Comparison Table (All / Diff / Missing / Matched) */}
      {(activeTab === 'all' ||
        activeTab === 'diff' ||
        activeTab === 'missing' ||
        activeTab === 'matched') && (
        <div className="bg-white border border-slate-200 rounded-lg overflow-hidden">
          <div className="overflow-x-auto">
            <table className="w-full text-left border-collapse">
              <thead>
                <tr className="border-b border-slate-200 bg-slate-50 text-xs font-medium text-slate-600">
                  <th className="py-2.5 px-4 w-16 tabular-nums">Baris</th>
                  <th className="py-2.5 px-4">{result.keyHeader}</th>
                  <th className="py-2.5 px-4">Status (A–P)</th>
                  <th className="py-2.5 px-4">Fail .xlsx &amp; Sub-folder</th>
                  <th className="py-2.5 px-4">Perincian Perbezaan</th>
                  <th className="py-2.5 px-4 text-right w-28">Semak A–P</th>
                </tr>
              </thead>
              <tbody className="divide-y divide-slate-100 text-sm">
                {filteredMasterRows.length === 0 ? (
                  <tr>
                    <td
                      colSpan={6}
                      className="py-12 px-6 text-center text-sm text-slate-500"
                    >
                      Tiada rekod ditemui untuk paparan ini.
                    </td>
                  </tr>
                ) : (
                  filteredMasterRows.map((row) => {
                    const isExpanded = Boolean(expandedRows[row.rowNumber]);
                    const activeIdx = selectedMatchIdx[row.rowNumber] ?? 0;
                    const activeMatch =
                      row.matches[activeIdx] ?? row.bestMatch ?? null;

                    return (
                      <React.Fragment key={row.rowNumber}>
                        <tr
                          onClick={() => toggleRow(row.rowNumber)}
                          className="hover:bg-slate-50 transition-colors cursor-pointer"
                        >
                          <td className="py-2.5 px-4 text-xs text-slate-500 font-mono tabular-nums">
                            {row.rowNumber}
                          </td>
                          <td className="py-2.5 px-4 font-medium text-slate-900 max-w-[220px] truncate">
                            {row.keyValue}
                          </td>
                          <td className="py-2.5 px-4">{renderStatus(row)}</td>
                          <td className="py-2.5 px-4 text-xs text-slate-600 max-w-[280px]">
                            {activeMatch ? (
                              <div className="min-w-0">
                                <div className="font-medium text-slate-900 truncate">
                                  {activeMatch.xlsxRow.fileName} (Baris{' '}
                                  {activeMatch.xlsxRow.rowNumber})
                                </div>
                                <div className="text-slate-500 truncate mt-0.5">
                                  {activeMatch.xlsxRow.folderPath}
                                </div>
                              </div>
                            ) : (
                              <span className="text-slate-400">
                                Tidak ditemui dalam mana-mana .xlsx
                              </span>
                            )}
                          </td>
                          <td className="py-2.5 px-4 text-xs max-w-[320px]">
                            {row.status === 'MATCHED' ? (
                              <span className="text-slate-500">
                                {activeMatch &&
                                activeMatch.partialMatchedCols.length > 0
                                  ? `Semua 16 kolum (A–P) sama (${activeMatch.partialMatchedCols.length} padanan separa)`
                                  : 'Semua 16 kolum (A–P) sama'}
                              </span>
                            ) : row.status === 'DIFF' && activeMatch ? (
                              <div className="text-amber-800 space-y-0.5">
                                {activeMatch.diffs.slice(0, 2).map((d) => (
                                  <div key={d.colIndex} className="truncate">
                                    <span className="font-semibold">
                                      {d.colLetter} ({d.headerName}):
                                    </span>{' '}
                                    Sheet &ldquo;{d.sheetValue || '—'}&rdquo; ≠
                                    XLSX &ldquo;{d.xlsxValue || '—'}&rdquo;
                                  </div>
                                ))}
                                {activeMatch.diffs.length > 2 && (
                                  <div className="text-slate-500">
                                    +{activeMatch.diffs.length - 2} lagi kolum
                                    berbeza
                                  </div>
                                )}
                              </div>
                            ) : (
                              <span className="text-slate-400">—</span>
                            )}
                          </td>
                          <td className="py-2.5 px-4 text-right">
                            <button
                              type="button"
                              onClick={(e) => {
                                e.stopPropagation();
                                toggleRow(row.rowNumber);
                              }}
                              className="px-2.5 py-1 text-xs font-medium text-slate-700 hover:text-slate-900 hover:bg-slate-200/60 rounded inline-flex items-center gap-1 whitespace-nowrap"
                            >
                              {isExpanded ? (
                                <>
                                  Tutup
                                  <ChevronDown className="w-3.5 h-3.5" />
                                </>
                              ) : (
                                <>
                                  Lihat A–P
                                  <ChevronRight className="w-3.5 h-3.5" />
                                </>
                              )}
                            </button>
                          </td>
                        </tr>

                        {/* Expanded Side-by-Side A..P Inspector */}
                        {isExpanded && (
                          <tr className="bg-slate-50/70">
                            <td
                              colSpan={6}
                              className="px-6 py-4 border-t border-slate-200"
                            >
                              {row.matches.length > 1 && (
                                <div className="mb-3 flex flex-wrap items-center gap-2 text-xs">
                                  <span className="font-medium text-slate-700">
                                    Dijumpai dalam {row.matches.length} rekod
                                    .xlsx:
                                  </span>
                                  {row.matches.map((m, idx) => (
                                    <button
                                      key={`${m.xlsxRow.fileId}-${m.xlsxRow.rowNumber}-${idx}`}
                                      type="button"
                                      onClick={() =>
                                        setSelectedMatchIdx((prev) => ({
                                          ...prev,
                                          [row.rowNumber]: idx,
                                        }))
                                      }
                                      className={`px-2.5 py-1 rounded border text-xs transition-colors ${
                                        idx === activeIdx
                                          ? 'bg-white border-blue-600 text-blue-700 font-medium'
                                          : 'bg-white border-slate-200 text-slate-600 hover:text-slate-900'
                                      }`}
                                    >
                                      {m.xlsxRow.fileName} (Baris{' '}
                                      {m.xlsxRow.rowNumber})
                                    </button>
                                  ))}
                                </div>
                              )}

                              <div className="bg-white border border-slate-200 rounded-md overflow-hidden">
                                <div className="px-4 py-2.5 bg-slate-50 border-b border-slate-200 flex flex-wrap items-center justify-between gap-2 text-xs">
                                  <span className="font-semibold text-slate-900">
                                    Perbandingan Lengkap Kolum A hingga P —
                                    Baris Sheet {row.rowNumber}
                                  </span>
                                  {activeMatch?.xlsxRow.webViewLink && (
                                    <a
                                      href={activeMatch.xlsxRow.webViewLink}
                                      target="_blank"
                                      rel="noopener noreferrer"
                                      className="text-blue-700 hover:underline font-medium inline-flex items-center gap-1"
                                    >
                                      Buka {activeMatch.xlsxRow.fileName}
                                      <ExternalLink className="w-3 h-3" />
                                    </a>
                                  )}
                                </div>

                                <div className="overflow-x-auto">
                                  <table className="w-full text-left border-collapse text-xs">
                                    <thead>
                                      <tr className="border-b border-slate-200 text-slate-500 bg-white">
                                        <th className="py-2 px-3 w-14">Kolum</th>
                                        <th className="py-2 px-3 w-48">
                                          Tajuk Medan
                                        </th>
                                        <th className="py-2 px-3">
                                          Google Sheet (Master)
                                        </th>
                                        <th className="py-2 px-3">
                                          Fail .xlsx (Drive)
                                        </th>
                                        <th className="py-2 px-3 w-28">
                                          Status
                                        </th>
                                      </tr>
                                    </thead>
                                    <tbody className="divide-y divide-slate-100">
                                      {COL_LETTERS.map((letter, colIdx) => {
                                        const sheetVal =
                                          row.cols[colIdx] ?? '';
                                        const xlsxVal = activeMatch
                                          ? activeMatch.xlsxRow.cols[colIdx] ??
                                            ''
                                          : '—';
                                        const isDiff = activeMatch
                                          ? activeMatch.diffs.some(
                                              (d) => d.colIndex === colIdx
                                            )
                                          : false;
                                        const isPartial = activeMatch
                                          ? activeMatch.partialMatchedCols.includes(
                                              colIdx
                                            )
                                          : false;

                                        return (
                                          <tr
                                            key={letter}
                                            className={
                                              isDiff
                                                ? 'bg-red-50/60'
                                                : isPartial
                                                ? 'bg-emerald-50/40'
                                                : 'bg-white'
                                            }
                                          >
                                            <td className="py-1.5 px-3 font-mono font-semibold text-slate-700">
                                              {letter}
                                            </td>
                                            <td className="py-1.5 px-3 text-slate-600">
                                              {result.headers[colIdx]}
                                            </td>
                                            <td className="py-1.5 px-3 font-mono text-slate-900">
                                              {sheetVal || (
                                                <span className="text-slate-400">
                                                  (kosong)
                                                </span>
                                              )}
                                            </td>
                                            <td className="py-1.5 px-3 font-mono text-slate-900">
                                              {activeMatch ? (
                                                xlsxVal || (
                                                  <span className="text-slate-400">
                                                    (kosong)
                                                  </span>
                                                )
                                              ) : (
                                                <span className="text-slate-400">
                                                  —
                                                </span>
                                              )}
                                            </td>
                                            <td className="py-1.5 px-3">
                                              {!activeMatch ? (
                                                <span className="text-slate-400">
                                                  Tiada
                                                </span>
                                              ) : isDiff ? (
                                                <span className="font-medium text-red-700">
                                                  Berbeza
                                                </span>
                                              ) : isPartial ? (
                                                <span className="font-medium text-emerald-700">
                                                  Sama (Separa)
                                                </span>
                                              ) : (
                                                <span className="text-emerald-700">
                                                  Sama
                                                </span>
                                              )}
                                            </td>
                                          </tr>
                                        );
                                      })}
                                    </tbody>
                                  </table>
                                </div>
                              </div>
                            </td>
                          </tr>
                        )}
                      </React.Fragment>
                    );
                  })
                )}
              </tbody>
            </table>
          </div>
        </div>
      )}

      {/* Extra Rows Found in XLSX But Not in Google Sheet */}
      {activeTab === 'extra' && (
        <div className="space-y-3">
          <div className="flex flex-wrap items-center justify-between gap-3">
            <p className="text-xs text-slate-600">
              Baris di bawah wujud di dalam fail .xlsx dalam folder Drive,
              tetapi tiada dalam Master Google Sheet.
            </p>
            <button
              type="button"
              onClick={() => exportAuditToCsv(result, 'extra')}
              disabled={result.extraXlsxRows.length === 0}
              className="px-3 py-1.5 text-xs font-medium text-slate-700 bg-white border border-slate-200 hover:bg-slate-50 disabled:opacity-40 rounded-md inline-flex items-center gap-1.5 whitespace-nowrap shrink-0"
            >
              <Download className="w-3.5 h-3.5" />
              Eksport Ekstra CSV
            </button>
          </div>

          <div className="bg-white border border-slate-200 rounded-lg overflow-hidden">
            <div className="overflow-x-auto">
              <table className="w-full text-left border-collapse">
                <thead>
                  <tr className="border-b border-slate-200 bg-slate-50 text-xs font-medium text-slate-600">
                    <th className="py-2.5 px-4">Fail .xlsx &amp; Lokasi</th>
                    <th className="py-2.5 px-4 tabular-nums">Baris XLSX</th>
                    <th className="py-2.5 px-4">Kolum A</th>
                    <th className="py-2.5 px-4">Kolum B</th>
                    <th className="py-2.5 px-4">Kolum C</th>
                    <th className="py-2.5 px-4">Kolum D</th>
                    <th className="py-2.5 px-4 text-right">Pautan</th>
                  </tr>
                </thead>
                <tbody className="divide-y divide-slate-100 text-xs">
                  {filteredExtraRows.length === 0 ? (
                    <tr>
                      <td
                        colSpan={7}
                        className="py-12 px-6 text-center text-sm text-slate-500"
                      >
                        Tiada baris ekstra ditemui. Semua data dalam fail .xlsx
                        sepadan dengan Google Sheet.
                      </td>
                    </tr>
                  ) : (
                    filteredExtraRows.map((xRow, idx) => (
                      <tr
                        key={`${xRow.fileId}-${xRow.rowNumber}-${idx}`}
                        className="hover:bg-slate-50 transition-colors"
                      >
                        <td className="py-2.5 px-4 max-w-[260px]">
                          <div className="font-medium text-slate-900 truncate">
                            {xRow.fileName}
                          </div>
                          <div className="text-slate-500 truncate mt-0.5">
                            {xRow.folderPath} · {xRow.xlsxSheetName}
                          </div>
                        </td>
                        <td className="py-2.5 px-4 font-mono text-slate-600 tabular-nums">
                          {xRow.rowNumber}
                        </td>
                        <td className="py-2.5 px-4 text-slate-900 max-w-[160px] truncate">
                          {xRow.cols[0] || '—'}
                        </td>
                        <td className="py-2.5 px-4 text-slate-700 max-w-[160px] truncate">
                          {xRow.cols[1] || '—'}
                        </td>
                        <td className="py-2.5 px-4 text-slate-700 max-w-[160px] truncate">
                          {xRow.cols[2] || '—'}
                        </td>
                        <td className="py-2.5 px-4 text-slate-700 max-w-[160px] truncate">
                          {xRow.cols[3] || '—'}
                        </td>
                        <td className="py-2.5 px-4 text-right">
                          {xRow.webViewLink ? (
                            <a
                              href={xRow.webViewLink}
                              target="_blank"
                              rel="noopener noreferrer"
                              className="text-blue-700 hover:underline inline-flex items-center gap-1 whitespace-nowrap"
                            >
                              Buka
                              <ExternalLink className="w-3 h-3" />
                            </a>
                          ) : (
                            '—'
                          )}
                        </td>
                      </tr>
                    ))
                  )}
                </tbody>
              </table>
            </div>
          </div>
        </div>
      )}

      {/* Scanned XLSX Files List */}
      {activeTab === 'files' && (
        <div className="bg-white border border-slate-200 rounded-lg overflow-hidden">
          <div className="overflow-x-auto">
            <table className="w-full text-left border-collapse">
              <thead>
                <tr className="border-b border-slate-200 bg-slate-50 text-xs font-medium text-slate-600">
                  <th className="py-2.5 px-4">Fail .xlsx</th>
                  <th className="py-2.5 px-4">Laluan Folder &amp; Sub-folder</th>
                  <th className="py-2.5 px-4 text-right tabular-nums">
                    Baris Data
                  </th>
                  <th className="py-2.5 px-4 text-right tabular-nums">Sama</th>
                  <th className="py-2.5 px-4 text-right tabular-nums">
                    Berbeza
                  </th>
                  <th className="py-2.5 px-4 text-right tabular-nums">
                    Ekstra
                  </th>
                  <th className="py-2.5 px-4 text-right">Tindakan</th>
                </tr>
              </thead>
              <tbody className="divide-y divide-slate-100 text-xs">
                {filteredFiles.length === 0 ? (
                  <tr>
                    <td
                      colSpan={7}
                      className="py-12 px-6 text-center text-sm text-slate-500"
                    >
                      Tiada fail .xlsx ditemui dalam folder yang diimbas.
                    </td>
                  </tr>
                ) : (
                  filteredFiles.map((f) => (
                    <tr
                      key={f.fileId}
                      className="hover:bg-slate-50 transition-colors"
                    >
                      <td className="py-2.5 px-4">
                        <div className="flex items-center gap-2 font-medium text-slate-900">
                          <FileSpreadsheet className="w-4 h-4 text-emerald-700 shrink-0" />
                          <span className="truncate max-w-[240px]">
                            {f.fileName}
                          </span>
                        </div>
                        {f.parseError && (
                          <div className="text-red-600 mt-0.5">
                            Ralat: {f.parseError}
                          </div>
                        )}
                      </td>
                      <td className="py-2.5 px-4 text-slate-600 max-w-[300px] truncate">
                        {f.folderPath}
                      </td>
                      <td className="py-2.5 px-4 text-right font-mono tabular-nums text-slate-700">
                        {f.totalDataRows}
                      </td>
                      <td className="py-2.5 px-4 text-right font-mono tabular-nums text-emerald-700 font-medium">
                        {f.matchedRows}
                      </td>
                      <td className="py-2.5 px-4 text-right font-mono tabular-nums text-amber-700 font-medium">
                        {f.diffRows}
                      </td>
                      <td className="py-2.5 px-4 text-right font-mono tabular-nums text-slate-700">
                        {f.extraRows}
                      </td>
                      <td className="py-2.5 px-4 text-right">
                        <div className="inline-flex items-center gap-2">
                          <button
                            type="button"
                            onClick={() => {
                              setFileFilter(f.fileId);
                              setActiveTab('all');
                            }}
                            className="px-2.5 py-1 text-xs font-medium text-slate-700 border border-slate-200 rounded bg-white hover:bg-slate-50 whitespace-nowrap"
                          >
                            Tapis
                          </button>
                          {f.webViewLink && (
                            <a
                              href={f.webViewLink}
                              target="_blank"
                              rel="noopener noreferrer"
                              className="p-1 text-slate-500 hover:text-blue-700"
                              aria-label={`Buka fail ${f.fileName}`}
                            >
                              <ExternalLink className="w-3.5 h-3.5" />
                            </a>
                          )}
                        </div>
                      </td>
                    </tr>
                  ))
                )}
              </tbody>
            </table>
          </div>
        </div>
      )}
    </section>
  );
};
