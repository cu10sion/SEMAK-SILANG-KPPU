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
import { CrossCheckResult, MasterAuditRow } from '../types/audit';
import { exportAuditToCsv } from '../lib/crossCheck';

type ResultTab =
  | 'all'
  | 'diff'
  | 'missing'
  | 'matched'
  | 'extra'
  | 'sources';

interface AuditResultsViewProps {
  result: CrossCheckResult;
  sheet1Label: string;
  source2Label: string;
}

export const AuditResultsView: React.FC<AuditResultsViewProps> = ({
  result,
  sheet1Label,
  source2Label,
}) => {
  const [activeTab, setActiveTab] = useState<ResultTab>(() =>
    result.summary.diffCount > 0
      ? 'diff'
      : result.summary.missingCount > 0
      ? 'missing'
      : 'all'
  );
  const [searchQuery, setSearchQuery] = useState('');
  const [sourceFilter, setSourceFilter] = useState<string>('ALL');
  const [expandedRows, setExpandedRows] = useState<Record<number, boolean>>({});
  const [selectedMatchIdx, setSelectedMatchIdx] = useState<
    Record<number, number>
  >({});
  const [page, setPage] = useState<number>(1);
  const PAGE_SIZE = 100;

  const isGsheet2 = result.summary.secondSourceType === 'gsheet';
  const source2ShortName = isGsheet2 ? 'Sheet 2' : 'XLSX';

  const filteredMasterRows = useMemo(() => {
    const q = searchQuery.trim().toLowerCase();
    return result.masterRows.filter((row) => {
      if (activeTab === 'diff' && row.status !== 'DIFF') return false;
      if (activeTab === 'missing' && row.status !== 'MISSING') return false;
      if (activeTab === 'matched' && row.status !== 'MATCHED') return false;

      if (sourceFilter !== 'ALL') {
        const hasSource = row.matches.some(
          (m) => m.source2Row.sourceId === sourceFilter
        );
        if (!hasSource) return false;
      }

      if (!q) return true;
      const inCols = row.slicedCols.some((c) => c.toLowerCase().includes(q));
      const inSource = row.matches.some(
        (m) =>
          m.source2Row.sourceName.toLowerCase().includes(q) ||
          m.source2Row.sourceLocation.toLowerCase().includes(q)
      );
      return inCols || inSource;
    });
  }, [result.masterRows, activeTab, searchQuery, sourceFilter]);

  const filteredExtraRows = useMemo(() => {
    const q = searchQuery.trim().toLowerCase();
    return result.extraSource2Rows.filter((item) => {
      if (sourceFilter !== 'ALL' && item.row.sourceId !== sourceFilter) {
        return false;
      }
      if (!q) return true;
      return (
        item.row.sourceName.toLowerCase().includes(q) ||
        item.row.sourceLocation.toLowerCase().includes(q) ||
        item.slicedCols.some((c) => c.toLowerCase().includes(q))
      );
    });
  }, [result.extraSource2Rows, searchQuery, sourceFilter]);

  const filteredSources = useMemo(() => {
    const q = searchQuery.trim().toLowerCase();
    if (!q) return result.sourceStats;
    return result.sourceStats.filter(
      (s) =>
        s.sourceName.toLowerCase().includes(q) ||
        s.sourceLocation.toLowerCase().includes(q)
    );
  }, [result.sourceStats, searchQuery]);

  React.useEffect(() => {
    setPage(1);
  }, [activeTab, searchQuery, sourceFilter]);

  const totalMasterPages = Math.max(
    1,
    Math.ceil(filteredMasterRows.length / PAGE_SIZE)
  );
  const pagedMasterRows = useMemo(() => {
    const start = (page - 1) * PAGE_SIZE;
    return filteredMasterRows.slice(start, start + PAGE_SIZE);
  }, [filteredMasterRows, page]);

  const totalExtraPages = Math.max(
    1,
    Math.ceil(filteredExtraRows.length / PAGE_SIZE)
  );
  const pagedExtraRows = useMemo(() => {
    const start = (page - 1) * PAGE_SIZE;
    return filteredExtraRows.slice(start, start + PAGE_SIZE);
  }, [filteredExtraRows, page]);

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
          Sama ({result.summary.range1Label})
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
        Tiada Dalam {source2ShortName}
      </span>
    );
  };

  const { summary } = result;
  const rangeDisplay =
    summary.range1Label === summary.range2Label
      ? `Kolum ${summary.range1Label}`
      : `Sheet 1: ${summary.range1Label} ↔ ${source2ShortName}: ${summary.range2Label}`;

  const previewExtraColsCount = Math.min(4, result.headers.length);

  return (
    <section aria-label="Keputusan Semak Silang" className="space-y-6">
      {/* Context & Export Bar */}
      <div className="flex flex-wrap items-center justify-between gap-4 border-b border-slate-200 pb-4">
        <div>
          <h2 className="text-lg font-semibold text-slate-900">
            Keputusan Semak Silang ({rangeDisplay})
          </h2>
          <p className="text-xs text-slate-500 mt-1 flex flex-wrap items-center gap-2">
            <span>Sheet 1: {sheet1Label}</span>
            <span aria-hidden="true">·</span>
            <span>
              {isGsheet2 ? 'Sheet 2' : 'Folder Drive'}: {source2Label}
            </span>
            <span aria-hidden="true">·</span>
            <span className="tabular-nums">
              {summary.colCount} kolum disemak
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
            Baris Sheet 1 ({summary.range1Label})
          </div>
          <div className="mt-2 flex items-baseline justify-between gap-2">
            <span className="text-2xl font-semibold text-slate-900 tabular-nums font-mono">
              {summary.totalMasterRows}
            </span>
            <span className="text-xs text-slate-500 tabular-nums">
              {summary.totalSource2Rows} baris {source2ShortName}
            </span>
          </div>
        </div>

        <div className="p-5">
          <div className="text-xs font-medium text-slate-500">
            Sama Sepenuhnya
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
              Ada sel {summary.range1Label} berbeza
            </span>
          </div>
        </div>

        <div className="p-5">
          <div className="text-xs font-medium text-slate-500">
            Tiada / Ekstra di {source2ShortName}
          </div>
          <div className="mt-2 flex items-baseline justify-between gap-2">
            <span className="text-2xl font-semibold text-red-700 tabular-nums font-mono">
              {summary.missingCount}
            </span>
            <span className="text-xs text-slate-500 tabular-nums">
              {summary.extraInSource2Count} ekstra di {source2ShortName}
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
            Tiada Dalam {source2ShortName} ({summary.missingCount})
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
            Ekstra di {source2ShortName} ({summary.extraInSource2Count})
          </button>
          {!isGsheet2 && (
            <button
              type="button"
              onClick={() => setActiveTab('sources')}
              className={`px-3 py-1.5 text-xs font-medium rounded-md transition-colors whitespace-nowrap shrink-0 ${
                activeTab === 'sources'
                  ? 'bg-white text-slate-900 shadow-xs'
                  : 'text-slate-600 hover:text-slate-900'
              }`}
            >
              Fail XLSX ({summary.totalSource2Files})
            </button>
          )}
        </div>

        <div className="flex flex-wrap items-center gap-3">
          {activeTab !== 'sources' && result.sourceStats.length > 1 && (
            <select
              value={sourceFilter}
              onChange={(e) => setSourceFilter(e.target.value)}
              aria-label="Tapis mengikut fail"
              className="px-3 py-2 text-xs bg-white border border-slate-200 rounded-md text-slate-700 max-w-[240px] focus:outline-none focus:ring-2 focus:ring-blue-600"
            >
              <option value="ALL">Semua Fail .xlsx</option>
              {result.sourceStats.map((s) => (
                <option key={s.sourceId} value={s.sourceId}>
                  {s.sourceName}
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
              placeholder={`Cari data ${summary.range1Label}...`}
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
                  <th className="py-2.5 px-4">Status ({summary.range1Label})</th>
                  <th className="py-2.5 px-4">
                    {isGsheet2
                      ? 'Padanan Google Sheet 2'
                      : 'Fail .xlsx & Sub-folder'}
                  </th>
                  <th className="py-2.5 px-4">Perincian Perbezaan</th>
                  <th className="py-2.5 px-4 text-right w-32">
                    Semak {summary.range1Label}
                  </th>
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
                  pagedMasterRows.map((row) => {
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
                                  {activeMatch.source2Row.sourceName} (Baris{' '}
                                  {activeMatch.source2Row.rowNumber})
                                </div>
                                <div className="text-slate-500 truncate mt-0.5">
                                  {activeMatch.source2Row.sourceLocation}
                                </div>
                              </div>
                            ) : (
                              <span className="text-slate-400">
                                Tidak ditemui dalam {source2ShortName}
                              </span>
                            )}
                          </td>
                          <td className="py-2.5 px-4 text-xs max-w-[320px]">
                            {row.status === 'MATCHED' ? (
                              <span className="text-slate-500">
                                {activeMatch &&
                                activeMatch.partialMatchedOffsets.length > 0
                                  ? `Semua ${summary.colCount} kolum sama (${activeMatch.partialMatchedOffsets.length} padanan separa)`
                                  : `Semua ${summary.colCount} kolum (${summary.range1Label}) sama`}
                              </span>
                            ) : row.status === 'DIFF' && activeMatch ? (
                              <div className="text-amber-800 space-y-0.5">
                                {activeMatch.diffs.slice(0, 2).map((d) => (
                                  <div key={d.offsetIndex} className="truncate">
                                    <span className="font-semibold">
                                      {d.col1Letter} ({d.headerName}):
                                    </span>{' '}
                                    Sheet 1 &ldquo;{d.sheet1Value || '—'}&rdquo;
                                    ≠ {source2ShortName} &ldquo;
                                    {d.source2Value || '—'}&rdquo;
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
                                  Lihat {summary.range1Label}
                                  <ChevronRight className="w-3.5 h-3.5" />
                                </>
                              )}
                            </button>
                          </td>
                        </tr>

                        {/* Expanded Side-by-Side Column Range Inspector */}
                        {isExpanded && (
                          <tr className="bg-slate-50/70">
                            <td
                              colSpan={6}
                              className="px-6 py-4 border-t border-slate-200"
                            >
                              {row.matches.length > 1 && (
                                <div className="mb-3 flex flex-wrap items-center gap-2 text-xs">
                                  <span className="font-medium text-slate-700">
                                    Dijumpai dalam {row.matches.length} rekod{' '}
                                    {source2ShortName}:
                                  </span>
                                  {row.matches.map((m, idx) => (
                                    <button
                                      key={`${m.source2Row.sourceId}-${m.source2Row.rowNumber}-${idx}`}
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
                                      {m.source2Row.sourceName} (Baris{' '}
                                      {m.source2Row.rowNumber})
                                    </button>
                                  ))}
                                </div>
                              )}

                              <div className="bg-white border border-slate-200 rounded-md overflow-hidden">
                                <div className="px-4 py-2.5 bg-slate-50 border-b border-slate-200 flex flex-wrap items-center justify-between gap-2 text-xs">
                                  <span className="font-semibold text-slate-900">
                                    Perbandingan Kolum {summary.range1Label} —
                                    Baris Sheet 1: {row.rowNumber}
                                    {activeMatch
                                      ? ` ↔ Baris ${source2ShortName}: ${activeMatch.source2Row.rowNumber}`
                                      : ''}
                                  </span>
                                  {activeMatch?.source2Row.webViewLink && (
                                    <a
                                      href={activeMatch.source2Row.webViewLink}
                                      target="_blank"
                                      rel="noopener noreferrer"
                                      className="text-blue-700 hover:underline font-medium inline-flex items-center gap-1"
                                    >
                                      Buka {activeMatch.source2Row.sourceName}
                                      <ExternalLink className="w-3 h-3" />
                                    </a>
                                  )}
                                </div>

                                <div className="overflow-x-auto">
                                  <table className="w-full text-left border-collapse text-xs">
                                    <thead>
                                      <tr className="border-b border-slate-200 text-slate-500 bg-white">
                                        <th className="py-2 px-3 w-20">Kolum</th>
                                        <th className="py-2 px-3 w-48">
                                          Tajuk Medan
                                        </th>
                                        <th className="py-2 px-3">
                                          Google Sheet 1
                                        </th>
                                        <th className="py-2 px-3">
                                          {isGsheet2
                                            ? 'Google Sheet 2'
                                            : 'Fail .xlsx (Drive)'}
                                        </th>
                                        <th className="py-2 px-3 w-28">
                                          Status
                                        </th>
                                      </tr>
                                    </thead>
                                    <tbody className="divide-y divide-slate-100">
                                      {result.col1Letters.map((letter1, idx) => {
                                        const letter2 =
                                          result.col2Letters[idx];
                                        const sheet1Val =
                                          row.slicedCols[idx] ?? '';
                                        const source2Val = activeMatch
                                          ? activeMatch.slicedCols[idx] ?? ''
                                          : '—';
                                        const isDiff = activeMatch
                                          ? activeMatch.diffs.some(
                                              (d) => d.offsetIndex === idx
                                            )
                                          : false;
                                        const isPartial = activeMatch
                                          ? activeMatch.partialMatchedOffsets.includes(
                                              idx
                                            )
                                          : false;

                                        return (
                                          <tr
                                            key={`${letter1}-${idx}`}
                                            className={
                                              isDiff
                                                ? 'bg-red-50/60'
                                                : isPartial
                                                ? 'bg-emerald-50/40'
                                                : 'bg-white'
                                            }
                                          >
                                            <td className="py-1.5 px-3 font-mono font-semibold text-slate-700 whitespace-nowrap">
                                              {letter1 === letter2
                                                ? letter1
                                                : `${letter1} → ${letter2}`}
                                            </td>
                                            <td className="py-1.5 px-3 text-slate-600">
                                              {result.headers[idx]}
                                            </td>
                                            <td className="py-1.5 px-3 font-mono text-slate-900">
                                              {sheet1Val || (
                                                <span className="text-slate-400">
                                                  (kosong)
                                                </span>
                                              )}
                                            </td>
                                            <td className="py-1.5 px-3 font-mono text-slate-900">
                                              {activeMatch ? (
                                                source2Val || (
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
          {filteredMasterRows.length > PAGE_SIZE && (
            <div className="px-4 py-3 border-t border-slate-200 bg-slate-50 flex flex-wrap items-center justify-between gap-3 text-xs text-slate-600">
              <span className="tabular-nums">
                Menunjukkan {(page - 1) * PAGE_SIZE + 1}–
                {Math.min(page * PAGE_SIZE, filteredMasterRows.length)} daripada{' '}
                {filteredMasterRows.length} baris
              </span>
              <div className="flex items-center gap-2">
                <button
                  type="button"
                  disabled={page <= 1}
                  onClick={() => setPage((p) => Math.max(1, p - 1))}
                  className="px-3 py-1.5 bg-white border border-slate-200 rounded hover:bg-slate-100 disabled:opacity-40 font-medium"
                >
                  Sebelum
                </button>
                <span className="tabular-nums font-mono">
                  {page} / {totalMasterPages}
                </span>
                <button
                  type="button"
                  disabled={page >= totalMasterPages}
                  onClick={() =>
                    setPage((p) => Math.min(totalMasterPages, p + 1))
                  }
                  className="px-3 py-1.5 bg-white border border-slate-200 rounded hover:bg-slate-100 disabled:opacity-40 font-medium"
                >
                  Seterusnya
                </button>
              </div>
            </div>
          )}
        </div>
      )}

      {/* Extra Rows Found in Source 2 But Not in Sheet 1 */}
      {activeTab === 'extra' && (
        <div className="space-y-3">
          <div className="flex flex-wrap items-center justify-between gap-3">
            <p className="text-xs text-slate-600">
              Baris di bawah wujud di dalam {source2ShortName} tetapi tiada dalam
              Google Sheet 1.
            </p>
            <button
              type="button"
              onClick={() => exportAuditToCsv(result, 'extra')}
              disabled={result.extraSource2Rows.length === 0}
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
                    <th className="py-2.5 px-4">
                      {isGsheet2 ? 'Sheet 2 & Tab' : 'Fail .xlsx & Lokasi'}
                    </th>
                    <th className="py-2.5 px-4 tabular-nums">Baris</th>
                    {Array.from({ length: previewExtraColsCount }).map(
                      (_, idx) => (
                        <th key={idx} className="py-2.5 px-4">
                          {result.col2Letters[idx]}: {result.headers[idx]}
                        </th>
                      )
                    )}
                    <th className="py-2.5 px-4 text-right">Pautan</th>
                  </tr>
                </thead>
                <tbody className="divide-y divide-slate-100 text-xs">
                  {filteredExtraRows.length === 0 ? (
                    <tr>
                      <td
                        colSpan={3 + previewExtraColsCount}
                        className="py-12 px-6 text-center text-sm text-slate-500"
                      >
                        Tiada baris ekstra ditemui. Semua data dalam{' '}
                        {source2ShortName} sepadan dengan Google Sheet 1.
                      </td>
                    </tr>
                  ) : (
                    pagedExtraRows.map((item, idx) => (
                      <tr
                        key={`${item.row.sourceId}-${item.row.rowNumber}-${idx}`}
                        className="hover:bg-slate-50 transition-colors"
                      >
                        <td className="py-2.5 px-4 max-w-[260px]">
                          <div className="font-medium text-slate-900 truncate">
                            {item.row.sourceName}
                          </div>
                          <div className="text-slate-500 truncate mt-0.5">
                            {item.row.sourceLocation}
                            {!isGsheet2 ? ` · ${item.row.sheetTabName}` : ''}
                          </div>
                        </td>
                        <td className="py-2.5 px-4 font-mono text-slate-600 tabular-nums">
                          {item.row.rowNumber}
                        </td>
                        {Array.from({ length: previewExtraColsCount }).map(
                          (_, cIdx) => (
                            <td
                              key={cIdx}
                              className="py-2.5 px-4 text-slate-800 max-w-[160px] truncate"
                            >
                              {item.slicedCols[cIdx] || '—'}
                            </td>
                          )
                        )}
                        <td className="py-2.5 px-4 text-right">
                          {item.row.webViewLink ? (
                            <a
                              href={item.row.webViewLink}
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
            {filteredExtraRows.length > PAGE_SIZE && (
              <div className="px-4 py-3 border-t border-slate-200 bg-slate-50 flex flex-wrap items-center justify-between gap-3 text-xs text-slate-600">
                <span className="tabular-nums">
                  Menunjukkan {(page - 1) * PAGE_SIZE + 1}–
                  {Math.min(page * PAGE_SIZE, filteredExtraRows.length)}{' '}
                  daripada {filteredExtraRows.length} baris
                </span>
                <div className="flex items-center gap-2">
                  <button
                    type="button"
                    disabled={page <= 1}
                    onClick={() => setPage((p) => Math.max(1, p - 1))}
                    className="px-3 py-1.5 bg-white border border-slate-200 rounded hover:bg-slate-100 disabled:opacity-40 font-medium"
                  >
                    Sebelum
                  </button>
                  <span className="tabular-nums font-mono">
                    {page} / {totalExtraPages}
                  </span>
                  <button
                    type="button"
                    disabled={page >= totalExtraPages}
                    onClick={() =>
                      setPage((p) => Math.min(totalExtraPages, p + 1))
                    }
                    className="px-3 py-1.5 bg-white border border-slate-200 rounded hover:bg-slate-100 disabled:opacity-40 font-medium"
                  >
                    Seterusnya
                  </button>
                </div>
              </div>
            )}
          </div>
        </div>
      )}

      {/* Scanned XLSX Files List */}
      {activeTab === 'sources' && !isGsheet2 && (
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
                {filteredSources.length === 0 ? (
                  <tr>
                    <td
                      colSpan={7}
                      className="py-12 px-6 text-center text-sm text-slate-500"
                    >
                      Tiada fail .xlsx ditemui dalam folder yang diimbas.
                    </td>
                  </tr>
                ) : (
                  filteredSources.map((s) => (
                    <tr
                      key={s.sourceId}
                      className="hover:bg-slate-50 transition-colors"
                    >
                      <td className="py-2.5 px-4">
                        <div className="flex items-center gap-2 font-medium text-slate-900">
                          <FileSpreadsheet className="w-4 h-4 text-emerald-700 shrink-0" />
                          <span className="truncate max-w-[240px]">
                            {s.sourceName}
                          </span>
                        </div>
                        {s.parseError && (
                          <div className="text-red-600 mt-0.5">
                            Ralat: {s.parseError}
                          </div>
                        )}
                      </td>
                      <td className="py-2.5 px-4 text-slate-600 max-w-[300px] truncate">
                        {s.sourceLocation}
                      </td>
                      <td className="py-2.5 px-4 text-right font-mono tabular-nums text-slate-700">
                        {s.totalDataRows}
                      </td>
                      <td className="py-2.5 px-4 text-right font-mono tabular-nums text-emerald-700 font-medium">
                        {s.matchedRows}
                      </td>
                      <td className="py-2.5 px-4 text-right font-mono tabular-nums text-amber-700 font-medium">
                        {s.diffRows}
                      </td>
                      <td className="py-2.5 px-4 text-right font-mono tabular-nums text-slate-700">
                        {s.extraRows}
                      </td>
                      <td className="py-2.5 px-4 text-right">
                        <div className="inline-flex items-center gap-2">
                          <button
                            type="button"
                            onClick={() => {
                              setSourceFilter(s.sourceId);
                              setActiveTab('all');
                            }}
                            className="px-2.5 py-1 text-xs font-medium text-slate-700 border border-slate-200 rounded bg-white hover:bg-slate-50 whitespace-nowrap"
                          >
                            Tapis
                          </button>
                          {s.webViewLink && (
                            <a
                              href={s.webViewLink}
                              target="_blank"
                              rel="noopener noreferrer"
                              className="p-1 text-slate-500 hover:text-blue-700"
                              aria-label={`Buka fail ${s.sourceName}`}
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
