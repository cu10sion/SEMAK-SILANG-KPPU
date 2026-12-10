import React, { useEffect, useState } from 'react';
import { FileSpreadsheet, Loader2, Search, X } from 'lucide-react';
import { DriveFileSummary } from '../types/audit';
import { GoogleAuthExpiredError, listSpreadsheets } from '../lib/googleWorkspace';

interface SpreadsheetPickerModalProps {
  isOpen: boolean;
  accessToken: string;
  onClose: () => void;
  onSelect: (spreadsheetId: string) => void;
  onAuthExpired: () => void;
}

export const SpreadsheetPickerModal: React.FC<SpreadsheetPickerModalProps> = ({
  isOpen,
  accessToken,
  onClose,
  onSelect,
  onAuthExpired,
}) => {
  const [search, setSearch] = useState('');
  const [files, setFiles] = useState<DriveFileSummary[]>([]);
  const [loading, setLoading] = useState(false);
  const [error, setError] = useState<string | null>(null);

  const loadFiles = async (query: string) => {
    setLoading(true);
    setError(null);
    try {
      const results = await listSpreadsheets(accessToken, query);
      setFiles(results);
    } catch (err) {
      if (err instanceof GoogleAuthExpiredError) {
        onAuthExpired();
        onClose();
        return;
      }
      setError(
        err instanceof Error
          ? err.message
          : 'Gagal memuatkan senarai Google Sheets.'
      );
    } finally {
      setLoading(false);
    }
  };

  useEffect(() => {
    if (!isOpen) return;
    const timer = setTimeout(() => {
      loadFiles(search);
    }, 220);
    return () => clearTimeout(timer);
    // eslint-disable-next-line react-hooks/exhaustive-deps
  }, [isOpen, search]);

  if (!isOpen) return null;

  return (
    <div
      className="fixed inset-0 z-50 flex items-center justify-center bg-slate-900/40 p-4"
      role="dialog"
      aria-modal="true"
      aria-labelledby="sheet-picker-title"
    >
      <div className="w-full max-w-2xl bg-white border border-slate-200 rounded-lg shadow-lg overflow-hidden flex flex-col max-h-[82vh]">
        <div className="flex items-center justify-between px-5 py-4 border-b border-slate-200">
          <div>
            <h2
              id="sheet-picker-title"
              className="text-base font-semibold text-slate-900"
            >
              Pilih Master List Google Sheet
            </h2>
            <p className="text-xs text-slate-500 mt-0.5">
              Senarai Google Sheets terkini daripada akaun Google Drive anda
            </p>
          </div>
          <button
            type="button"
            onClick={onClose}
            className="p-2 text-slate-500 hover:text-slate-900 hover:bg-slate-100 rounded-md transition-colors"
            aria-label="Tutup pemilih Google Sheet"
          >
            <X className="w-4 h-4" />
          </button>
        </div>

        <div className="px-5 py-3 border-b border-slate-200 bg-slate-50">
          <div className="relative">
            <Search className="w-4 h-4 text-slate-400 absolute left-3 top-1/2 -translate-y-1/2 pointer-events-none" />
            <input
              type="text"
              value={search}
              onChange={(e) => setSearch(e.target.value)}
              placeholder="Cari nama Google Sheet..."
              className="w-full pl-9 pr-3 py-2 text-sm bg-white border border-slate-200 rounded-md focus:outline-none focus:ring-2 focus:ring-blue-600 focus:border-transparent"
              autoFocus
            />
          </div>
        </div>

        <div className="flex-1 overflow-y-auto divide-y divide-slate-100">
          {loading ? (
            <div className="py-12 flex flex-col items-center justify-center text-slate-500 gap-2">
              <Loader2 className="w-5 h-5 animate-spin text-blue-700" />
              <span className="text-sm">Memuatkan senarai Google Sheets...</span>
            </div>
          ) : error ? (
            <div className="p-6 text-center text-sm text-red-600">{error}</div>
          ) : files.length === 0 ? (
            <div className="py-12 px-6 text-center text-sm text-slate-500">
              Tiada Google Sheet ditemui. Cuba kata kunci lain atau tampal URL
              Google Sheet secara terus.
            </div>
          ) : (
            files.map((file) => (
              <button
                key={file.id}
                type="button"
                onClick={() => {
                  onSelect(file.id);
                  onClose();
                }}
                className="w-full px-5 py-3 flex items-center justify-between gap-4 text-left hover:bg-slate-50 transition-colors focus-visible:outline-none focus-visible:bg-blue-50"
              >
                <div className="flex items-center gap-3 min-w-0">
                  <FileSpreadsheet className="w-4 h-4 text-emerald-700 shrink-0" />
                  <div className="min-w-0">
                    <div className="text-sm font-medium text-slate-900 truncate">
                      {file.name}
                    </div>
                    <div className="text-xs text-slate-500 mt-0.5 font-mono truncate">
                      {file.id}
                    </div>
                  </div>
                </div>
                <div className="text-xs text-slate-500 tabular-nums shrink-0">
                  {file.modifiedTime
                    ? new Date(file.modifiedTime).toLocaleDateString('ms-MY', {
                        day: '2-digit',
                        month: 'short',
                        year: 'numeric',
                      })
                    : '—'}
                </div>
              </button>
            ))
          )}
        </div>

        <div className="px-5 py-3 border-t border-slate-200 bg-slate-50 flex items-center justify-end">
          <button
            type="button"
            onClick={onClose}
            className="px-4 py-2 text-xs font-medium text-slate-700 hover:text-slate-900 border border-slate-200 bg-white rounded-md transition-colors whitespace-nowrap shrink-0"
          >
            Batal
          </button>
        </div>
      </div>
    </div>
  );
};
