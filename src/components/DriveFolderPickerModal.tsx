import React, { useEffect, useState } from 'react';
import {
  ChevronRight,
  Folder,
  FolderOpen,
  Loader2,
  Search,
  Users,
  HardDrive,
  X,
} from 'lucide-react';
import { DriveFileSummary } from '../types/audit';
import { GoogleAuthExpiredError, listDriveFolders } from '../lib/googleWorkspace';

interface BreadcrumbItem {
  id: string;
  name: string;
}

interface DriveFolderPickerModalProps {
  isOpen: boolean;
  accessToken: string;
  onClose: () => void;
  onSelect: (folder: { id: string; name: string }) => void;
  onAuthExpired: () => void;
}

export const DriveFolderPickerModal: React.FC<DriveFolderPickerModalProps> = ({
  isOpen,
  accessToken,
  onClose,
  onSelect,
  onAuthExpired,
}) => {
  const [sourceTab, setSourceTab] = useState<'mydrive' | 'shared'>('mydrive');
  const [breadcrumbs, setBreadcrumbs] = useState<BreadcrumbItem[]>([
    { id: 'root', name: 'My Drive' },
  ]);
  const [search, setSearch] = useState('');
  const [folders, setFolders] = useState<DriveFileSummary[]>([]);
  const [selectedFolder, setSelectedFolder] = useState<BreadcrumbItem | null>(
    null
  );
  const [loading, setLoading] = useState(false);
  const [error, setError] = useState<string | null>(null);

  const currentFolder = breadcrumbs[breadcrumbs.length - 1];

  const loadFolders = async () => {
    setLoading(true);
    setError(null);
    try {
      const results = await listDriveFolders(accessToken, {
        parentId: currentFolder.id,
        searchQuery: search,
        sharedWithMe:
          sourceTab === 'shared' && breadcrumbs.length === 1 && !search.trim(),
      });
      setFolders(results);
    } catch (err) {
      if (err instanceof GoogleAuthExpiredError) {
        onAuthExpired();
        onClose();
        return;
      }
      setError(
        err instanceof Error
          ? err.message
          : 'Gagal memuatkan senarai folder Google Drive.'
      );
    } finally {
      setLoading(false);
    }
  };

  useEffect(() => {
    if (!isOpen) return;
    const timer = setTimeout(() => {
      loadFolders();
    }, 180);
    return () => clearTimeout(timer);
    // eslint-disable-next-line react-hooks/exhaustive-deps
  }, [isOpen, currentFolder.id, sourceTab, search]);

  if (!isOpen) return null;

  const handleOpenFolder = (folder: DriveFileSummary) => {
    setSearch('');
    setSelectedFolder(null);
    setBreadcrumbs((prev) => [...prev, { id: folder.id, name: folder.name }]);
  };

  const handleBreadcrumbClick = (index: number) => {
    setSearch('');
    setSelectedFolder(null);
    setBreadcrumbs((prev) => prev.slice(0, index + 1));
  };

  const handleSwitchTab = (tab: 'mydrive' | 'shared') => {
    setSourceTab(tab);
    setSearch('');
    setSelectedFolder(null);
    setBreadcrumbs([
      tab === 'mydrive'
        ? { id: 'root', name: 'My Drive' }
        : { id: 'shared', name: 'Dikongsi Dengan Saya' },
    ]);
  };

  const activeTarget =
    selectedFolder ??
    (currentFolder.id !== 'shared' ? currentFolder : null);

  return (
    <div
      className="fixed inset-0 z-50 flex items-center justify-center bg-slate-900/40 p-4"
      role="dialog"
      aria-modal="true"
      aria-labelledby="folder-picker-title"
    >
      <div className="w-full max-w-2xl bg-white border border-slate-200 rounded-lg shadow-lg overflow-hidden flex flex-col max-h-[84vh]">
        <div className="flex items-center justify-between px-5 py-4 border-b border-slate-200">
          <div>
            <h2
              id="folder-picker-title"
              className="text-base font-semibold text-slate-900"
            >
              Pilih Folder Induk Google Drive
            </h2>
            <p className="text-xs text-slate-500 mt-0.5">
              Klik sekali untuk pilih atau klik dua kali untuk masuk ke dalam
              sub-folder
            </p>
          </div>
          <button
            type="button"
            onClick={onClose}
            className="p-2 text-slate-500 hover:text-slate-900 hover:bg-slate-100 rounded-md transition-colors"
            aria-label="Tutup pemilih folder"
          >
            <X className="w-4 h-4" />
          </button>
        </div>

        <div className="px-5 py-3 border-b border-slate-200 bg-slate-50 space-y-3">
          <div className="flex flex-wrap items-center justify-between gap-3">
            <div className="inline-flex items-center gap-1 p-1 bg-slate-200/70 rounded-md">
              <button
                type="button"
                onClick={() => handleSwitchTab('mydrive')}
                className={`px-3 py-1.5 text-xs font-medium rounded transition-colors inline-flex items-center gap-1.5 whitespace-nowrap shrink-0 ${
                  sourceTab === 'mydrive'
                    ? 'bg-white text-slate-900 shadow-xs'
                    : 'text-slate-600 hover:text-slate-900'
                }`}
              >
                <HardDrive className="w-3.5 h-3.5" />
                My Drive
              </button>
              <button
                type="button"
                onClick={() => handleSwitchTab('shared')}
                className={`px-3 py-1.5 text-xs font-medium rounded transition-colors inline-flex items-center gap-1.5 whitespace-nowrap shrink-0 ${
                  sourceTab === 'shared'
                    ? 'bg-white text-slate-900 shadow-xs'
                    : 'text-slate-600 hover:text-slate-900'
                }`}
              >
                <Users className="w-3.5 h-3.5" />
                Dikongsi Dengan Saya
              </button>
            </div>

            <div className="relative flex-1 min-w-[200px]">
              <Search className="w-4 h-4 text-slate-400 absolute left-3 top-1/2 -translate-y-1/2 pointer-events-none" />
              <input
                type="text"
                value={search}
                onChange={(e) => setSearch(e.target.value)}
                placeholder="Cari folder di seluruh Drive..."
                className="w-full pl-9 pr-3 py-1.5 text-sm bg-white border border-slate-200 rounded-md focus:outline-none focus:ring-2 focus:ring-blue-600 focus:border-transparent"
              />
            </div>
          </div>

          {!search.trim() && (
            <nav
              aria-label="Laluan folder"
              className="flex items-center flex-wrap gap-1 text-xs text-slate-600"
            >
              {breadcrumbs.map((crumb, idx) => (
                <React.Fragment key={`${crumb.id}-${idx}`}>
                  {idx > 0 && (
                    <ChevronRight className="w-3.5 h-3.5 text-slate-400 shrink-0" />
                  )}
                  <button
                    type="button"
                    onClick={() => handleBreadcrumbClick(idx)}
                    className={`px-1.5 py-0.5 rounded hover:bg-slate-200/70 transition-colors truncate max-w-[180px] ${
                      idx === breadcrumbs.length - 1
                        ? 'font-semibold text-slate-900'
                        : 'text-slate-600'
                    }`}
                  >
                    {crumb.name}
                  </button>
                </React.Fragment>
              ))}
            </nav>
          )}
        </div>

        <div className="flex-1 overflow-y-auto divide-y divide-slate-100">
          {loading ? (
            <div className="py-12 flex flex-col items-center justify-center text-slate-500 gap-2">
              <Loader2 className="w-5 h-5 animate-spin text-blue-700" />
              <span className="text-sm">Memuatkan senarai folder...</span>
            </div>
          ) : error ? (
            <div className="p-6 text-center text-sm text-red-600">{error}</div>
          ) : folders.length === 0 ? (
            <div className="py-12 px-6 text-center text-sm text-slate-500">
              Tiada sub-folder ditemui di lokasi ini. Anda masih boleh memilih
              folder semasa ({currentFolder.name}) jika folder tersebut
              mengandungi fail terus.
            </div>
          ) : (
            folders.map((folder) => {
              const isSelected = selectedFolder?.id === folder.id;
              return (
                <div
                  key={folder.id}
                  onClick={() =>
                    setSelectedFolder({ id: folder.id, name: folder.name })
                  }
                  onDoubleClick={() => handleOpenFolder(folder)}
                  className={`px-5 py-3 flex items-center justify-between gap-4 cursor-pointer transition-colors ${
                    isSelected ? 'bg-blue-50' : 'hover:bg-slate-50'
                  }`}
                >
                  <div className="flex items-center gap-3 min-w-0">
                    {isSelected ? (
                      <FolderOpen className="w-4 h-4 text-blue-700 shrink-0" />
                    ) : (
                      <Folder className="w-4 h-4 text-slate-500 shrink-0" />
                    )}
                    <div className="min-w-0">
                      <div className="text-sm font-medium text-slate-900 truncate">
                        {folder.name}
                      </div>
                      <div className="text-xs text-slate-500 font-mono truncate">
                        {folder.id}
                      </div>
                    </div>
                  </div>
                  <button
                    type="button"
                    onClick={(e) => {
                      e.stopPropagation();
                      handleOpenFolder(folder);
                    }}
                    className="px-2.5 py-1 text-xs font-medium text-slate-600 hover:text-slate-900 hover:bg-slate-200/70 rounded transition-colors inline-flex items-center gap-1 whitespace-nowrap shrink-0"
                  >
                    Buka
                    <ChevronRight className="w-3.5 h-3.5" />
                  </button>
                </div>
              );
            })
          )}
        </div>

        <div className="px-5 py-3 border-t border-slate-200 bg-slate-50 flex items-center justify-between gap-4">
          <div className="text-xs text-slate-600 truncate">
            {activeTarget ? (
              <>
                Dipilih:{' '}
                <span className="font-semibold text-slate-900">
                  {activeTarget.name}
                </span>
              </>
            ) : (
              'Pilih satu folder untuk mula mengimbas'
            )}
          </div>
          <div className="flex items-center gap-2 shrink-0">
            <button
              type="button"
              onClick={onClose}
              className="px-4 py-2 text-xs font-medium text-slate-700 hover:text-slate-900 border border-slate-200 bg-white rounded-md transition-colors whitespace-nowrap shrink-0"
            >
              Batal
            </button>
            <button
              type="button"
              disabled={!activeTarget}
              onClick={() => {
                if (activeTarget) {
                  onSelect(activeTarget);
                  onClose();
                }
              }}
              className="px-4 py-2 text-xs font-medium text-white bg-blue-700 hover:bg-blue-800 disabled:opacity-50 rounded-md transition-colors whitespace-nowrap shrink-0"
            >
              Pilih Folder Ini
            </button>
          </div>
        </div>
      </div>
    </div>
  );
};
