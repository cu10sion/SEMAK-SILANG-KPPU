import React, { useEffect, useMemo, useRef, useState } from 'react';
import { User } from 'firebase/auth';
import {
  AlertCircle,
  CheckCircle2,
  ExternalLink,
  FileSpreadsheet,
  FolderOpen,
  FolderSearch,
  Loader2,
  Play,
  RefreshCw,
  RotateCcw,
  ShieldCheck,
  X,
} from 'lucide-react';
import {
  clearAccessToken,
  googleSignIn,
  initAuth,
  logout,
} from './lib/googleAuth';
import {
  extractGoogleId,
  getFolderMetadata,
  getSheetValuesAP,
  GoogleAuthExpiredError,
  loadMasterSpreadsheet,
  scanDriveXlsxRecursive,
  ScanProgress,
} from './lib/googleWorkspace';
import { getSheetHeadersAP, runCrossCheckAP } from './lib/crossCheck';
import {
  COL_LETTERS,
  CrossCheckConfig,
  CrossCheckResult,
  DriveScanResult,
  MasterSheetData,
} from './types/audit';
import { GoogleSignInButton } from './components/GoogleSignInButton';
import { SpreadsheetPickerModal } from './components/SpreadsheetPickerModal';
import { DriveFolderPickerModal } from './components/DriveFolderPickerModal';
import { AuditResultsView } from './components/AuditResultsView';

type AppPage = 'setup' | 'results';

interface RecentSetup {
  sheetId?: string;
  sheetTitle?: string;
  folderId?: string;
  folderName?: string;
}

const RECENT_STORAGE_KEY = 'semaksilang_recent_setup_v1';

export default function App() {
  const [user, setUser] = useState<User | null>(null);
  const [accessToken, setAccessToken] = useState<string | null>(null);
  const [needsAuth, setNeedsAuth] = useState<boolean>(true);
  const [isLoggingIn, setIsLoggingIn] = useState<boolean>(false);
  const [authError, setAuthError] = useState<string | null>(null);

  const [activePage, setActivePage] = useState<AppPage>('setup');

  // Master Sheet State (Columns A..P)
  const [sheetInput, setSheetInput] = useState<string>('');
  const [masterSheet, setMasterSheet] = useState<MasterSheetData | null>(null);
  const [loadingSheet, setLoadingSheet] = useState<boolean>(false);
  const [sheetError, setSheetError] = useState<string | null>(null);
  const [isSheetPickerOpen, setIsSheetPickerOpen] = useState<boolean>(false);

  // Drive Folder State (.xlsx files inside folder & subfolders)
  const [folderInput, setFolderInput] = useState<string>('');
  const [selectedFolder, setSelectedFolder] = useState<{
    id: string;
    name: string;
    webViewLink?: string;
  } | null>(null);
  const [loadingFolderMeta, setLoadingFolderMeta] = useState<boolean>(false);
  const [folderError, setFolderError] = useState<string | null>(null);
  const [isFolderPickerOpen, setIsFolderPickerOpen] = useState<boolean>(false);

  // Simple, Clear Config
  const [config, setConfig] = useState<CrossCheckConfig>({
    headerRowIndex: 0,
    keyColumnIndex: 0, // Default: Kolum A
    ignoreCaseAndWhitespace: true,
    xlsxHasHeaderRow: true,
    allowPartialMatch: true,
  });

  // Scan & Results
  const [isScanning, setIsScanning] = useState<boolean>(false);
  const [scanProgress, setScanProgress] = useState<ScanProgress | null>(null);
  const [scanError, setScanError] = useState<string | null>(null);
  const [driveScan, setDriveScan] = useState<DriveScanResult | null>(null);
  const [auditResult, setAuditResult] = useState<CrossCheckResult | null>(null);
  const scanAbortRef = useRef<AbortController | null>(null);

  const [recentSetup, setRecentSetup] = useState<RecentSetup>(() => {
    try {
      const raw = localStorage.getItem(RECENT_STORAGE_KEY);
      return raw ? (JSON.parse(raw) as RecentSetup) : {};
    } catch {
      return {};
    }
  });

  const saveRecentSetup = (patch: Partial<RecentSetup>) => {
    setRecentSetup((prev) => {
      const next = { ...prev, ...patch };
      try {
        localStorage.setItem(RECENT_STORAGE_KEY, JSON.stringify(next));
      } catch {
        // Ignore storage errors
      }
      return next;
    });
  };

  useEffect(() => {
    const unsubscribe = initAuth(
      (authedUser, token) => {
        setUser(authedUser);
        setAccessToken(token);
        setNeedsAuth(false);
      },
      () => {
        setAccessToken(null);
        setNeedsAuth(true);
      }
    );
    return () => unsubscribe();
  }, []);

  const handleAuthExpired = () => {
    clearAccessToken();
    setAccessToken(null);
    setNeedsAuth(true);
    setAuthError(
      'Sesi capaian Google telah tamat tempoh. Sila log masuk semula untuk meneruskan.'
    );
  };

  const handleLogin = async () => {
    setIsLoggingIn(true);
    setAuthError(null);
    try {
      const result = await googleSignIn();
      setUser(result.user);
      setAccessToken(result.accessToken);
      setNeedsAuth(false);
    } catch (err) {
      setAuthError(
        err instanceof Error
          ? err.message
          : 'Log masuk Google gagal. Sila cuba lagi.'
      );
    } finally {
      setIsLoggingIn(false);
    }
  };

  const handleLogout = async () => {
    scanAbortRef.current?.abort();
    await logout();
    setUser(null);
    setAccessToken(null);
    setNeedsAuth(true);
    setMasterSheet(null);
    setDriveScan(null);
    setAuditResult(null);
    setActivePage('setup');
  };

  const sheetHeaders = useMemo(() => {
    if (!masterSheet) return [];
    return getSheetHeadersAP(masterSheet.rawRows, config.headerRowIndex);
  }, [masterSheet, config.headerRowIndex]);

  const handleLoadSpreadsheet = async (rawIdOrUrl: string, tabName?: string) => {
    if (!accessToken) {
      setNeedsAuth(true);
      return;
    }
    const spreadsheetId = extractGoogleId(rawIdOrUrl);
    if (!spreadsheetId) {
      setSheetError('Sila masukkan URL atau ID Google Sheet yang sah.');
      return;
    }

    setLoadingSheet(true);
    setSheetError(null);
    try {
      const loaded = await loadMasterSpreadsheet(
        accessToken,
        spreadsheetId,
        tabName
      );
      setMasterSheet(loaded);
      setSheetInput(spreadsheetId);
      setConfig((prev) => ({
        ...prev,
        headerRowIndex: 0,
        keyColumnIndex: 0,
      }));
      saveRecentSetup({
        sheetId: loaded.spreadsheetId,
        sheetTitle: loaded.title,
      });
    } catch (err) {
      if (err instanceof GoogleAuthExpiredError) {
        handleAuthExpired();
        return;
      }
      setSheetError(
        err instanceof Error
          ? err.message
          : 'Gagal membaca Google Sheet tersebut.'
      );
    } finally {
      setLoadingSheet(false);
    }
  };

  const handleSwitchSheetTab = async (newTab: string) => {
    if (!accessToken || !masterSheet) return;
    setLoadingSheet(true);
    setSheetError(null);
    try {
      const values = await getSheetValuesAP(
        accessToken,
        masterSheet.spreadsheetId,
        newTab
      );
      setMasterSheet({
        ...masterSheet,
        selectedTab: newTab,
        rawRows: values,
      });
      setConfig((prev) => ({
        ...prev,
        headerRowIndex: 0,
        keyColumnIndex: 0,
      }));
    } catch (err) {
      if (err instanceof GoogleAuthExpiredError) {
        handleAuthExpired();
        return;
      }
      setSheetError(
        err instanceof Error ? err.message : 'Gagal menukar tab helaian.'
      );
    } finally {
      setLoadingSheet(false);
    }
  };

  const handleSetFolderFromInput = async (rawIdOrUrl: string) => {
    if (!accessToken) {
      setNeedsAuth(true);
      return;
    }
    const folderId = extractGoogleId(rawIdOrUrl);
    if (!folderId) {
      setFolderError('Sila masukkan URL atau ID folder Google Drive yang sah.');
      return;
    }

    setLoadingFolderMeta(true);
    setFolderError(null);
    try {
      const meta = await getFolderMetadata(accessToken, folderId);
      setSelectedFolder({
        id: meta.id,
        name: meta.name,
        webViewLink: meta.webViewLink,
      });
      setFolderInput(meta.id);
      setDriveScan(null);
      saveRecentSetup({ folderId: meta.id, folderName: meta.name });
    } catch (err) {
      if (err instanceof GoogleAuthExpiredError) {
        handleAuthExpired();
        return;
      }
      setFolderError(
        err instanceof Error
          ? err.message
          : 'Gagal mendapatkan maklumat folder Drive.'
      );
    } finally {
      setLoadingFolderMeta(false);
    }
  };

  const handleRunCrossCheck = async (forceRescanDrive = true) => {
    if (!accessToken) {
      setNeedsAuth(true);
      return;
    }
    if (!masterSheet) {
      setScanError('Sila pilih Google Sheet terlebih dahulu.');
      return;
    }
    if (!selectedFolder) {
      setScanError('Sila pilih folder Google Drive terlebih dahulu.');
      return;
    }

    setScanError(null);

    if (
      !forceRescanDrive &&
      driveScan &&
      driveScan.rootFolder.id === selectedFolder.id
    ) {
      const result = runCrossCheckAP(masterSheet, driveScan, config);
      setAuditResult(result);
      setActivePage('results');
      return;
    }

    const controller = new AbortController();
    scanAbortRef.current = controller;
    setIsScanning(true);
    setScanProgress({
      foldersScanned: 0,
      xlsxFilesFound: 0,
      xlsxFilesParsed: 0,
      totalRowsRead: 0,
      currentPath: selectedFolder.name,
    });

    try {
      const scanned = await scanDriveXlsxRecursive(
        accessToken,
        selectedFolder.id,
        (progress) => setScanProgress(progress),
        controller.signal
      );

      setDriveScan(scanned);
      const result = runCrossCheckAP(masterSheet, scanned, config);
      setAuditResult(result);
      setActivePage('results');
    } catch (err) {
      if (err instanceof DOMException && err.name === 'AbortError') {
        setScanError('Imbasan dibatalkan.');
      } else if (err instanceof GoogleAuthExpiredError) {
        handleAuthExpired();
      } else {
        setScanError(
          err instanceof Error
            ? err.message
            : 'Ralat berlaku semasa membaca fail .xlsx dari Google Drive.'
        );
      }
    } finally {
      setIsScanning(false);
      scanAbortRef.current = null;
    }
  };

  const canRun = Boolean(masterSheet && selectedFolder && !isScanning);

  return (
    <div className="min-h-screen flex flex-col bg-slate-50 text-slate-900">
      {/* Top Bar Contract: 3 zones */}
      <header className="bg-white border-b border-slate-200 sticky top-0 z-30">
        <div className="max-w-7xl mx-auto px-4 sm:px-6 h-16 flex items-center justify-between gap-8">
          <button
            type="button"
            onClick={() => setActivePage('setup')}
            className="text-lg font-bold tracking-tight text-slate-900 font-display whitespace-nowrap shrink-0 text-left"
          >
            SemakSilang
          </button>

          <nav
            aria-label="Navigasi utama"
            className="flex items-center gap-6 text-sm font-medium"
          >
            <button
              type="button"
              onClick={() => setActivePage('setup')}
              className={`py-1 border-b-2 transition-colors whitespace-nowrap shrink-0 ${
                activePage === 'setup'
                  ? 'border-blue-700 text-slate-900'
                  : 'border-transparent text-slate-600 hover:text-slate-900'
              }`}
            >
              1. Pilih Sumber
            </button>
            <button
              type="button"
              onClick={() => setActivePage('results')}
              disabled={!auditResult}
              className={`py-1 border-b-2 transition-colors whitespace-nowrap shrink-0 disabled:opacity-40 disabled:cursor-not-allowed ${
                activePage === 'results'
                  ? 'border-blue-700 text-slate-900'
                  : 'border-transparent text-slate-600 hover:text-slate-900'
              }`}
            >
              2. Keputusan Audit
            </button>
          </nav>

          <div className="flex items-center shrink-0">
            {needsAuth || !accessToken ? (
              <button
                type="button"
                onClick={handleLogin}
                disabled={isLoggingIn}
                className="px-4 py-2 text-xs font-medium text-white bg-slate-900 hover:bg-slate-800 disabled:opacity-60 rounded-md transition-colors whitespace-nowrap shrink-0"
              >
                {isLoggingIn ? 'Menyambung...' : 'Log Masuk Google'}
              </button>
            ) : (
              <button
                type="button"
                onClick={handleLogout}
                className="px-4 py-2 text-xs font-medium text-slate-700 bg-white border border-slate-200 hover:bg-slate-50 rounded-md transition-colors whitespace-nowrap shrink-0"
              >
                Log Keluar
              </button>
            )}
          </div>
        </div>
      </header>

      <main className="flex-1 max-w-7xl w-full mx-auto px-4 sm:px-6 py-8">
        {authError && (
          <div className="mb-6 px-4 py-3 bg-red-50 border border-red-200 rounded-lg flex items-start justify-between gap-3 text-sm text-red-800">
            <div className="flex items-start gap-2.5">
              <AlertCircle className="w-4 h-4 text-red-600 shrink-0 mt-0.5" />
              <span>{authError}</span>
            </div>
            <button
              type="button"
              onClick={() => setAuthError(null)}
              className="text-red-600 hover:text-red-800"
              aria-label="Tutup amaran"
            >
              <X className="w-4 h-4" />
            </button>
          </div>
        )}

        {needsAuth || !accessToken ? (
          <div className="max-w-2xl mx-auto py-10">
            <div className="bg-white border border-slate-200 rounded-lg p-8 sm:p-10">
              <h1 className="text-2xl sm:text-3xl font-bold text-slate-900 tracking-tight text-balance">
                Semak silang Google Sheet (Kolum A–P) dengan fail .xlsx di
                Google Drive
              </h1>
              <p className="mt-3 text-sm sm:text-base text-slate-600 leading-relaxed">
                Pastikan data di dalam Google Sheet (kolum A hingga P) sama
                tepat dengan data di dalam semua fail Excel (.xlsx) yang berada
                di folder dan sub-folder Google Drive anda.
              </p>

              <div className="mt-6 flex flex-wrap items-center gap-4">
                <GoogleSignInButton
                  onClick={handleLogin}
                  disabled={isLoggingIn}
                  label={
                    isLoggingIn ? 'Sedang mengesahkan...' : 'Sign in with Google'
                  }
                />
                <span className="text-xs text-slate-500 flex items-center gap-1.5">
                  <ShieldCheck className="w-4 h-4 text-slate-400 shrink-0" />
                  Akses baca sahaja
                </span>
              </div>

              <div className="mt-8 pt-6 border-t border-slate-200 grid grid-cols-1 sm:grid-cols-3 gap-6 text-xs text-slate-600">
                <div>
                  <div className="font-semibold text-slate-900">
                    1. Pilih Google Sheet
                  </div>
                  <p className="mt-1">
                    Baca data kolum A hingga P daripada tab pilihan anda.
                  </p>
                </div>
                <div>
                  <div className="font-semibold text-slate-900">
                    2. Pilih Folder Drive
                  </div>
                  <p className="mt-1">
                    Imbas semua fail .xlsx dalam folder dan setiap sub-folder.
                  </p>
                </div>
                <div>
                  <div className="font-semibold text-slate-900">
                    3. Kesan Perbezaan
                  </div>
                  <p className="mt-1">
                    Lihat terus kolum A–P mana yang sama, berbeza, atau tiada.
                  </p>
                </div>
              </div>
            </div>
          </div>
        ) : activePage === 'results' &&
          auditResult &&
          masterSheet &&
          selectedFolder ? (
          <AuditResultsView
            result={auditResult}
            sheetTitle={masterSheet.title}
            sheetTab={masterSheet.selectedTab}
            rootFolderName={selectedFolder.name}
          />
        ) : (
          <div className="space-y-6">
            {/* Simple Header Bar */}
            <div className="flex flex-wrap items-center justify-between gap-4 border-b border-slate-200 pb-4">
              <div>
                <h1 className="text-xl font-bold text-slate-900">
                  Pilih Google Sheet &amp; Folder Fail .xlsx
                </h1>
                <p className="text-xs text-slate-500 mt-1 flex flex-wrap items-center gap-2">
                  <span>{user?.email ?? 'Pengguna Google'}</span>
                  {recentSetup.sheetId && !masterSheet && (
                    <>
                      <span aria-hidden="true">·</span>
                      <button
                        type="button"
                        onClick={() =>
                          handleLoadSpreadsheet(recentSetup.sheetId!)
                        }
                        className="text-blue-700 hover:underline font-medium"
                      >
                        Sheet terakhir: {recentSetup.sheetTitle}
                      </button>
                    </>
                  )}
                  {recentSetup.folderId && !selectedFolder && (
                    <>
                      <span aria-hidden="true">·</span>
                      <button
                        type="button"
                        onClick={() =>
                          handleSetFolderFromInput(recentSetup.folderId!)
                        }
                        className="text-blue-700 hover:underline font-medium"
                      >
                        Folder terakhir: {recentSetup.folderName}
                      </button>
                    </>
                  )}
                </p>
              </div>

              {auditResult && (
                <button
                  type="button"
                  onClick={() => setActivePage('results')}
                  className="px-3.5 py-2 text-xs font-medium text-blue-700 bg-white border border-blue-200 hover:bg-blue-50 rounded-md transition-colors whitespace-nowrap shrink-0"
                >
                  Lihat Keputusan Terakhir
                </button>
              )}
            </div>

            {/* Clean 2-Card Setup */}
            <div className="grid grid-cols-1 lg:grid-cols-2 gap-6 items-stretch">
              {/* Step 1: Google Sheet (Columns A-P) */}
              <div className="bg-white border border-slate-200 rounded-lg p-6 space-y-5">
                <div className="flex items-start justify-between gap-4">
                  <div>
                    <div className="text-xs font-medium text-slate-500">
                      Langkah 1 · Kolum A hingga P
                    </div>
                    <h2 className="text-base font-semibold text-slate-900 mt-0.5">
                      Master Google Sheet
                    </h2>
                  </div>
                  <button
                    type="button"
                    onClick={() => setIsSheetPickerOpen(true)}
                    className="px-3.5 py-2 text-xs font-medium text-slate-700 bg-white border border-slate-200 hover:bg-slate-50 rounded-md transition-colors inline-flex items-center gap-1.5 whitespace-nowrap shrink-0"
                  >
                    <FileSpreadsheet className="w-3.5 h-3.5 text-emerald-700" />
                    Pilih Sheet
                  </button>
                </div>

                <form
                  onSubmit={(e) => {
                    e.preventDefault();
                    handleLoadSpreadsheet(sheetInput);
                  }}
                  className="flex items-center gap-2"
                >
                  <input
                    type="text"
                    value={sheetInput}
                    onChange={(e) => setSheetInput(e.target.value)}
                    placeholder="Atau tampal URL / ID Google Sheet..."
                    className="flex-1 min-w-0 px-3 py-2 text-xs bg-slate-50 border border-slate-200 rounded-md focus:outline-none focus:bg-white focus:ring-2 focus:ring-blue-600"
                  />
                  <button
                    type="submit"
                    disabled={loadingSheet || !sheetInput.trim()}
                    className="px-4 py-2 text-xs font-medium text-white bg-slate-900 hover:bg-slate-800 disabled:opacity-40 rounded-md transition-colors whitespace-nowrap shrink-0"
                  >
                    {loadingSheet ? 'Memuat...' : 'Muat'}
                  </button>
                </form>

                {sheetError && (
                  <div className="p-3 text-xs text-red-700 bg-red-50 border border-red-200 rounded-md">
                    {sheetError}
                  </div>
                )}

                {loadingSheet ? (
                  <div className="py-10 flex items-center justify-center gap-2 text-xs text-slate-500 border-t border-slate-100">
                    <Loader2 className="w-4 h-4 animate-spin text-blue-700" />
                    Membaca kolum A–P daripada Google Sheet...
                  </div>
                ) : masterSheet ? (
                  <div className="pt-4 border-t border-slate-200 space-y-4">
                    <div className="flex items-start justify-between gap-3">
                      <div className="min-w-0">
                        <div className="text-sm font-semibold text-slate-900 truncate flex items-center gap-1.5">
                          <CheckCircle2 className="w-4 h-4 text-emerald-700 shrink-0" />
                          <span className="truncate">{masterSheet.title}</span>
                        </div>
                        <div className="text-xs text-slate-500 mt-0.5 tabular-nums">
                          {masterSheet.rawRows.length} baris dibaca (Kolum A–P)
                        </div>
                      </div>
                      <a
                        href={masterSheet.url}
                        target="_blank"
                        rel="noopener noreferrer"
                        className="text-xs font-medium text-blue-700 hover:underline inline-flex items-center gap-1 whitespace-nowrap shrink-0"
                      >
                        Buka
                        <ExternalLink className="w-3 h-3" />
                      </a>
                    </div>

                    <div className="grid grid-cols-1 sm:grid-cols-2 gap-3">
                      <div>
                        <label className="block text-xs font-medium text-slate-700 mb-1">
                          Tab Helaian
                        </label>
                        <select
                          value={masterSheet.selectedTab}
                          onChange={(e) => handleSwitchSheetTab(e.target.value)}
                          className="w-full px-3 py-2 text-xs bg-white border border-slate-200 rounded-md focus:outline-none focus:ring-2 focus:ring-blue-600"
                        >
                          {masterSheet.tabs.map((tab) => (
                            <option key={tab.sheetId} value={tab.title}>
                              {tab.title}
                            </option>
                          ))}
                        </select>
                      </div>

                      <div>
                        <label className="block text-xs font-medium text-slate-700 mb-1">
                          Baris Tajuk (Header)
                        </label>
                        <select
                          value={config.headerRowIndex}
                          onChange={(e) =>
                            setConfig((prev) => ({
                              ...prev,
                              headerRowIndex: Number(e.target.value),
                            }))
                          }
                          className="w-full px-3 py-2 text-xs bg-white border border-slate-200 rounded-md focus:outline-none focus:ring-2 focus:ring-blue-600"
                        >
                          <option value={0}>Baris 1 (Standard)</option>
                          <option value={1}>Baris 2</option>
                          <option value={2}>Baris 3</option>
                        </select>
                      </div>
                    </div>
                  </div>
                ) : (
                  <div className="py-10 px-4 border border-dashed border-slate-200 rounded-md text-center text-xs text-slate-500">
                    Pilih Google Sheet yang mengandungi data kolum A hingga P.
                  </div>
                )}
              </div>

              {/* Step 2: Drive Folder (.xlsx) & Key Column */}
              <div className="bg-white border border-slate-200 rounded-lg p-6 space-y-5">
                <div className="flex items-start justify-between gap-4">
                  <div>
                    <div className="text-xs font-medium text-slate-500">
                      Langkah 2 · Folder &amp; Sub-folder (.xlsx)
                    </div>
                    <h2 className="text-base font-semibold text-slate-900 mt-0.5">
                      Folder Google Drive
                    </h2>
                  </div>
                  <button
                    type="button"
                    onClick={() => setIsFolderPickerOpen(true)}
                    className="px-3.5 py-2 text-xs font-medium text-slate-700 bg-white border border-slate-200 hover:bg-slate-50 rounded-md transition-colors inline-flex items-center gap-1.5 whitespace-nowrap shrink-0"
                  >
                    <FolderOpen className="w-3.5 h-3.5 text-blue-700" />
                    Pilih Folder
                  </button>
                </div>

                <form
                  onSubmit={(e) => {
                    e.preventDefault();
                    handleSetFolderFromInput(folderInput);
                  }}
                  className="flex items-center gap-2"
                >
                  <input
                    type="text"
                    value={folderInput}
                    onChange={(e) => setFolderInput(e.target.value)}
                    placeholder="Atau tampal URL / ID Folder Google Drive..."
                    className="flex-1 min-w-0 px-3 py-2 text-xs bg-slate-50 border border-slate-200 rounded-md focus:outline-none focus:bg-white focus:ring-2 focus:ring-blue-600"
                  />
                  <button
                    type="submit"
                    disabled={loadingFolderMeta || !folderInput.trim()}
                    className="px-4 py-2 text-xs font-medium text-white bg-slate-900 hover:bg-slate-800 disabled:opacity-40 rounded-md transition-colors whitespace-nowrap shrink-0"
                  >
                    {loadingFolderMeta ? 'Menyemak...' : 'Tetapkan'}
                  </button>
                </form>

                {folderError && (
                  <div className="p-3 text-xs text-red-700 bg-red-50 border border-red-200 rounded-md">
                    {folderError}
                  </div>
                )}

                {selectedFolder ? (
                  <div className="p-3.5 bg-slate-50 border border-slate-200 rounded-md flex items-center justify-between gap-3">
                    <div className="flex items-center gap-2.5 min-w-0">
                      <FolderSearch className="w-4 h-4 text-blue-700 shrink-0" />
                      <div className="min-w-0">
                        <div className="text-sm font-semibold text-slate-900 truncate">
                          {selectedFolder.name}
                        </div>
                        <div className="text-xs text-slate-500">
                          Semua fail .xlsx dalam folder &amp; sub-folder akan
                          dibaca
                        </div>
                      </div>
                    </div>
                    {selectedFolder.webViewLink && (
                      <a
                        href={selectedFolder.webViewLink}
                        target="_blank"
                        rel="noopener noreferrer"
                        className="text-xs font-medium text-blue-700 hover:underline inline-flex items-center gap-1 whitespace-nowrap shrink-0"
                      >
                        Buka
                        <ExternalLink className="w-3 h-3" />
                      </a>
                    )}
                  </div>
                ) : (
                  <div className="py-5 px-4 border border-dashed border-slate-200 rounded-md text-center text-xs text-slate-500">
                    Pilih folder induk Google Drive yang menyimpan fail .xlsx.
                  </div>
                )}

                {/* Simple Matching Settings */}
                <div className="pt-4 border-t border-slate-200 space-y-3">
                  <div>
                    <label className="block text-xs font-medium text-slate-700 mb-1">
                      Kolum Rujukan Untuk Padanan Baris
                    </label>
                    <select
                      value={config.keyColumnIndex}
                      onChange={(e) =>
                        setConfig((prev) => ({
                          ...prev,
                          keyColumnIndex: Number(e.target.value),
                        }))
                      }
                      className="w-full px-3 py-2 text-xs bg-white border border-slate-200 rounded-md focus:outline-none focus:ring-2 focus:ring-blue-600"
                    >
                      {COL_LETTERS.map((letter, idx) => (
                        <option key={letter} value={idx}>
                          Kolum {letter}
                          {sheetHeaders[idx]
                            ? ` — ${sheetHeaders[idx]}`
                            : ''}
                        </option>
                      ))}
                      <option value={-1}>
                        Keseluruhan Baris (Semua A–P mesti sama tepat)
                      </option>
                    </select>
                  </div>

                  <div className="flex flex-wrap items-center gap-x-6 gap-y-2 text-xs text-slate-700">
                    <label className="flex items-center gap-2 cursor-pointer select-none">
                      <input
                        type="checkbox"
                        checked={config.ignoreCaseAndWhitespace}
                        onChange={(e) =>
                          setConfig((prev) => ({
                            ...prev,
                            ignoreCaseAndWhitespace: e.target.checked,
                          }))
                        }
                        className="rounded border-slate-300 text-blue-700 focus:ring-blue-600"
                      />
                      <span>Abaikan huruf besar/kecil &amp; ruang lebih</span>
                    </label>

                    <label className="flex items-center gap-2 cursor-pointer select-none">
                      <input
                        type="checkbox"
                        checked={config.xlsxHasHeaderRow}
                        onChange={(e) =>
                          setConfig((prev) => ({
                            ...prev,
                            xlsxHasHeaderRow: e.target.checked,
                          }))
                        }
                        className="rounded border-slate-300 text-blue-700 focus:ring-blue-600"
                      />
                      <span>Fail .xlsx mempunyai baris tajuk sama</span>
                    </label>

                    <label className="flex items-start gap-2 cursor-pointer select-none w-full">
                      <input
                        type="checkbox"
                        checked={config.allowPartialMatch}
                        onChange={(e) =>
                          setConfig((prev) => ({
                            ...prev,
                            allowPartialMatch: e.target.checked,
                          }))
                        }
                        className="rounded border-slate-300 text-blue-700 focus:ring-blue-600 mt-0.5"
                      />
                      <span>
                        Anggap sama jika teks mengandungi satu sama lain (cth:{' '}
                        <span className="font-mono text-slate-800">
                          BANDAR KEPALA BATAS SEKSYEN 2
                        </span>{' '}
                        ≈{' '}
                        <span className="font-mono text-slate-800">
                          SEKSYEN 2
                        </span>
                        )
                      </span>
                    </label>
                  </div>
                </div>
              </div>
            </div>

            {/* Run Action Bar */}
            <div className="bg-white border border-slate-200 rounded-lg p-5 space-y-4">
              {scanError && (
                <div className="p-3 text-xs text-red-700 bg-red-50 border border-red-200 rounded-md flex items-center gap-2">
                  <AlertCircle className="w-4 h-4 shrink-0" />
                  <span>{scanError}</span>
                </div>
              )}

              {isScanning && scanProgress ? (
                <div className="flex flex-col sm:flex-row sm:items-center justify-between gap-4">
                  <div className="flex items-start gap-3 min-w-0">
                    <Loader2 className="w-5 h-5 animate-spin text-blue-700 shrink-0 mt-0.5" />
                    <div className="min-w-0">
                      <div className="text-sm font-semibold text-slate-900">
                        Sedang membaca folder &amp; fail .xlsx...
                      </div>
                      <div className="text-xs text-slate-600 mt-1 flex flex-wrap items-center gap-2 tabular-nums">
                        <span>{scanProgress.foldersScanned} folder</span>
                        <span aria-hidden="true">·</span>
                        <span>
                          {scanProgress.xlsxFilesParsed}/
                          {scanProgress.xlsxFilesFound} fail .xlsx dibaca
                        </span>
                        <span aria-hidden="true">·</span>
                        <span>{scanProgress.totalRowsRead} baris data</span>
                      </div>
                      <div className="text-xs text-slate-500 mt-1 truncate max-w-2xl">
                        {scanProgress.currentPath}
                      </div>
                    </div>
                  </div>
                  <button
                    type="button"
                    onClick={() => scanAbortRef.current?.abort()}
                    className="px-4 py-2 text-xs font-medium text-red-700 bg-white border border-red-200 hover:bg-red-50 rounded-md transition-colors whitespace-nowrap shrink-0"
                  >
                    Batal
                  </button>
                </div>
              ) : (
                <div className="flex flex-col sm:flex-row sm:items-center justify-between gap-4">
                  <div className="text-xs text-slate-600">
                    {masterSheet && selectedFolder ? (
                      <span>
                        Sedia membandingkan{' '}
                        <strong className="text-slate-900">
                          {masterSheet.title} (A–P)
                        </strong>{' '}
                        dengan semua fail .xlsx dalam{' '}
                        <strong className="text-slate-900">
                          {selectedFolder.name}
                        </strong>
                        .
                      </span>
                    ) : (
                      <span>
                        Lengkapkan Langkah 1 dan Langkah 2 untuk mula menyemak
                        silang data A–P.
                      </span>
                    )}
                  </div>

                  <div className="flex flex-wrap items-center gap-2 shrink-0">
                    {driveScan &&
                      selectedFolder &&
                      driveScan.rootFolder.id === selectedFolder.id && (
                        <button
                          type="button"
                          disabled={!canRun}
                          onClick={() => handleRunCrossCheck(false)}
                          className="px-4 py-2.5 text-xs font-medium text-slate-700 bg-white border border-slate-200 hover:bg-slate-50 disabled:opacity-40 rounded-md transition-colors inline-flex items-center gap-1.5 whitespace-nowrap shrink-0"
                        >
                          <RotateCcw className="w-3.5 h-3.5" />
                          Semak Semula (Cepat)
                        </button>
                      )}

                    <button
                      type="button"
                      disabled={!canRun}
                      onClick={() => handleRunCrossCheck(true)}
                      className="px-5 py-2.5 text-xs font-semibold text-white bg-blue-700 hover:bg-blue-800 disabled:opacity-40 rounded-md transition-colors inline-flex items-center gap-2 whitespace-nowrap shrink-0"
                    >
                      {driveScan ? (
                        <RefreshCw className="w-3.5 h-3.5" />
                      ) : (
                        <Play className="w-3.5 h-3.5" />
                      )}
                      {driveScan
                        ? 'Imbas Semula & Semak'
                        : 'Semak Silang Sekarang'}
                    </button>
                  </div>
                </div>
              )}
            </div>
          </div>
        )}
      </main>

      <footer className="border-t border-slate-200 bg-white mt-auto">
        <div className="max-w-7xl mx-auto px-4 sm:px-6 py-4 flex flex-wrap items-center justify-between gap-4 text-xs text-slate-500">
          <span>SemakSilang · Google Sheet (A–P) &amp; Fail .xlsx Drive</span>
          <span>Mod baca sahaja</span>
        </div>
      </footer>

      {accessToken && (
        <>
          <SpreadsheetPickerModal
            isOpen={isSheetPickerOpen}
            accessToken={accessToken}
            onClose={() => setIsSheetPickerOpen(false)}
            onSelect={(id) => handleLoadSpreadsheet(id)}
            onAuthExpired={handleAuthExpired}
          />
          <DriveFolderPickerModal
            isOpen={isFolderPickerOpen}
            accessToken={accessToken}
            onClose={() => setIsFolderPickerOpen(false)}
            onSelect={(folder) => {
              setSelectedFolder(folder);
              setFolderInput(folder.id);
              setFolderError(null);
              setDriveScan(null);
              saveRecentSetup({
                folderId: folder.id,
                folderName: folder.name,
              });
            }}
            onAuthExpired={handleAuthExpired}
          />
        </>
      )}
    </div>
  );
}
