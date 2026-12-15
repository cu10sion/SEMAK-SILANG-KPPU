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
  getSheetValuesFull,
  GoogleAuthExpiredError,
  indexToColLetter,
  loadMasterSpreadsheet,
  scanDriveXlsxRecursive,
  ScanProgress,
} from './lib/googleWorkspace';
import {
  getAllSheetHeaders,
  getSheetHeadersRange,
  runCrossCheck,
} from './lib/crossCheck';
import {
  CrossCheckConfig,
  CrossCheckResult,
  DriveScanResult,
  MasterSheetData,
  SecondSourceType,
} from './types/audit';
import { GoogleSignInButton } from './components/GoogleSignInButton';
import { SpreadsheetPickerModal } from './components/SpreadsheetPickerModal';
import { DriveFolderPickerModal } from './components/DriveFolderPickerModal';
import { AuditResultsView } from './components/AuditResultsView';

type AppPage = 'setup' | 'results';

interface RecentSetup {
  sheet1Id?: string;
  sheet1Title?: string;
  sheet2Id?: string;
  sheet2Title?: string;
  folderId?: string;
  folderName?: string;
}

const RECENT_STORAGE_KEY = 'semaksilang_recent_setup_v2';

export default function App() {
  const [user, setUser] = useState<User | null>(null);
  const [accessToken, setAccessToken] = useState<string | null>(null);
  const [needsAuth, setNeedsAuth] = useState<boolean>(true);
  const [isLoggingIn, setIsLoggingIn] = useState<boolean>(false);
  const [authError, setAuthError] = useState<string | null>(null);

  const [activePage, setActivePage] = useState<AppPage>('setup');

  // Sheet 1 (Master) State
  const [sheet1Input, setSheet1Input] = useState<string>('');
  const [sheet1, setSheet1] = useState<MasterSheetData | null>(null);
  const [loadingSheet1, setLoadingSheet1] = useState<boolean>(false);
  const [sheet1Error, setSheet1Error] = useState<string | null>(null);

  // Sheet 2 (Target Google Sheet) State
  const [sheet2Input, setSheet2Input] = useState<string>('');
  const [sheet2, setSheet2] = useState<MasterSheetData | null>(null);
  const [loadingSheet2, setLoadingSheet2] = useState<boolean>(false);
  const [sheet2Error, setSheet2Error] = useState<string | null>(null);

  // Picker Modal Target ('sheet1' | 'sheet2' | null)
  const [sheetPickerTarget, setSheetPickerTarget] = useState<
    'sheet1' | 'sheet2' | null
  >(null);

  // Drive Folder State (.xlsx files)
  const [folderInput, setFolderInput] = useState<string>('');
  const [selectedFolder, setSelectedFolder] = useState<{
    id: string;
    name: string;
    webViewLink?: string;
  } | null>(null);
  const [loadingFolderMeta, setLoadingFolderMeta] = useState<boolean>(false);
  const [folderError, setFolderError] = useState<string | null>(null);
  const [isFolderPickerOpen, setIsFolderPickerOpen] = useState<boolean>(false);

  // Flexible Column Range & Matching Config
  const [config, setConfig] = useState<CrossCheckConfig>({
    secondSourceType: 'gsheet',
    headerRowIndex: 0,
    secondHeaderRowIndex: 0,
    startColIndex: 0, // A
    endColIndex: 15, // P
    secondStartColIndex: 0, // A
    keyOffsetInRange: 0,
    ignoreCaseAndWhitespace: true,
    secondSourceHasHeaderRow: true,
    allowPartialMatch: true,
    matchLast4Digits: true,
  });

  // Track whether user manually changed secondStartColIndex
  const [customSecondStart, setCustomSecondStart] = useState<boolean>(false);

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
    setSheet1(null);
    setSheet2(null);
    setDriveScan(null);
    setAuditResult(null);
    setActivePage('setup');
  };

  const maxCols1 = sheet1 ? Math.max(sheet1.maxColCount, 16) : 26;
  const maxCols2 = sheet2 ? Math.max(sheet2.maxColCount, 26) : 52;

  const allSheet1Headers = useMemo(() => {
    if (!sheet1) {
      return Array.from({ length: maxCols1 }, (_, i) =>
        `Kolum ${indexToColLetter(i)}`
      );
    }
    return getAllSheetHeaders(sheet1.rawRows, config.headerRowIndex, maxCols1);
  }, [sheet1, config.headerRowIndex, maxCols1]);

  const allSheet2Headers = useMemo(() => {
    if (!sheet2) {
      return Array.from({ length: maxCols2 }, (_, i) =>
        `Kolum ${indexToColLetter(i)}`
      );
    }
    return getAllSheetHeaders(
      sheet2.rawRows,
      config.secondHeaderRowIndex,
      maxCols2
    );
  }, [sheet2, config.secondHeaderRowIndex, maxCols2]);

  const selectedRangeHeaders = useMemo(() => {
    if (!sheet1) {
      const list: string[] = [];
      for (let c = config.startColIndex; c <= config.endColIndex; c++) {
        list.push(`Kolum ${indexToColLetter(c)}`);
      }
      return list;
    }
    return getSheetHeadersRange(
      sheet1.rawRows,
      config.headerRowIndex,
      config.startColIndex,
      config.endColIndex
    );
  }, [sheet1, config.headerRowIndex, config.startColIndex, config.endColIndex]);

  const handleLoadSpreadsheet = async (
    target: 'sheet1' | 'sheet2',
    rawIdOrUrl: string,
    preferredTab?: string
  ) => {
    if (!accessToken) {
      setNeedsAuth(true);
      return;
    }
    const spreadsheetId = extractGoogleId(rawIdOrUrl);
    if (!spreadsheetId) {
      if (target === 'sheet1') {
        setSheet1Error('Sila masukkan URL atau ID Google Sheet yang sah.');
      } else {
        setSheet2Error('Sila masukkan URL atau ID Google Sheet yang sah.');
      }
      return;
    }

    if (target === 'sheet1') {
      setLoadingSheet1(true);
      setSheet1Error(null);
    } else {
      setLoadingSheet2(true);
      setSheet2Error(null);
    }

    try {
      const loaded = await loadMasterSpreadsheet(
        accessToken,
        spreadsheetId,
        preferredTab
      );

      if (target === 'sheet1') {
        setSheet1(loaded);
        setSheet1Input(spreadsheetId);
        const defaultEnd = Math.min(loaded.maxColCount - 1, 15);
        setConfig((prev) => ({
          ...prev,
          headerRowIndex: 0,
          startColIndex: 0,
          endColIndex: Math.max(0, defaultEnd),
          secondStartColIndex: customSecondStart ? prev.secondStartColIndex : 0,
          keyOffsetInRange: 0,
        }));
        saveRecentSetup({
          sheet1Id: loaded.spreadsheetId,
          sheet1Title: loaded.title,
        });
      } else {
        setSheet2(loaded);
        setSheet2Input(spreadsheetId);
        setConfig((prev) => ({
          ...prev,
          secondHeaderRowIndex: 0,
        }));
        saveRecentSetup({
          sheet2Id: loaded.spreadsheetId,
          sheet2Title: loaded.title,
        });
      }
    } catch (err) {
      if (err instanceof GoogleAuthExpiredError) {
        handleAuthExpired();
        return;
      }
      const msg =
        err instanceof Error
          ? err.message
          : 'Gagal membaca Google Sheet tersebut.';
      if (target === 'sheet1') setSheet1Error(msg);
      else setSheet2Error(msg);
    } finally {
      if (target === 'sheet1') setLoadingSheet1(false);
      else setLoadingSheet2(false);
    }
  };

  const handleSwitchSheetTab = async (
    target: 'sheet1' | 'sheet2',
    newTab: string
  ) => {
    const activeSheet = target === 'sheet1' ? sheet1 : sheet2;
    if (!accessToken || !activeSheet) return;

    if (target === 'sheet1') {
      setLoadingSheet1(true);
      setSheet1Error(null);
    } else {
      setLoadingSheet2(true);
      setSheet2Error(null);
    }

    try {
      const { rawRows, maxColCount } = await getSheetValuesFull(
        accessToken,
        activeSheet.spreadsheetId,
        newTab
      );
      const updated: MasterSheetData = {
        ...activeSheet,
        selectedTab: newTab,
        rawRows,
        maxColCount,
      };
      if (target === 'sheet1') {
        setSheet1(updated);
      } else {
        setSheet2(updated);
      }
    } catch (err) {
      if (err instanceof GoogleAuthExpiredError) {
        handleAuthExpired();
        return;
      }
      const msg =
        err instanceof Error ? err.message : 'Gagal menukar tab helaian.';
      if (target === 'sheet1') setSheet1Error(msg);
      else setSheet2Error(msg);
    } finally {
      if (target === 'sheet1') setLoadingSheet1(false);
      else setLoadingSheet2(false);
    }
  };

  const handleUseSameSheetForTab = () => {
    if (!sheet1) return;
    const altTab =
      sheet1.tabs.find((t) => t.title !== sheet1.selectedTab)?.title ??
      sheet1.selectedTab;
    handleLoadSpreadsheet('sheet2', sheet1.spreadsheetId, altTab);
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

  const handleSwitchSecondSourceType = (nextType: SecondSourceType) => {
    setScanError(null);
    setConfig((prev) => ({
      ...prev,
      secondSourceType: nextType,
    }));
  };

  const handleStartColChange = (newStart: number) => {
    setConfig((prev) => {
      const nextEnd = Math.max(newStart, prev.endColIndex);
      const colCount = nextEnd - newStart + 1;
      const nextKeyOffset =
        prev.keyOffsetInRange >= colCount ? 0 : prev.keyOffsetInRange;
      return {
        ...prev,
        startColIndex: newStart,
        endColIndex: nextEnd,
        secondStartColIndex: customSecondStart
          ? prev.secondStartColIndex
          : newStart,
        keyOffsetInRange: nextKeyOffset,
      };
    });
  };

  const handleEndColChange = (newEnd: number) => {
    setConfig((prev) => {
      const clampedEnd = Math.max(prev.startColIndex, newEnd);
      const colCount = clampedEnd - prev.startColIndex + 1;
      const nextKeyOffset =
        prev.keyOffsetInRange >= colCount ? 0 : prev.keyOffsetInRange;
      return {
        ...prev,
        endColIndex: clampedEnd,
        keyOffsetInRange: nextKeyOffset,
      };
    });
  };

  const handleRunCrossCheck = async (forceRescanDrive = true) => {
    if (!accessToken) {
      setNeedsAuth(true);
      return;
    }
    if (!sheet1) {
      setScanError('Sila pilih Google Sheet 1 terlebih dahulu.');
      return;
    }

    if (config.secondSourceType === 'gsheet') {
      if (!sheet2) {
        setScanError('Sila pilih Google Sheet 2 terlebih dahulu.');
        return;
      }
      setScanError(null);
      setIsScanning(true);
      try {
        const result = await runCrossCheck(
          sheet1,
          { type: 'gsheet', sheet2 },
          config
        );
        setAuditResult(result);
        setActivePage('results');
      } catch (err) {
        setScanError(
          err instanceof Error
            ? err.message
            : 'Ralat berlaku semasa menyemak silang Google Sheet.'
        );
      } finally {
        setIsScanning(false);
      }
      return;
    }

    // Drive .xlsx mode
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
      const result = await runCrossCheck(
        sheet1,
        { type: 'drive_xlsx', driveScan },
        config
      );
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
      const result = await runCrossCheck(
        sheet1,
        { type: 'drive_xlsx', driveScan: scanned },
        config
      );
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

  const colCount = Math.max(1, config.endColIndex - config.startColIndex + 1);
  const range1Label =
    colCount === 1
      ? indexToColLetter(config.startColIndex)
      : `${indexToColLetter(config.startColIndex)}–${indexToColLetter(
          config.endColIndex
        )}`;
  const range2EndIndex = config.secondStartColIndex + colCount - 1;
  const range2Label =
    colCount === 1
      ? indexToColLetter(config.secondStartColIndex)
      : `${indexToColLetter(config.secondStartColIndex)}–${indexToColLetter(
          range2EndIndex
        )}`;

  const canRun =
    Boolean(sheet1) &&
    !isScanning &&
    (config.secondSourceType === 'gsheet'
      ? Boolean(sheet2)
      : Boolean(selectedFolder));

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
              1. Pilih Sumber &amp; Kolum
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
                Semak silang Google Sheet dengan Google Sheet atau fail .xlsx
                Drive
              </h1>
              <p className="mt-3 text-sm sm:text-base text-slate-600 leading-relaxed">
                Pilih dua Google Sheet (atau tab berbeza), ataupun bandingkan
                Google Sheet dengan fail Excel (.xlsx) dalam folder Google Drive.
                Tentukan sendiri julat kolum dari kolum mana hingga kolum mana
                untuk disemak.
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
                    1. Pilih Sheet 1 &amp; Sheet 2
                  </div>
                  <p className="mt-1">
                    Bandingkan dua Google Sheet berbeza, tab lain dalam fail
                    sama, atau folder .xlsx Drive.
                  </p>
                </div>
                <div>
                  <div className="font-semibold text-slate-900">
                    2. Pilih Julat Kolum
                  </div>
                  <p className="mt-1">
                    Tetapkan sendiri kolum mula hingga kolum akhir (cth: A–P,
                    C–M, atau A–Z).
                  </p>
                </div>
                <div>
                  <div className="font-semibold text-slate-900">
                    3. Kesan Perbezaan
                  </div>
                  <p className="mt-1">
                    Lihat baris yang sama, berbeza mengikut sel, tiada, atau
                    ekstra, dan eksport ke CSV.
                  </p>
                </div>
              </div>
            </div>
          </div>
        ) : activePage === 'results' && auditResult && sheet1 ? (
          <AuditResultsView
            result={auditResult}
            sheet1Label={`${sheet1.title} (${sheet1.selectedTab})`}
            source2Label={
              config.secondSourceType === 'gsheet' && sheet2
                ? `${sheet2.title} (${sheet2.selectedTab})`
                : selectedFolder?.name ?? 'Drive'
            }
          />
        ) : (
          <div className="space-y-6">
            {/* Top Context + Mode Switcher */}
            <div className="flex flex-wrap items-center justify-between gap-4 border-b border-slate-200 pb-4">
              <div>
                <h1 className="text-xl font-bold text-slate-900">
                  Konfigurasi Semak Silang
                </h1>
                <p className="text-xs text-slate-500 mt-1 flex flex-wrap items-center gap-2">
                  <span>{user?.email ?? 'Pengguna Google'}</span>
                  {recentSetup.sheet1Id && !sheet1 && (
                    <>
                      <span aria-hidden="true">·</span>
                      <button
                        type="button"
                        onClick={() =>
                          handleLoadSpreadsheet('sheet1', recentSetup.sheet1Id!)
                        }
                        className="text-blue-700 hover:underline font-medium"
                      >
                        Sheet 1 terakhir: {recentSetup.sheet1Title}
                      </button>
                    </>
                  )}
                </p>
              </div>

              <div className="flex flex-wrap items-center gap-3">
                <div className="inline-flex items-center gap-1 p-1 bg-slate-200/70 rounded-md">
                  <button
                    type="button"
                    onClick={() => handleSwitchSecondSourceType('gsheet')}
                    className={`px-3 py-1.5 text-xs font-medium rounded transition-colors whitespace-nowrap shrink-0 ${
                      config.secondSourceType === 'gsheet'
                        ? 'bg-white text-slate-900 shadow-xs'
                        : 'text-slate-600 hover:text-slate-900'
                    }`}
                  >
                    Google Sheet ↔ Google Sheet
                  </button>
                  <button
                    type="button"
                    onClick={() => handleSwitchSecondSourceType('drive_xlsx')}
                    className={`px-3 py-1.5 text-xs font-medium rounded transition-colors whitespace-nowrap shrink-0 ${
                      config.secondSourceType === 'drive_xlsx'
                        ? 'bg-white text-slate-900 shadow-xs'
                        : 'text-slate-600 hover:text-slate-900'
                    }`}
                  >
                    Google Sheet ↔ Folder .xlsx
                  </button>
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
            </div>

            {/* 2-Column Source Picker */}
            <div className="grid grid-cols-1 lg:grid-cols-2 gap-6 items-stretch">
              {/* Source 1: Google Sheet 1 */}
              <div className="bg-white border border-slate-200 rounded-lg p-6 space-y-5">
                <div className="flex items-start justify-between gap-4">
                  <div>
                    <div className="text-xs font-medium text-slate-500">
                      Sumber 1 (Utama)
                    </div>
                    <h2 className="text-base font-semibold text-slate-900 mt-0.5">
                      Google Sheet 1
                    </h2>
                  </div>
                  <button
                    type="button"
                    onClick={() => setSheetPickerTarget('sheet1')}
                    className="px-3.5 py-2 text-xs font-medium text-slate-700 bg-white border border-slate-200 hover:bg-slate-50 rounded-md transition-colors inline-flex items-center gap-1.5 whitespace-nowrap shrink-0"
                  >
                    <FileSpreadsheet className="w-3.5 h-3.5 text-emerald-700" />
                    Pilih Sheet 1
                  </button>
                </div>

                <form
                  onSubmit={(e) => {
                    e.preventDefault();
                    handleLoadSpreadsheet('sheet1', sheet1Input);
                  }}
                  className="flex items-center gap-2"
                >
                  <input
                    type="text"
                    value={sheet1Input}
                    onChange={(e) => setSheet1Input(e.target.value)}
                    placeholder="Atau tampal URL / ID Google Sheet 1..."
                    className="flex-1 min-w-0 px-3 py-2 text-xs bg-slate-50 border border-slate-200 rounded-md focus:outline-none focus:bg-white focus:ring-2 focus:ring-blue-600"
                  />
                  <button
                    type="submit"
                    disabled={loadingSheet1 || !sheet1Input.trim()}
                    className="px-4 py-2 text-xs font-medium text-white bg-slate-900 hover:bg-slate-800 disabled:opacity-40 rounded-md transition-colors whitespace-nowrap shrink-0"
                  >
                    {loadingSheet1 ? 'Memuat...' : 'Muat'}
                  </button>
                </form>

                {sheet1Error && (
                  <div className="p-3 text-xs text-red-700 bg-red-50 border border-red-200 rounded-md">
                    {sheet1Error}
                  </div>
                )}

                {loadingSheet1 ? (
                  <div className="py-8 flex items-center justify-center gap-2 text-xs text-slate-500 border-t border-slate-100">
                    <Loader2 className="w-4 h-4 animate-spin text-blue-700" />
                    Membaca data Google Sheet 1...
                  </div>
                ) : sheet1 ? (
                  <div className="pt-4 border-t border-slate-200 space-y-4">
                    <div className="flex items-start justify-between gap-3">
                      <div className="min-w-0">
                        <div className="text-sm font-semibold text-slate-900 truncate flex items-center gap-1.5">
                          <CheckCircle2 className="w-4 h-4 text-emerald-700 shrink-0" />
                          <span className="truncate">{sheet1.title}</span>
                        </div>
                        <div className="text-xs text-slate-500 mt-0.5 tabular-nums">
                          {sheet1.rawRows.length} baris · sehingga kolum{' '}
                          {indexToColLetter(sheet1.maxColCount - 1)}
                        </div>
                      </div>
                      <a
                        href={sheet1.url}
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
                          value={sheet1.selectedTab}
                          onChange={(e) =>
                            handleSwitchSheetTab('sheet1', e.target.value)
                          }
                          className="w-full px-3 py-2 text-xs bg-white border border-slate-200 rounded-md focus:outline-none focus:ring-2 focus:ring-blue-600"
                        >
                          {sheet1.tabs.map((tab) => (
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
                          {[0, 1, 2, 3, 4].map((idx) => (
                            <option key={idx} value={idx}>
                              Baris {idx + 1}
                            </option>
                          ))}
                        </select>
                      </div>
                    </div>
                  </div>
                ) : (
                  <div className="py-8 px-4 border border-dashed border-slate-200 rounded-md text-center text-xs text-slate-500">
                    Pilih Google Sheet pertama sebagai rujukan utama.
                  </div>
                )}
              </div>

              {/* Source 2: Google Sheet 2 OR Drive Folder (.xlsx) */}
              {config.secondSourceType === 'gsheet' ? (
                <div className="bg-white border border-slate-200 rounded-lg p-6 space-y-5">
                  <div className="flex items-start justify-between gap-3">
                    <div>
                      <div className="text-xs font-medium text-slate-500">
                        Sumber 2 (Pembanding)
                      </div>
                      <h2 className="text-base font-semibold text-slate-900 mt-0.5">
                        Google Sheet 2
                      </h2>
                    </div>
                    <div className="flex items-center gap-2 shrink-0">
                      {sheet1 && sheet1.tabs.length > 1 && (
                        <button
                          type="button"
                          onClick={handleUseSameSheetForTab}
                          className="px-3 py-2 text-xs font-medium text-slate-700 bg-slate-50 border border-slate-200 hover:bg-slate-100 rounded-md transition-colors whitespace-nowrap shrink-0"
                        >
                          Tab Lain Sheet 1
                        </button>
                      )}
                      <button
                        type="button"
                        onClick={() => setSheetPickerTarget('sheet2')}
                        className="px-3.5 py-2 text-xs font-medium text-slate-700 bg-white border border-slate-200 hover:bg-slate-50 rounded-md transition-colors inline-flex items-center gap-1.5 whitespace-nowrap shrink-0"
                      >
                        <FileSpreadsheet className="w-3.5 h-3.5 text-blue-700" />
                        Pilih Sheet 2
                      </button>
                    </div>
                  </div>

                  <form
                    onSubmit={(e) => {
                      e.preventDefault();
                      handleLoadSpreadsheet('sheet2', sheet2Input);
                    }}
                    className="flex items-center gap-2"
                  >
                    <input
                      type="text"
                      value={sheet2Input}
                      onChange={(e) => setSheet2Input(e.target.value)}
                      placeholder="Atau tampal URL / ID Google Sheet 2..."
                      className="flex-1 min-w-0 px-3 py-2 text-xs bg-slate-50 border border-slate-200 rounded-md focus:outline-none focus:bg-white focus:ring-2 focus:ring-blue-600"
                    />
                    <button
                      type="submit"
                      disabled={loadingSheet2 || !sheet2Input.trim()}
                      className="px-4 py-2 text-xs font-medium text-white bg-slate-900 hover:bg-slate-800 disabled:opacity-40 rounded-md transition-colors whitespace-nowrap shrink-0"
                    >
                      {loadingSheet2 ? 'Memuat...' : 'Muat'}
                    </button>
                  </form>

                  {sheet2Error && (
                    <div className="p-3 text-xs text-red-700 bg-red-50 border border-red-200 rounded-md">
                      {sheet2Error}
                    </div>
                  )}

                  {loadingSheet2 ? (
                    <div className="py-8 flex items-center justify-center gap-2 text-xs text-slate-500 border-t border-slate-100">
                      <Loader2 className="w-4 h-4 animate-spin text-blue-700" />
                      Membaca data Google Sheet 2...
                    </div>
                  ) : sheet2 ? (
                    <div className="pt-4 border-t border-slate-200 space-y-4">
                      <div className="flex items-start justify-between gap-3">
                        <div className="min-w-0">
                          <div className="text-sm font-semibold text-slate-900 truncate flex items-center gap-1.5">
                            <CheckCircle2 className="w-4 h-4 text-emerald-700 shrink-0" />
                            <span className="truncate">{sheet2.title}</span>
                          </div>
                          <div className="text-xs text-slate-500 mt-0.5 tabular-nums">
                            {sheet2.rawRows.length} baris · sehingga kolum{' '}
                            {indexToColLetter(sheet2.maxColCount - 1)}
                          </div>
                        </div>
                        <a
                          href={sheet2.url}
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
                            value={sheet2.selectedTab}
                            onChange={(e) =>
                              handleSwitchSheetTab('sheet2', e.target.value)
                            }
                            className="w-full px-3 py-2 text-xs bg-white border border-slate-200 rounded-md focus:outline-none focus:ring-2 focus:ring-blue-600"
                          >
                            {sheet2.tabs.map((tab) => (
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
                            value={config.secondHeaderRowIndex}
                            onChange={(e) =>
                              setConfig((prev) => ({
                                ...prev,
                                secondHeaderRowIndex: Number(e.target.value),
                              }))
                            }
                            className="w-full px-3 py-2 text-xs bg-white border border-slate-200 rounded-md focus:outline-none focus:ring-2 focus:ring-blue-600"
                          >
                            {[0, 1, 2, 3, 4].map((idx) => (
                              <option key={idx} value={idx}>
                                Baris {idx + 1}
                              </option>
                            ))}
                          </select>
                        </div>
                      </div>
                    </div>
                  ) : (
                    <div className="py-8 px-4 border border-dashed border-slate-200 rounded-md text-center text-xs text-slate-500">
                      Pilih Google Sheet kedua untuk disemak silang dengan Sheet
                      1.
                      {recentSetup.sheet2Id && (
                        <div className="mt-2">
                          <button
                            type="button"
                            onClick={() =>
                              handleLoadSpreadsheet(
                                'sheet2',
                                recentSetup.sheet2Id!
                              )
                            }
                            className="text-blue-700 hover:underline font-medium"
                          >
                            Muat Sheet 2 terakhir ({recentSetup.sheet2Title})
                          </button>
                        </div>
                      )}
                    </div>
                  )}
                </div>
              ) : (
                <div className="bg-white border border-slate-200 rounded-lg p-6 space-y-5">
                  <div className="flex items-start justify-between gap-4">
                    <div>
                      <div className="text-xs font-medium text-slate-500">
                        Sumber 2 · Folder &amp; Sub-folder (.xlsx)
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
                    <div className="py-8 px-4 border border-dashed border-slate-200 rounded-md text-center text-xs text-slate-500">
                      Pilih folder induk Google Drive yang menyimpan fail .xlsx.
                      {recentSetup.folderId && (
                        <div className="mt-2">
                          <button
                            type="button"
                            onClick={() =>
                              handleSetFolderFromInput(recentSetup.folderId!)
                            }
                            className="text-blue-700 hover:underline font-medium"
                          >
                            Pilih folder terakhir ({recentSetup.folderName})
                          </button>
                        </div>
                      )}
                    </div>
                  )}
                </div>
              )}
            </div>

            {/* Flexible Column Range & Matching Rules Card */}
            <div className="bg-white border border-slate-200 rounded-lg p-6 space-y-5">
              <div className="flex flex-wrap items-center justify-between gap-2">
                <div>
                  <h2 className="text-base font-semibold text-slate-900">
                    Julat Kolum &amp; Peraturan Padanan
                  </h2>
                  <p className="text-xs text-slate-500 mt-0.5">
                    Pilih sendiri dari kolum apa hingga kolum apa yang ingin
                    disemak silang ({colCount} kolum dipilih: Sheet 1{' '}
                    <span className="font-mono font-medium text-slate-700">
                      {range1Label}
                    </span>{' '}
                    ↔{' '}
                    {config.secondSourceType === 'gsheet' ? 'Sheet 2' : 'XLSX'}{' '}
                    <span className="font-mono font-medium text-slate-700">
                      {range2Label}
                    </span>
                    )
                  </p>
                </div>
              </div>

              <div className="grid grid-cols-1 sm:grid-cols-2 lg:grid-cols-4 gap-4">
                <div>
                  <label className="block text-xs font-medium text-slate-700 mb-1">
                    Dari Kolum (Sheet 1)
                  </label>
                  <select
                    value={config.startColIndex}
                    onChange={(e) =>
                      handleStartColChange(Number(e.target.value))
                    }
                    className="w-full px-3 py-2 text-xs bg-white border border-slate-200 rounded-md focus:outline-none focus:ring-2 focus:ring-blue-600"
                  >
                    {allSheet1Headers.map((header, idx) => (
                      <option key={`start-${idx}`} value={idx}>
                        Kolum {indexToColLetter(idx)}
                        {sheet1 ? ` — ${header}` : ''}
                      </option>
                    ))}
                  </select>
                </div>

                <div>
                  <label className="block text-xs font-medium text-slate-700 mb-1">
                    Hingga Kolum (Sheet 1)
                  </label>
                  <select
                    value={config.endColIndex}
                    onChange={(e) => handleEndColChange(Number(e.target.value))}
                    className="w-full px-3 py-2 text-xs bg-white border border-slate-200 rounded-md focus:outline-none focus:ring-2 focus:ring-blue-600"
                  >
                    {allSheet1Headers.map((header, idx) => {
                      if (idx < config.startColIndex) return null;
                      return (
                        <option key={`end-${idx}`} value={idx}>
                          Kolum {indexToColLetter(idx)}
                          {sheet1 ? ` — ${header}` : ''}
                        </option>
                      );
                    })}
                  </select>
                </div>

                <div>
                  <label className="block text-xs font-medium text-slate-700 mb-1">
                    Kolum Mula di{' '}
                    {config.secondSourceType === 'gsheet' ? 'Sheet 2' : 'XLSX'}
                  </label>
                  <select
                    value={config.secondStartColIndex}
                    onChange={(e) => {
                      setCustomSecondStart(true);
                      setConfig((prev) => ({
                        ...prev,
                        secondStartColIndex: Number(e.target.value),
                      }));
                    }}
                    className="w-full px-3 py-2 text-xs bg-white border border-slate-200 rounded-md focus:outline-none focus:ring-2 focus:ring-blue-600"
                  >
                    {allSheet2Headers.map((header, idx) => (
                      <option key={`s2-${idx}`} value={idx}>
                        Kolum {indexToColLetter(idx)} →{' '}
                        {indexToColLetter(idx + colCount - 1)}
                        {config.secondSourceType === 'gsheet' && sheet2
                          ? ` (${header})`
                          : ''}
                      </option>
                    ))}
                  </select>
                </div>

                <div>
                  <label className="block text-xs font-medium text-slate-700 mb-1">
                    Kolum Rujukan Padanan Baris
                  </label>
                  <select
                    value={config.keyOffsetInRange}
                    onChange={(e) =>
                      setConfig((prev) => ({
                        ...prev,
                        keyOffsetInRange: Number(e.target.value),
                      }))
                    }
                    className="w-full px-3 py-2 text-xs bg-white border border-slate-200 rounded-md focus:outline-none focus:ring-2 focus:ring-blue-600"
                  >
                    {selectedRangeHeaders.map((header, offset) => {
                      const colLetter = indexToColLetter(
                        config.startColIndex + offset
                      );
                      return (
                        <option key={`key-${offset}`} value={offset}>
                          Kolum {colLetter}
                          {sheet1 ? ` — ${header}` : ''}
                        </option>
                      );
                    })}
                    <option value={-1}>
                      Semua Kolum ({range1Label}) mesti sama
                    </option>
                  </select>
                </div>
              </div>

              <div className="pt-4 border-t border-slate-100 grid grid-cols-1 md:grid-cols-2 gap-3 text-xs text-slate-700">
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
                    checked={config.secondSourceHasHeaderRow}
                    onChange={(e) =>
                      setConfig((prev) => ({
                        ...prev,
                        secondSourceHasHeaderRow: e.target.checked,
                      }))
                    }
                    className="rounded border-slate-300 text-blue-700 focus:ring-blue-600"
                  />
                  <span>
                    {config.secondSourceType === 'gsheet'
                      ? 'Sheet 2 mempunyai baris tajuk (Header)'
                      : 'Fail .xlsx mempunyai baris tajuk sama'}
                  </span>
                </label>

                <label className="flex items-start gap-2 cursor-pointer select-none">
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
                    <span className="font-mono text-slate-800">SEKSYEN 2</span>)
                  </span>
                </label>

                <label className="flex items-start gap-2 cursor-pointer select-none">
                  <input
                    type="checkbox"
                    checked={config.matchLast4Digits}
                    onChange={(e) =>
                      setConfig((prev) => ({
                        ...prev,
                        matchLast4Digits: e.target.checked,
                      }))
                    }
                    className="rounded border-slate-300 text-blue-700 focus:ring-blue-600 mt-0.5"
                  />
                  <span>
                    Abaikan sifar depan &amp; padankan 4 digit belakang (cth:{' '}
                    <span className="font-mono text-slate-800">0003575</span> ≈{' '}
                    <span className="font-mono text-slate-800">3575</span>)
                  </span>
                </label>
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

              {isScanning &&
              config.secondSourceType === 'drive_xlsx' &&
              scanProgress ? (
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
                    {canRun ? (
                      <span>
                        Sedia membandingkan{' '}
                        <strong className="text-slate-900">
                          {sheet1?.title} ({range1Label})
                        </strong>{' '}
                        dengan{' '}
                        <strong className="text-slate-900">
                          {config.secondSourceType === 'gsheet'
                            ? `${sheet2?.title} (${range2Label})`
                            : `${selectedFolder?.name} (${range2Label})`}
                        </strong>
                        .
                      </span>
                    ) : (
                      <span>
                        Pilih kedua-dua sumber di atas untuk mula menyemak
                        silang kolum {range1Label}.
                      </span>
                    )}
                  </div>

                  <div className="flex flex-wrap items-center gap-2 shrink-0">
                    {config.secondSourceType === 'drive_xlsx' &&
                      driveScan &&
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
                      {isScanning ? (
                        <Loader2 className="w-3.5 h-3.5 animate-spin" />
                      ) : config.secondSourceType === 'drive_xlsx' &&
                        driveScan ? (
                        <RefreshCw className="w-3.5 h-3.5" />
                      ) : (
                        <Play className="w-3.5 h-3.5" />
                      )}
                      {isScanning
                        ? 'Sedang Menyemak...'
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
          <span>
            SemakSilang · Google Sheet ↔ Google Sheet / Folder .xlsx Drive
          </span>
          <span>Mod baca sahaja</span>
        </div>
      </footer>

      {accessToken && (
        <>
          <SpreadsheetPickerModal
            isOpen={sheetPickerTarget !== null}
            accessToken={accessToken}
            onClose={() => setSheetPickerTarget(null)}
            onSelect={(id) => {
              if (sheetPickerTarget) {
                handleLoadSpreadsheet(sheetPickerTarget, id);
              }
            }}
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
