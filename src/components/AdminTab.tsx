import { useMemo, useRef, useState } from 'react';
import Papa from 'papaparse';
import {
  AlertCircle,
  CheckCircle2,
  History,
  LogOut,
  Save,
  Search,
  Upload,
} from 'lucide-react';
import { REQUIRED_CRM_COLUMNS, SETTINGS, UI_TEXT } from '../config';
import type { AdminAuth, CsvUploadDiff, ProcessedDataset } from '../types';
import {
  displayOrBlank,
  formatInteger,
  formatTemplate,
  postAdminAction,
  postAppsScript,
} from '../utils/dataProcessing';
import { ConfirmDialog } from './ConfirmDialog';
import { AdminCaseClassification } from './AdminCaseClassification';

interface AdminTabProps {
  dataset: ProcessedDataset;
  onReloadData: () => Promise<void>;
  onReloadTranslations?: () => Promise<void>;
  adminAuth?: AdminAuth | null;
  storageUnavailable?: boolean;
  onLogout?: () => Promise<void>;
  onSessionExpired?: () => void;
}

interface ManualEditValues {
  category: string;
  product: string;
  segment: string;
}

const MAX_CLASSIFICATION_ROWS = 200;
const MAX_AUTO_TRANSLATE_ROUNDS = 15;

type AutoTranslateStatus =
  | { kind: 'running'; remaining: number | null }
  | { kind: 'done' }
  | { kind: 'error'; message: string };

export function AdminTab({
  dataset,
  onReloadData,
  onReloadTranslations,
  adminAuth = null,
  storageUnavailable = false,
  onLogout,
  onSessionExpired,
}: AdminTabProps) {
  const fileInputRef = useRef<HTMLInputElement>(null);

  // Logout busy state
  const [loggingOut, setLoggingOut] = useState(false);

  // Feedback banner for admin actions
  const [feedback, setFeedback] = useState<{
    type: 'success' | 'error';
    message: string;
  } | null>(null);

  // A) CSV Upload state
  const [parsingCsv, setParsingCsv] = useState(false);
  const [csvError, setCsvError] = useState<string | null>(null);
  const [missingColumns, setMissingColumns] = useState<string[]>([]);
  const [pendingUpload, setPendingUpload] = useState<CsvUploadDiff | null>(null);
  const [replaceDialogOpen, setReplaceDialogOpen] = useState(false);
  const [uploadingCsv, setUploadingCsv] = useState(false);

  // B) Restore previous version state
  const [restoreDialogOpen, setRestoreDialogOpen] = useState(false);
  const [restoringPrev, setRestoringPrev] = useState(false);

  // Automatic post-upload translation state
  const [autoTranslating, setAutoTranslating] = useState(false);
  const [autoTranslateStatus, setAutoTranslateStatus] =
    useState<AutoTranslateStatus | null>(null);
  const autoTranslatingRef = useRef(false);

  // C) Legacy Case classification state (used only when ADMIN_LOGIN_ENABLED === false)
  const [showAllCases, setShowAllCases] = useState(false);
  const [classificationSearch, setClassificationSearch] = useState('');
  const [edits, setEdits] = useState<Record<string, ManualEditValues>>({});
  const [savingManual, setSavingManual] = useState(false);

  // Set of current distinct non-empty cases for diff calculation
  const currentCaseSet = useMemo(() => {
    const s = new Set<string>();
    for (const r of dataset.rows) {
      if (r.caseNo) s.add(r.caseNo);
    }
    return s;
  }, [dataset.rows]);

  // Handle CSV selection & client-side Papa Parse
  const handleFileChange = async (e: React.ChangeEvent<HTMLInputElement>) => {
    const file = e.target.files?.[0];
    // Reset input value so selecting the same file again still triggers onChange
    e.target.value = '';
    if (!file) return;

    setFeedback(null);
    setCsvError(null);
    setMissingColumns([]);
    setPendingUpload(null);
    setParsingCsv(true);

    try {
      const rawText = await file.text();
      // Strip UTF-8 BOM
      const textWithoutBom = rawText.replace(/^\uFEFF/, '');

      const parsed = Papa.parse<string[]>(textWithoutBom, {
        header: false,
        delimiter: '', // auto-detect (semicolons, commas, etc.)
        skipEmptyLines: 'greedy',
        dynamicTyping: false,
      });

      const fatalErrors = parsed.errors.filter(
        (err) => err.code !== 'UndetectableDelimiter'
      );
      if (fatalErrors.length > 0 && parsed.data.length === 0) {
        setCsvError(fatalErrors[0].message || UI_TEXT.admin.parseErrorTitle);
        return;
      }

      if (!parsed.data || parsed.data.length < 1) {
        setCsvError(UI_TEXT.admin.parseErrorTitle);
        return;
      }

      const headers = parsed.data[0].map((cell, idx) => {
        const str = cell == null ? '' : String(cell);
        return idx === 0 ? str.replace(/^\uFEFF/, '') : str;
      });

      const headerSet = new Set(headers);
      const missing = REQUIRED_CRM_COLUMNS.filter((col) => !headerSet.has(col));
      if (missing.length > 0) {
        setMissingColumns([...missing]);
        return;
      }

      // Preserve every cell strictly as text exactly as in the file (no conversion)
      const colCount = headers.length;
      const dataRows: string[][] = parsed.data.slice(1).map((row) => {
        const normalized: string[] = new Array(colCount);
        for (let i = 0; i < colCount; i++) {
          const val = row[i];
          normalized[i] = val == null ? '' : String(val);
        }
        return normalized;
      });

      const caseHeaderIdx = headers.indexOf('Case');
      const fileCaseSet = new Set<string>();
      for (const row of dataRows) {
        const c = (row[caseHeaderIdx] ?? '').trim();
        if (c) fileCaseSet.add(c);
      }

      let newCasesCount = 0;
      for (const c of fileCaseSet) {
        if (!currentCaseSet.has(c)) newCasesCount++;
      }

      let missingFromFileCount = 0;
      for (const c of currentCaseSet) {
        if (!fileCaseSet.has(c)) missingFromFileCount++;
      }

      setPendingUpload({
        fileName: file.name,
        headers,
        rows: dataRows,
        fileRowCount: dataRows.length,
        currentRowCount: dataset.rawRowCount,
        fileDistinctCases: fileCaseSet.size,
        currentDistinctCases: dataset.distinctCaseCount,
        newCasesCount,
        missingFromFileCount,
        fileColumnCount: headers.length,
        currentColumnCount: dataset.headers.length,
      });
    } catch (err) {
      setCsvError(
        err instanceof Error ? err.message : UI_TEXT.admin.parseErrorTitle
      );
    } finally {
      setParsingCsv(false);
    }
  };

  const handleConfirmReplace = async () => {
    if (!pendingUpload) return;
    setUploadingCsv(true);
    setFeedback(null);
    setAutoTranslateStatus(null);
    try {
      if (SETTINGS.ADMIN_LOGIN_ENABLED && adminAuth) {
        const res = await postAdminAction({
          action: 'uploadCrm',
          email: adminAuth.email,
          session: adminAuth.session,
          headers: pendingUpload.headers,
          rows: pendingUpload.rows,
        });
        if (res.code === 'AUTH') {
          setReplaceDialogOpen(false);
          onSessionExpired?.();
          return;
        }
        if (res.status === 'error') {
          throw new Error(res.message || 'Failed to replace CRM data.');
        }
        setReplaceDialogOpen(false);
        setPendingUpload(null);
        await onReloadData();
        setFeedback({
          type: 'success',
          message: res.message || 'CRM data replaced successfully.',
        });
        if (SETTINGS.TRANSLATION_SWITCH_ENABLED) {
          void runAutoTranslation();
        }
      } else {
        const res = await postAppsScript({
          action: 'uploadCrm',
          headers: pendingUpload.headers,
          rows: pendingUpload.rows,
        });
        setReplaceDialogOpen(false);
        setPendingUpload(null);
        await onReloadData();
        setFeedback({
          type: 'success',
          message: res.message || 'CRM data replaced successfully.',
        });
        if (SETTINGS.TRANSLATION_SWITCH_ENABLED) {
          void runAutoTranslation();
        }
      }
    } catch (err) {
      setReplaceDialogOpen(false);
      setFeedback({
        type: 'error',
        message: err instanceof Error ? err.message : 'Failed to replace CRM data.',
      });
    } finally {
      setUploadingCsv(false);
    }
  };

  const handleConfirmRestore = async () => {
    setRestoringPrev(true);
    setFeedback(null);
    try {
      if (SETTINGS.ADMIN_LOGIN_ENABLED && adminAuth) {
        const res = await postAdminAction({
          action: 'restorePrev',
          email: adminAuth.email,
          session: adminAuth.session,
        });
        if (res.code === 'AUTH') {
          setRestoreDialogOpen(false);
          onSessionExpired?.();
          return;
        }
        if (res.status === 'error') {
          throw new Error(res.message || 'Failed to restore previous version.');
        }
        setRestoreDialogOpen(false);
        await onReloadData();
        setFeedback({
          type: 'success',
          message: res.message || 'Previous version restored successfully.',
        });
      } else {
        const res = await postAppsScript({ action: 'restorePrev' });
        setRestoreDialogOpen(false);
        await onReloadData();
        setFeedback({
          type: 'success',
          message: res.message || 'Previous version restored successfully.',
        });
      }
    } catch (err) {
      setRestoreDialogOpen(false);
      setFeedback({
        type: 'error',
        message:
          err instanceof Error ? err.message : 'Failed to restore previous version.',
      });
    } finally {
      setRestoringPrev(false);
    }
  };

  const handleLogoutClick = async () => {
    if (loggingOut || !onLogout) return;
    setLoggingOut(true);
    try {
      await onLogout();
    } finally {
      setLoggingOut(false);
    }
  };

  const runAutoTranslation = async () => {
    if (!SETTINGS.TRANSLATION_SWITCH_ENABLED || autoTranslatingRef.current) {
      return;
    }

    autoTranslatingRef.current = true;
    setAutoTranslating(true);
    setAutoTranslateStatus({ kind: 'running', remaining: null });

    let translatedAny = false;

    try {
      for (let round = 0; round < MAX_AUTO_TRANSLATE_ROUNDS; round++) {
        const payload: Record<string, unknown> = { action: 'translateNew' };
        if (SETTINGS.ADMIN_LOGIN_ENABLED && adminAuth) {
          payload.email = adminAuth.email;
          payload.session = adminAuth.session;
        }

        const res = await postAdminAction(payload);
        if (res.code === 'AUTH') {
          setAutoTranslateStatus(null);
          onSessionExpired?.();
          return;
        }
        if (res.status === 'error') {
          setAutoTranslateStatus({
            kind: 'error',
            message: res.message || UI_TEXT.adminTranslations.fallbackError,
          });
          if (translatedAny && onReloadTranslations) {
            void onReloadTranslations();
          }
          return;
        }

        const translated =
          typeof res.translated === 'number' && Number.isFinite(res.translated)
            ? res.translated
            : 0;
        const remaining =
          typeof res.remaining === 'number' && Number.isFinite(res.remaining)
            ? res.remaining
            : 0;

        if (translated > 0) {
          translatedAny = true;
        }

        if (
          remaining > 0 &&
          translated > 0 &&
          round + 1 < MAX_AUTO_TRANSLATE_ROUNDS
        ) {
          setAutoTranslateStatus({ kind: 'running', remaining });
          continue;
        }

        break;
      }

      setAutoTranslateStatus({ kind: 'done' });
      if (onReloadTranslations) {
        void onReloadTranslations();
      }
    } catch (err) {
      setAutoTranslateStatus({
        kind: 'error',
        message:
          err instanceof Error
            ? err.message
            : UI_TEXT.adminTranslations.fallbackError,
      });
      if (translatedAny && onReloadTranslations) {
        void onReloadTranslations();
      }
    } finally {
      autoTranslatingRef.current = false;
      setAutoTranslating(false);
    }
  };

  // Filtered cases for legacy classification table (used only when ADMIN_LOGIN_ENABLED === false)
  const classificationCases = useMemo(() => {
    const q = classificationSearch.trim().toLowerCase();
    return dataset.cases.filter((c) => {
      if (q && !c.caseNo.toLowerCase().includes(q)) return false;
      if (!showAllCases) {
        if (c.caseType.trim().toLowerCase() !== 'complaint') return false;
        if (dataset.latestYear !== null && c.createdYear !== dataset.latestYear) {
          return false;
        }
        if (c.categoryOfComplaint.trim() !== '') return false;
      }
      return true;
    });
  }, [dataset.cases, dataset.latestYear, showAllCases, classificationSearch]);

  const displayedClassificationCases = useMemo(
    () => classificationCases.slice(0, MAX_CLASSIFICATION_ROWS),
    [classificationCases]
  );

  // Original lookup by caseNo to detect true edits (legacy mode)
  const originalCaseMap = useMemo(() => {
    const map = new Map<string, ManualEditValues>();
    for (const c of dataset.cases) {
      map.set(c.caseNo, {
        category: c.categoryOfComplaint,
        product: c.product,
        segment: c.customerSegment,
      });
    }
    return map;
  }, [dataset.cases]);

  const handleFieldEdit = (
    caseNo: string,
    field: keyof ManualEditValues,
    value: string
  ) => {
    setEdits((prev) => {
      const orig = originalCaseMap.get(caseNo) ?? {
        category: '',
        product: '',
        segment: '',
      };
      const current = prev[caseNo] ?? orig;
      const nextVal: ManualEditValues = { ...current, [field]: value };

      // If reverted back to original values, remove from edits map
      if (
        nextVal.category === orig.category &&
        nextVal.product === orig.product &&
        nextVal.segment === orig.segment
      ) {
        const clone = { ...prev };
        delete clone[caseNo];
        return clone;
      }

      return { ...prev, [caseNo]: nextVal };
    });
  };

  const editedItems = useMemo(
    () =>
      Object.entries(edits).map(([caseNo, vals]) => ({
        case: caseNo,
        category: vals.category.trim(),
        product: vals.product.trim(),
        segment: vals.segment.trim(),
      })),
    [edits]
  );

  const handleSaveManual = async () => {
    if (editedItems.length === 0) return;
    setSavingManual(true);
    setFeedback(null);
    try {
      const res = await postAppsScript({
        action: 'saveManual',
        items: editedItems,
      });
      setEdits({});
      await onReloadData();
      setFeedback({
        type: 'success',
        message: res.message || 'Classifications saved successfully.',
      });
    } catch (err) {
      setFeedback({
        type: 'error',
        message:
          err instanceof Error ? err.message : 'Failed to save classifications.',
      });
    } finally {
      setSavingManual(false);
    }
  };

  return (
    <div className="space-y-6">
      {/* Slim logged-in bar at the top of the Admin tab */}
      {SETTINGS.ADMIN_LOGIN_ENABLED && adminAuth && (
        <div className="glass-panel flex flex-wrap items-center justify-between gap-3 px-5 py-3">
          <div className="min-w-0">
            <div className="text-[13px] font-medium text-[#1d1d1f] break-all">
              {formatTemplate(UI_TEXT.adminLogin.signedInAs, {
                email: adminAuth.email,
              })}
            </div>
            {storageUnavailable && (
              <div className="text-[11px] text-[#86868b] mt-0.5">
                {UI_TEXT.adminLogin.storageUnavailableNote}
              </div>
            )}
          </div>
          <button
            type="button"
            disabled={loggingOut}
            onClick={() => void handleLogoutClick()}
            className="glass-pill inline-flex items-center gap-1.5 px-4 py-1.5 text-[12px] font-medium disabled:opacity-50 whitespace-nowrap shrink-0"
          >
            <LogOut className="h-3.5 w-3.5 text-[#525257]" />
            {loggingOut
              ? UI_TEXT.adminLogin.loggingOutButton
              : UI_TEXT.adminLogin.logoutButton}
          </button>
        </div>
      )}

      {/* Action Feedback Banner */}
      {feedback && (
        <div
          role="status"
          className="glass-panel flex items-start gap-3 px-4 py-3.5 text-[13px] text-[#1d1d1f]"
        >
          {feedback.type === 'success' ? (
            <CheckCircle2 className="h-4 w-4 shrink-0 text-[#34c759] mt-0.5" />
          ) : (
            <AlertCircle className="h-4 w-4 shrink-0 text-[#ff3b30] mt-0.5" />
          )}
          <span className="leading-relaxed">{feedback.message}</span>
        </div>
      )}

      {/* Top Row: A) Upload CRM CSV + B) Restore previous version */}
      <div className="grid grid-cols-1 md:grid-cols-12 gap-6 items-start">
        {/* A) Upload CRM CSV */}
        <section className="md:col-span-7 glass-panel p-5">
          <div className="flex flex-wrap items-center justify-between gap-4">
            <h2 className="text-[15px] font-semibold text-[#1d1d1f] tracking-[-0.01em]">
              {UI_TEXT.admin.uploadSectionTitle}
            </h2>

            <div>
              <input
                ref={fileInputRef}
                type="file"
                accept=".csv,text/csv"
                onChange={handleFileChange}
                className="hidden"
              />
              <button
                type="button"
                disabled={parsingCsv || uploadingCsv || autoTranslating}
                onClick={() => fileInputRef.current?.click()}
                className="glass-btn-primary inline-flex items-center gap-2 px-5 py-2 text-[13px] font-medium disabled:opacity-50 whitespace-nowrap shrink-0"
              >
                <Upload className="h-4 w-4" />
                {parsingCsv
                  ? UI_TEXT.admin.parsingFile
                  : UI_TEXT.admin.chooseCsvButton}
              </button>
            </div>
          </div>

          {/* Automatic Post-Upload Translation Status Line */}
          {SETTINGS.TRANSLATION_SWITCH_ENABLED && autoTranslateStatus && (
            <div
              role="status"
              className="mt-3 pt-3 border-t border-black/[0.06] flex flex-wrap items-center justify-between gap-2 text-[12px]"
            >
              {autoTranslateStatus.kind === 'running' ? (
                <span className="text-[#525257] font-medium">
                  {autoTranslateStatus.remaining === null
                    ? UI_TEXT.adminTranslations.runningInitial
                    : formatTemplate(
                        UI_TEXT.adminTranslations.runningRemaining,
                        {
                          remaining: formatInteger(
                            autoTranslateStatus.remaining
                          ),
                        }
                      )}
                </span>
              ) : autoTranslateStatus.kind === 'done' ? (
                <span className="inline-flex items-center gap-1.5 text-[#1d1d1f] font-medium">
                  <CheckCircle2 className="h-3.5 w-3.5 shrink-0 text-[#34c759]" />
                  {UI_TEXT.adminTranslations.finished}
                </span>
              ) : (
                <>
                  <span className="inline-flex items-center gap-1.5 text-[#ff3b30]">
                    <AlertCircle className="h-3.5 w-3.5 shrink-0" />
                    {autoTranslateStatus.message}
                  </span>
                  <button
                    type="button"
                    disabled={autoTranslating}
                    onClick={() => void runAutoTranslation()}
                    className="text-[12px] font-medium text-[#00227A] hover:text-[#0a35a3] hover:underline underline-offset-2 disabled:opacity-50 whitespace-nowrap shrink-0"
                  >
                    {UI_TEXT.adminTranslations.retryButton}
                  </button>
                </>
              )}
            </div>
          )}

          {/* Parse Error */}
          {csvError && (
            <div className="mt-4 rounded-[16px] bg-[#ff3b30]/[0.1] border border-[#ff3b30]/25 p-4 text-[13px] text-[#1d1d1f]">
              <div className="font-semibold text-[#ff3b30]">
                {UI_TEXT.admin.parseErrorTitle}
              </div>
              <p className="mt-1 text-[#1d1d1f]">{csvError}</p>
            </div>
          )}

          {/* Missing Required Columns */}
          {missingColumns.length > 0 && (
            <div className="mt-4 rounded-[16px] bg-[#ff3b30]/[0.1] border border-[#ff3b30]/25 p-4 text-[13px] text-[#1d1d1f]">
              <div className="font-semibold text-[#ff3b30]">
                {UI_TEXT.admin.missingColumnsTitle}
              </div>
              <p className="mt-1 text-[#525257]">
                {UI_TEXT.admin.missingColumnsSubtitle}
              </p>
              <ul className="mt-2 list-disc pl-5 space-y-1 font-mono-num text-[12px] text-[#1d1d1f]">
                {missingColumns.map((col) => (
                  <li key={col}>{col}</li>
                ))}
              </ul>
            </div>
          )}

          {/* Diff Summary Preview */}
          {pendingUpload && (
            <div className="glass-inset mt-4 p-5">
              <div className="flex flex-wrap items-center justify-between gap-2 mb-4">
                <h3 className="text-[14px] font-semibold text-[#1d1d1f]">
                  {UI_TEXT.admin.summaryTitle}
                </h3>
                <span className="text-[12px] text-[#86868b] font-mono-num truncate max-w-[260px]">
                  {pendingUpload.fileName}
                </span>
              </div>

              <DiffMetricsGrid diff={pendingUpload} />

              <div className="mt-5 flex flex-wrap items-center justify-end gap-3">
                <button
                  type="button"
                  disabled={uploadingCsv || autoTranslating}
                  onClick={() => setPendingUpload(null)}
                  className="glass-btn-secondary px-5 py-2 text-[13px] font-medium disabled:opacity-50 whitespace-nowrap shrink-0"
                >
                  {UI_TEXT.admin.cancelButton}
                </button>
                <button
                  type="button"
                  disabled={uploadingCsv || autoTranslating}
                  onClick={() => setReplaceDialogOpen(true)}
                  className="glass-btn-primary px-5 py-2 text-[13px] font-medium disabled:opacity-50 whitespace-nowrap shrink-0"
                >
                  {uploadingCsv
                    ? UI_TEXT.admin.uploadingButton
                    : UI_TEXT.admin.replaceDataButton}
                </button>
              </div>
            </div>
          )}
        </section>

        {/* B) Restore previous version */}
        <section className="md:col-span-5 glass-panel p-5">
          <div className="flex flex-wrap items-center justify-between gap-4">
            <h2 className="text-[15px] font-semibold text-[#1d1d1f] tracking-[-0.01em]">
              {UI_TEXT.admin.restoreSectionTitle}
            </h2>

            <button
              type="button"
              disabled={restoringPrev || uploadingCsv || autoTranslating}
              onClick={() => setRestoreDialogOpen(true)}
              className="glass-btn-secondary inline-flex items-center gap-2 px-5 py-2 text-[13px] font-medium disabled:opacity-50 whitespace-nowrap shrink-0"
            >
              <History className="h-4 w-4 text-[#86868b]" />
              {restoringPrev
                ? UI_TEXT.admin.restoringButton
                : UI_TEXT.admin.restoreButton}
            </button>
          </div>
        </section>
      </div>

      {/* C) Case Classification */}
      {SETTINGS.ADMIN_LOGIN_ENABLED && adminAuth ? (
        <AdminCaseClassification
          dataset={dataset}
          adminAuth={adminAuth}
          onReloadData={onReloadData}
          onSessionExpired={() => onSessionExpired?.()}
        />
      ) : (
        <section className="glass-panel p-6">
          <div className="mb-5 flex flex-wrap items-center justify-between gap-4">
            <div>
              <h2 className="text-[15px] font-semibold text-[#1d1d1f] tracking-[-0.01em]">
                {UI_TEXT.admin.classificationSectionTitle}
              </h2>
              <p className="mt-0.5 text-[12px] text-[#86868b]">
                {showAllCases
                  ? UI_TEXT.admin.classificationAllNote
                  : formatTemplate(UI_TEXT.admin.classificationDefaultNote, {
                      year: dataset.latestYear ?? '—',
                    })}
              </p>
            </div>

            <div className="flex flex-wrap items-center gap-3">
              {/* Case No filter */}
              <div className="relative">
                <Search className="pointer-events-none absolute left-3 top-1/2 h-3.5 w-3.5 -translate-y-1/2 text-[#86868b]" />
                <input
                  type="text"
                  value={classificationSearch}
                  onChange={(e) => setClassificationSearch(e.target.value)}
                  placeholder={UI_TEXT.admin.searchCaseInput}
                  className="glass-input h-9 w-44 pl-8 pr-3 text-[13px] placeholder:text-[#86868b]"
                />
              </div>

              {/* All cases switch */}
              <label className="inline-flex cursor-pointer items-center gap-2.5 select-none">
                <span className="text-[13px] font-medium text-[#1d1d1f]">
                  {UI_TEXT.admin.allCasesSwitch}
                </span>
                <button
                  type="button"
                  role="switch"
                  aria-checked={showAllCases}
                  onClick={() => setShowAllCases((prev) => !prev)}
                  className={`relative inline-flex h-6 w-11 shrink-0 items-center rounded-full transition-colors ${
                    showAllCases ? 'bg-[#00227A]' : 'bg-black/15'
                  }`}
                >
                  <span
                    className={`inline-block h-5 w-5 transform rounded-full bg-white shadow-sm transition-transform ${
                      showAllCases ? 'translate-x-[22px]' : 'translate-x-[2px]'
                    }`}
                  />
                </button>
              </label>

              {/* Save changes button */}
              <button
                type="button"
                disabled={editedItems.length === 0 || savingManual}
                onClick={handleSaveManual}
                className="glass-btn-primary inline-flex items-center gap-2 px-5 py-2 text-[13px] font-medium disabled:opacity-45 disabled:shadow-none disabled:cursor-not-allowed whitespace-nowrap shrink-0"
              >
                <Save className="h-4 w-4" />
                {savingManual
                  ? UI_TEXT.admin.savingChangesButton
                  : editedItems.length > 0
                    ? `${UI_TEXT.admin.saveChangesButton} (${editedItems.length})`
                    : UI_TEXT.admin.saveChangesButton}
              </button>
            </div>
          </div>

          {/* Datalists for existing Category & Segment suggestions */}
          <datalist id="existing-categories-list">
            {dataset.existingCategories.map((cat) => (
              <option key={cat} value={cat} />
            ))}
          </datalist>
          <datalist id="existing-segments-list">
            {dataset.existingCustomerSegments.map((seg) => (
              <option key={seg} value={seg} />
            ))}
          </datalist>

          <div className="mb-3 flex items-center justify-between text-[12px] text-[#86868b]">
            <span className="font-mono-num">
              {formatTemplate(UI_TEXT.admin.showingClassificationCount, {
                shown: formatInteger(displayedClassificationCases.length),
                total: formatInteger(classificationCases.length),
              })}
            </span>
            {editedItems.length > 0 && (
              <span className="font-medium text-[#00227A]">
                {formatTemplate(UI_TEXT.admin.editedBadge, {
                  count: editedItems.length,
                })}
              </span>
            )}
          </div>

          {displayedClassificationCases.length === 0 ? (
            <div className="glass-inset flex h-40 items-center justify-center text-[14px] text-[#86868b]">
              {UI_TEXT.admin.noCasesToClassify}
            </div>
          ) : (
            <div className="glass-table-wrap overflow-x-auto">
              <table className="w-full min-w-[1040px] border-collapse text-[13px]">
                <thead>
                  <tr className="bg-white/45 border-b border-black/[0.07]">
                    <th className="px-3.5 py-3 text-left text-[11px] font-medium uppercase tracking-[0.04em] text-[#86868b] whitespace-nowrap">
                      {UI_TEXT.admin.tableColumns.caseNo}
                    </th>
                    <th className="px-3.5 py-3 text-left text-[11px] font-medium uppercase tracking-[0.04em] text-[#86868b] whitespace-nowrap">
                      {UI_TEXT.admin.tableColumns.region}
                    </th>
                    <th className="px-3.5 py-3 text-left text-[11px] font-medium uppercase tracking-[0.04em] text-[#86868b] whitespace-nowrap">
                      {UI_TEXT.admin.tableColumns.country}
                    </th>
                    <th className="px-3.5 py-3 text-left text-[11px] font-medium uppercase tracking-[0.04em] text-[#86868b] whitespace-nowrap">
                      {UI_TEXT.admin.tableColumns.createdAt}
                    </th>
                    <th className="px-3.5 py-3 text-left text-[11px] font-medium uppercase tracking-[0.04em] text-[#86868b]">
                      {UI_TEXT.admin.tableColumns.summary}
                    </th>
                    <th className="px-3.5 py-3 text-left text-[11px] font-medium uppercase tracking-[0.04em] text-[#86868b] w-[200px]">
                      {UI_TEXT.admin.tableColumns.category}
                    </th>
                    <th className="px-3.5 py-3 text-left text-[11px] font-medium uppercase tracking-[0.04em] text-[#86868b] w-[170px]">
                      {UI_TEXT.admin.tableColumns.product}
                    </th>
                    <th className="px-3.5 py-3 text-left text-[11px] font-medium uppercase tracking-[0.04em] text-[#86868b] w-[150px]">
                      {UI_TEXT.admin.tableColumns.segment}
                    </th>
                  </tr>
                </thead>
                <tbody className="divide-y divide-black/[0.06]">
                  {displayedClassificationCases.map((c) => {
                    const editRow = edits[c.caseNo];
                    const isDirty = Boolean(editRow);
                    const categoryVal = editRow ? editRow.category : c.categoryOfComplaint;
                    const productVal = editRow ? editRow.product : c.product;
                    const segmentVal = editRow ? editRow.segment : c.customerSegment;

                    return (
                      <tr
                        key={c.caseNo}
                        className={
                          isDirty
                            ? 'bg-[#00227A]/[0.06]'
                            : 'hover:bg-white/45 transition-colors'
                        }
                      >
                        <td className="px-3.5 py-2.5 font-mono-num font-medium text-[#1d1d1f] whitespace-nowrap">
                          {c.caseNo}
                        </td>
                        <td className="px-3.5 py-2.5 text-[#1d1d1f] whitespace-nowrap">
                          {displayOrBlank(c.region)}
                        </td>
                        <td className="px-3.5 py-2.5 text-[#1d1d1f] whitespace-nowrap">
                          {displayOrBlank(c.country)}
                        </td>
                        <td className="px-3.5 py-2.5 font-mono-num text-[#86868b] whitespace-nowrap">
                          {c.createdAtRaw || '—'}
                        </td>
                        <td
                          className="px-3.5 py-2.5 text-[#1d1d1f] max-w-[240px] truncate"
                          title={c.summary}
                        >
                          {c.summary || '—'}
                        </td>
                        <td className="px-3 py-2">
                          <input
                            type="text"
                            list="existing-categories-list"
                            value={categoryVal}
                            onChange={(e) =>
                              handleFieldEdit(c.caseNo, 'category', e.target.value)
                            }
                            placeholder={UI_TEXT.admin.placeholders.category}
                            className="glass-input h-9 w-full px-3 text-[13px] placeholder:text-[#86868b]"
                          />
                        </td>
                        <td className="px-3 py-2">
                          <input
                            type="text"
                            value={productVal}
                            onChange={(e) =>
                              handleFieldEdit(c.caseNo, 'product', e.target.value)
                            }
                            placeholder={UI_TEXT.admin.placeholders.product}
                            className="glass-input h-9 w-full px-3 text-[13px] placeholder:text-[#86868b]"
                          />
                        </td>
                        <td className="px-3 py-2">
                          <input
                            type="text"
                            list="existing-segments-list"
                            value={segmentVal}
                            onChange={(e) =>
                              handleFieldEdit(c.caseNo, 'segment', e.target.value)
                            }
                            placeholder={UI_TEXT.admin.placeholders.segment}
                            className="glass-input h-9 w-full px-3 text-[13px] placeholder:text-[#86868b]"
                          />
                        </td>
                      </tr>
                    );
                  })}
                </tbody>
              </table>
            </div>
          )}
        </section>
      )}

      {/* Replace Data Confirmation Modal */}
      <ConfirmDialog
        open={replaceDialogOpen && Boolean(pendingUpload)}
        title={UI_TEXT.admin.replaceConfirmTitle}
        message={UI_TEXT.admin.replaceConfirmMessage}
        confirmLabel={
          uploadingCsv
            ? UI_TEXT.admin.uploadingButton
            : UI_TEXT.admin.replaceConfirmAction
        }
        busy={uploadingCsv}
        onConfirm={handleConfirmReplace}
        onCancel={() => setReplaceDialogOpen(false)}
      >
        {pendingUpload && <DiffMetricsGrid diff={pendingUpload} />}
      </ConfirmDialog>

      {/* Restore Previous Version Confirmation Modal */}
      <ConfirmDialog
        open={restoreDialogOpen}
        title={UI_TEXT.admin.restoreConfirmTitle}
        message={UI_TEXT.admin.restoreConfirmMessage}
        confirmLabel={
          restoringPrev
            ? UI_TEXT.admin.restoringButton
            : UI_TEXT.admin.restoreConfirmAction
        }
        confirmTone="danger"
        busy={restoringPrev}
        onConfirm={handleConfirmRestore}
        onCancel={() => setRestoreDialogOpen(false)}
      />
    </div>
  );
}

function DiffMetricsGrid({ diff }: { diff: CsvUploadDiff }) {
  const m = UI_TEXT.admin.summaryMetrics;
  const rows = [
    {
      label: m.rowsInFileVsCurrent,
      value: `${formatInteger(diff.fileRowCount)} vs ${formatInteger(diff.currentRowCount)}`,
    },
    {
      label: m.distinctCasesVsCurrent,
      value: `${formatInteger(diff.fileDistinctCases)} vs ${formatInteger(diff.currentDistinctCases)}`,
    },
    {
      label: m.newCasesInFile,
      value: formatInteger(diff.newCasesCount),
      highlight: diff.newCasesCount > 0 ? 'text-[#34c759]' : 'text-[#1d1d1f]',
    },
    {
      label: m.missingFromFile,
      value: formatInteger(diff.missingFromFileCount),
      highlight: diff.missingFromFileCount > 0 ? 'text-[#ff9500]' : 'text-[#1d1d1f]',
    },
    {
      label: m.columnsVsCurrent,
      value: `${formatInteger(diff.fileColumnCount)} vs ${formatInteger(diff.currentColumnCount)}`,
    },
  ];

  return (
    <div className="divide-y divide-black/[0.06] rounded-[12px] bg-white/75 border border-black/[0.06]">
      {rows.map((item) => (
        <div
          key={item.label}
          className="flex items-center justify-between gap-4 px-3.5 py-2.5 text-[13px]"
        >
          <span className="text-[#86868b]">{item.label}</span>
          <span
            className={`font-mono-num font-semibold whitespace-nowrap ${
              item.highlight ?? 'text-[#1d1d1f]'
            }`}
          >
            {item.value}
          </span>
        </div>
      ))}
    </div>
  );
}
