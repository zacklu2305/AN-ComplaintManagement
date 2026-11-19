import { useEffect, useMemo, useRef, useState } from 'react';
import {
  AlertCircle,
  CheckCircle2,
  Plus,
  RotateCcw,
  Search,
} from 'lucide-react';
import { UI_TEXT } from '../config';
import type { AdminAuth, ManualEntry, ProcessedDataset } from '../types';
import {
  formatInteger,
  formatTemplate,
  postAdminAction,
} from '../utils/dataProcessing';
import { ConfirmDialog } from './ConfirmDialog';

interface AdminCaseClassificationProps {
  dataset: ProcessedDataset;
  adminAuth: AdminAuth;
  onReloadData: () => Promise<void>;
  onSessionExpired: () => void;
}

const MAX_VISIBLE_CRM_CASES = 50;

export function AdminCaseClassification({
  dataset,
  adminAuth,
  onReloadData,
  onSessionExpired,
}: AdminCaseClassificationProps) {
  const t = UI_TEXT.adminManual;

  // Search & toolbar state
  const [searchCase, setSearchCase] = useState('');

  // Section feedback & busy guard (blocks double clicks and disables all section buttons)
  const [busyAction, setBusyAction] = useState<
    null | 'save' | 'add' | 'delete' | 'undo'
  >(null);
  const [feedback, setFeedback] = useState<{
    type: 'success' | 'error';
    message: string;
  } | null>(null);

  // Inline Edit state (strictly one row at a time)
  const [editingIndex, setEditingIndex] = useState<number | null>(null);
  const [editCategory, setEditCategory] = useState('');
  const [editProduct, setEditProduct] = useState('');
  const [editSegment, setEditSegment] = useState('');

  // Add Record panel state
  const [addPanelOpen, setAddPanelOpen] = useState(false);
  const [addCaseInput, setAddCaseInput] = useState('');
  const [addCategory, setAddCategory] = useState('');
  const [addProduct, setAddProduct] = useState('');
  const [addSegment, setAddSegment] = useState('');
  const [addCaseError, setAddCaseError] = useState<string | null>(null);
  const [caseDropdownOpen, setCaseDropdownOpen] = useState(false);
  const addCaseContainerRef = useRef<HTMLDivElement>(null);

  // Confirm dialogs
  const [deleteTargetCase, setDeleteTargetCase] = useState<string | null>(null);
  const [undoDialogOpen, setUndoDialogOpen] = useState(false);

  const sectionBusy = busyAction !== null;

  // Close Add-Record Case dropdown when clicking outside
  useEffect(() => {
    if (!caseDropdownOpen) return;
    function handleOutside(e: MouseEvent) {
      if (
        addCaseContainerRef.current &&
        !addCaseContainerRef.current.contains(e.target as Node)
      ) {
        setCaseDropdownOpen(false);
      }
    }
    document.addEventListener('mousedown', handleOutside);
    return () => document.removeEventListener('mousedown', handleOutside);
  }, [caseDropdownOpen]);

  // Distinct CRM Case numbers (canonical case map for case-insensitive exact match)
  const { crmCaseList, crmCaseLookup } = useMemo(() => {
    const map = new Map<string, string>();
    for (const r of dataset.rows) {
      const c = r.caseNo.trim();
      if (!c) continue;
      const key = c.toLowerCase();
      if (!map.has(key)) {
        map.set(key, c);
      }
    }
    const list = Array.from(map.values()).sort((a, b) => a.localeCompare(b));
    return { crmCaseList: list, crmCaseLookup: map };
  }, [dataset.rows]);

  // Existing cases already in the manual list (case-insensitive)
  const existingManualCaseSet = useMemo(() => {
    const s = new Set<string>();
    for (const item of dataset.manual) {
      const c = item.case.trim().toLowerCase();
      if (c) s.add(c);
    }
    return s;
  }, [dataset.manual]);

  // Distinct existing column suggestions from manual list
  const columnSuggestions = useMemo(() => {
    const categories = new Set<string>();
    const products = new Set<string>();
    const segments = new Set<string>();

    for (const item of dataset.manual) {
      if (item.category.trim()) categories.add(item.category.trim());
      if (item.product.trim()) products.add(item.product.trim());
      if (item.segment.trim()) segments.add(item.segment.trim());
    }

    return {
      categories: Array.from(categories).sort((a, b) => a.localeCompare(b)),
      products: Array.from(products).sort((a, b) => a.localeCompare(b)),
      segments: Array.from(segments).sort((a, b) => a.localeCompare(b)),
    };
  }, [dataset.manual]);

  // Filtered rows in the exact same order as dataset.manual
  const visibleManualRows = useMemo(() => {
    const q = searchCase.trim().toLowerCase();
    const mapped = dataset.manual.map((entry, originalIndex) => ({
      entry,
      originalIndex,
    }));
    if (!q) return mapped;
    return mapped.filter(({ entry }) =>
      entry.case.toLowerCase().includes(q)
    );
  }, [dataset.manual, searchCase]);

  // Filtered CRM Case dropdown options (at most 50 visible at a time)
  const filteredCrmDropdown = useMemo(() => {
    const q = addCaseInput.trim().toLowerCase();
    const matches = q
      ? crmCaseList.filter((c) => c.toLowerCase().includes(q))
      : crmCaseList;
    return {
      totalMatches: matches.length,
      items: matches.slice(0, MAX_VISIBLE_CRM_CASES),
    };
  }, [crmCaseList, addCaseInput]);

  // Helper to send authenticated manual actions & handle AUTH expiration cleanly
  const runAuthenticatedPost = async (
    payload: Record<string, unknown>
  ): Promise<{ ok: boolean; message: string; expired?: boolean }> => {
    try {
      const res = await postAdminAction({
        ...payload,
        email: adminAuth.email,
        session: adminAuth.session,
      });

      if (res.code === 'AUTH') {
        onSessionExpired();
        return { ok: false, message: '', expired: true };
      }

      if (res.status === 'success') {
        return { ok: true, message: res.message || 'Changes saved.' };
      }

      return {
        ok: false,
        message: res.message || UI_TEXT.adminLogin.serverUnreachable,
      };
    } catch (err) {
      return {
        ok: false,
        message:
          err instanceof Error
            ? err.message
            : UI_TEXT.adminLogin.serverUnreachable,
      };
    }
  };

  // Start inline editing for a single row
  const startEditRow = (entry: ManualEntry, originalIndex: number) => {
    if (sectionBusy) return;
    setFeedback(null);
    setEditingIndex(originalIndex);
    setEditCategory(entry.category);
    setEditProduct(entry.product);
    setEditSegment(entry.segment);
  };

  const cancelEditRow = () => {
    if (sectionBusy) return;
    setEditingIndex(null);
  };

  // Save inline edit
  const handleSaveEdit = async (caseNo: string) => {
    if (sectionBusy) return;
    setBusyAction('save');
    setFeedback(null);

    const result = await runAuthenticatedPost({
      action: 'saveManual',
      items: [
        {
          case: caseNo,
          category: editCategory.trim(),
          product: editProduct.trim(),
          segment: editSegment.trim(),
        },
      ],
    });

    if (result.expired) {
      setBusyAction(null);
      return;
    }

    if (result.ok) {
      setEditingIndex(null);
      setFeedback({ type: 'success', message: result.message });
      await onReloadData();
    } else {
      // Keep what the user typed on error
      setFeedback({ type: 'error', message: result.message });
    }
    setBusyAction(null);
  };

  // Confirm delete
  const handleConfirmDelete = async () => {
    if (sectionBusy || !deleteTargetCase) return;
    const target = deleteTargetCase;
    setBusyAction('delete');
    setFeedback(null);

    const result = await runAuthenticatedPost({
      action: 'deleteManual',
      cases: [target],
    });

    if (result.expired) {
      setDeleteTargetCase(null);
      setBusyAction(null);
      return;
    }

    setDeleteTargetCase(null);
    if (result.ok) {
      setEditingIndex(null);
      setFeedback({ type: 'success', message: result.message });
      await onReloadData();
    } else {
      setFeedback({ type: 'error', message: result.message });
    }
    setBusyAction(null);
  };

  // Add Record submission
  const handleSubmitAdd = async (e: React.FormEvent) => {
    e.preventDefault();
    if (sectionBusy) return;

    const trimmed = addCaseInput.trim();
    const canonicalCase = crmCaseLookup.get(trimmed.toLowerCase());
    if (!trimmed || !canonicalCase) {
      setAddCaseError(t.caseNotFoundError);
      return;
    }

    if (existingManualCaseSet.has(canonicalCase.toLowerCase())) {
      setAddCaseError(t.caseAlreadyInListError);
      return;
    }

    setAddCaseError(null);
    setBusyAction('add');
    setFeedback(null);

    const result = await runAuthenticatedPost({
      action: 'addManual',
      item: {
        case: canonicalCase,
        category: addCategory.trim(),
        product: addProduct.trim(),
        segment: addSegment.trim(),
      },
    });

    if (result.expired) {
      setBusyAction(null);
      return;
    }

    if (result.ok) {
      setAddPanelOpen(false);
      setAddCaseInput('');
      setAddCategory('');
      setAddProduct('');
      setAddSegment('');
      setAddCaseError(null);
      setCaseDropdownOpen(false);
      setFeedback({ type: 'success', message: result.message });
      await onReloadData();
    } else {
      // Keep what the user typed on error
      setFeedback({ type: 'error', message: result.message });
    }
    setBusyAction(null);
  };

  // Confirm Undo last change
  const handleConfirmUndo = async () => {
    if (sectionBusy) return;
    setBusyAction('undo');
    setFeedback(null);

    const result = await runAuthenticatedPost({
      action: 'restoreManualPrev',
    });

    if (result.expired) {
      setUndoDialogOpen(false);
      setBusyAction(null);
      return;
    }

    setUndoDialogOpen(false);
    if (result.ok) {
      setEditingIndex(null);
      setFeedback({ type: 'success', message: result.message });
      await onReloadData();
    } else {
      setFeedback({ type: 'error', message: result.message });
    }
    setBusyAction(null);
  };

  return (
    <section className="glass-panel p-6">
      {/* Header line: title + record count */}
      <div className="mb-4 flex flex-wrap items-baseline justify-between gap-2">
        <h2 className="text-[15px] font-semibold text-[#1d1d1f] tracking-[-0.01em]">
          {t.title}
        </h2>
        <span className="text-[12px] text-[#86868b] font-mono-num">
          {formatTemplate(t.recordCount, {
            count: formatInteger(dataset.manual.length),
          })}
        </span>
      </div>

      {/* Toolbar: Search case, Add record, Undo last change */}
      <div className="mb-4 flex flex-wrap items-center gap-3">
        <div className="relative flex-1 min-w-[200px] sm:max-w-xs">
          <Search className="pointer-events-none absolute left-3 top-1/2 h-4 w-4 -translate-y-1/2 text-[#86868b]" />
          <input
            type="text"
            value={searchCase}
            onChange={(e) => setSearchCase(e.target.value)}
            placeholder={t.searchPlaceholder}
            className="glass-input h-10 w-full pl-9 pr-3 text-[16px] sm:text-[13px] placeholder:text-[#86868b]"
          />
        </div>

        <div className="flex flex-wrap items-center gap-2.5 sm:ml-auto">
          <button
            type="button"
            disabled={sectionBusy}
            onClick={() => {
              setFeedback(null);
              setAddCaseError(null);
              setAddPanelOpen((prev) => !prev);
            }}
            className="glass-btn-primary inline-flex h-10 items-center gap-1.5 px-4 text-[13px] font-medium disabled:opacity-50 whitespace-nowrap shrink-0"
          >
            <Plus className="h-4 w-4" />
            {t.addRecordButton}
          </button>

          <button
            type="button"
            disabled={sectionBusy}
            onClick={() => {
              setFeedback(null);
              setUndoDialogOpen(true);
            }}
            className="glass-btn-secondary inline-flex h-10 items-center gap-1.5 px-4 text-[13px] font-medium disabled:opacity-50 whitespace-nowrap shrink-0"
          >
            <RotateCcw className="h-3.5 w-3.5 text-[#525257]" />
            {busyAction === 'undo' ? t.undoingButton : t.undoLastChangeButton}
          </button>
        </div>
      </div>

      {/* Section Feedback */}
      {feedback && (
        <div
          role={feedback.type === 'error' ? 'alert' : 'status'}
          className={`mb-4 flex items-start gap-2.5 rounded-[14px] px-3.5 py-2.5 text-[13px] border ${
            feedback.type === 'success'
              ? 'bg-[#34c759]/[0.1] border-[#34c759]/25 text-[#1d1d1f]'
              : 'bg-[#ff3b30]/[0.09] border-[#ff3b30]/25 text-[#1d1d1f]'
          }`}
        >
          {feedback.type === 'success' ? (
            <CheckCircle2 className="h-4 w-4 shrink-0 text-[#248a3d] mt-0.5" />
          ) : (
            <AlertCircle className="h-4 w-4 shrink-0 text-[#ff3b30] mt-0.5" />
          )}
          <span className="leading-relaxed">{feedback.message}</span>
        </div>
      )}

      {/* Column Suggestion Datalists */}
      <datalist id="manual-category-suggestions">
        {columnSuggestions.categories.map((val) => (
          <option key={val} value={val} />
        ))}
      </datalist>
      <datalist id="manual-product-suggestions">
        {columnSuggestions.products.map((val) => (
          <option key={val} value={val} />
        ))}
      </datalist>
      <datalist id="manual-segment-suggestions">
        {columnSuggestions.segments.map((val) => (
          <option key={val} value={val} />
        ))}
      </datalist>

      {/* Add Record Panel above table (glass-inset, NO nested backdrop-filter) */}
      {addPanelOpen && (
        <form
          onSubmit={handleSubmitAdd}
          className="glass-inset relative z-20 mb-5 p-4 sm:p-5 space-y-4"
        >
          <div className="text-[14px] font-semibold text-[#1d1d1f]">
            {t.addPanelTitle}
          </div>

          <div className="grid grid-cols-1 sm:grid-cols-2 lg:grid-cols-4 gap-3.5">
            {/* Case searchable dropdown / input */}
            <div ref={addCaseContainerRef} className="relative flex flex-col gap-1.5">
              <label
                htmlFor="add-manual-case"
                className="text-[11px] font-medium uppercase tracking-[0.04em] text-[#86868b] px-1"
              >
                {t.columns.caseNo}
              </label>
              <input
                id="add-manual-case"
                type="text"
                autoComplete="off"
                disabled={sectionBusy}
                value={addCaseInput}
                onFocus={() => setCaseDropdownOpen(true)}
                onClick={() => setCaseDropdownOpen(true)}
                onChange={(e) => {
                  setAddCaseInput(e.target.value);
                  setAddCaseError(null);
                  setCaseDropdownOpen(true);
                }}
                onKeyDown={(e) => {
                  if (e.key === 'Escape') {
                    setCaseDropdownOpen(false);
                  }
                }}
                placeholder={t.caseInputPlaceholder}
                className="glass-input h-10 w-full px-3 text-[16px] sm:text-[13px] font-mono-num placeholder:font-sans placeholder:text-[#86868b] disabled:opacity-60"
              />

              {/* Plain solid white dropdown panel (no backdrop-filter) */}
              {caseDropdownOpen && !sectionBusy && (
                <div className="absolute left-0 top-[calc(100%+4px)] z-30 w-full rounded-[14px] bg-white border border-black/[0.1] shadow-[0_12px_28px_rgba(0,0,0,0.14)] overflow-hidden">
                  {filteredCrmDropdown.items.length === 0 ? (
                    <div className="px-3.5 py-2.5 text-[13px] text-[#86868b]">
                      {t.noMatchingCrmCase}
                    </div>
                  ) : (
                    <>
                      <ul className="max-h-60 overflow-y-auto py-1">
                        {filteredCrmDropdown.items.map((crmCase) => {
                          const alreadyListed = existingManualCaseSet.has(
                            crmCase.toLowerCase()
                          );
                          return (
                            <li key={crmCase}>
                              <button
                                type="button"
                                disabled={alreadyListed}
                                onMouseDown={(e) => {
                                  e.preventDefault();
                                  if (alreadyListed) return;
                                  setAddCaseInput(crmCase);
                                  setAddCaseError(null);
                                  setCaseDropdownOpen(false);
                                }}
                                className={`flex w-full items-center justify-between gap-2 px-3 py-2 text-left text-[13px] font-mono-num transition-colors ${
                                  alreadyListed
                                    ? 'text-[#86868b]/70 bg-black/[0.02] cursor-not-allowed'
                                    : 'text-[#1d1d1f] hover:bg-[#eef2fb] hover:text-[#00227A] cursor-pointer'
                                }`}
                              >
                                <span className="truncate">{crmCase}</span>
                                {alreadyListed && (
                                  <span className="font-sans text-[11px] text-[#86868b] whitespace-nowrap shrink-0">
                                    {t.alreadyInListTag}
                                  </span>
                                )}
                              </button>
                            </li>
                          );
                        })}
                      </ul>
                      {filteredCrmDropdown.totalMatches > MAX_VISIBLE_CRM_CASES && (
                        <div className="border-t border-black/[0.06] bg-[#f5f7fc] px-3 py-1.5 text-[11px] text-[#86868b]">
                          {t.showingFirstCrmMatches}
                        </div>
                      )}
                    </>
                  )}
                </div>
              )}

              {addCaseError && (
                <span role="alert" className="px-1 text-[12px] font-medium text-[#ff3b30]">
                  {addCaseError}
                </span>
              )}
            </div>

            {/* Category of Complaint */}
            <div className="flex flex-col gap-1.5">
              <label
                htmlFor="add-manual-category"
                className="text-[11px] font-medium uppercase tracking-[0.04em] text-[#86868b] px-1"
              >
                {t.columns.category}
              </label>
              <input
                id="add-manual-category"
                type="text"
                list="manual-category-suggestions"
                disabled={sectionBusy}
                value={addCategory}
                onChange={(e) => setAddCategory(e.target.value)}
                placeholder={UI_TEXT.admin.placeholders.category}
                className="glass-input h-10 w-full px-3 text-[16px] sm:text-[13px] placeholder:text-[#86868b] disabled:opacity-60"
              />
            </div>

            {/* Product */}
            <div className="flex flex-col gap-1.5">
              <label
                htmlFor="add-manual-product"
                className="text-[11px] font-medium uppercase tracking-[0.04em] text-[#86868b] px-1"
              >
                {t.columns.product}
              </label>
              <input
                id="add-manual-product"
                type="text"
                list="manual-product-suggestions"
                disabled={sectionBusy}
                value={addProduct}
                onChange={(e) => setAddProduct(e.target.value)}
                placeholder={UI_TEXT.admin.placeholders.product}
                className="glass-input h-10 w-full px-3 text-[16px] sm:text-[13px] placeholder:text-[#86868b] disabled:opacity-60"
              />
            </div>

            {/* Segment */}
            <div className="flex flex-col gap-1.5">
              <label
                htmlFor="add-manual-segment"
                className="text-[11px] font-medium uppercase tracking-[0.04em] text-[#86868b] px-1"
              >
                {t.columns.segment}
              </label>
              <input
                id="add-manual-segment"
                type="text"
                list="manual-segment-suggestions"
                disabled={sectionBusy}
                value={addSegment}
                onChange={(e) => setAddSegment(e.target.value)}
                placeholder={UI_TEXT.admin.placeholders.segment}
                className="glass-input h-10 w-full px-3 text-[16px] sm:text-[13px] placeholder:text-[#86868b] disabled:opacity-60"
              />
            </div>
          </div>

          <div className="flex items-center justify-end gap-2.5 pt-1">
            <button
              type="button"
              disabled={sectionBusy}
              onClick={() => {
                setAddPanelOpen(false);
                setAddCaseError(null);
                setCaseDropdownOpen(false);
              }}
              className="glass-btn-secondary h-9 px-4 text-[13px] font-medium disabled:opacity-50"
            >
              {t.actions.cancel}
            </button>
            <button
              type="submit"
              disabled={sectionBusy}
              className="glass-btn-primary h-9 px-5 text-[13px] font-medium disabled:opacity-50"
            >
              {busyAction === 'add' ? t.actions.adding : t.actions.add}
            </button>
          </div>
        </form>
      )}

      {/* ManualEntry-style Table (sticky header, thin grid lines, vertical + horizontal internal scroll) */}
      {dataset.manual.length === 0 ? (
        <div className="glass-inset flex h-40 items-center justify-center text-[14px] text-[#86868b]">
          {t.emptyState}
        </div>
      ) : visibleManualRows.length === 0 ? (
        <div className="glass-inset flex h-40 items-center justify-center text-[14px] text-[#86868b]">
          {t.noSearchMatch}
        </div>
      ) : (
        <div className="glass-table-wrap max-h-[60vh] overflow-auto">
          <table className="w-full min-w-[760px] border-collapse text-[13px]">
            <thead>
              <tr className="sticky top-0 z-10 bg-[#f1f4fb] border-b border-black/[0.1]">
                <th className="px-3.5 py-2.5 text-left text-[11px] font-semibold uppercase tracking-[0.04em] text-[#525257] border-r border-black/[0.08] whitespace-nowrap w-[160px]">
                  {t.columns.caseNo}
                </th>
                <th className="px-3.5 py-2.5 text-left text-[11px] font-semibold uppercase tracking-[0.04em] text-[#525257] border-r border-black/[0.08] min-w-[200px]">
                  {t.columns.category}
                </th>
                <th className="px-3.5 py-2.5 text-left text-[11px] font-semibold uppercase tracking-[0.04em] text-[#525257] border-r border-black/[0.08] min-w-[160px]">
                  {t.columns.product}
                </th>
                <th className="px-3.5 py-2.5 text-left text-[11px] font-semibold uppercase tracking-[0.04em] text-[#525257] border-r border-black/[0.08] min-w-[140px]">
                  {t.columns.segment}
                </th>
                <th className="px-3.5 py-2.5 text-left text-[11px] font-semibold uppercase tracking-[0.04em] text-[#525257] whitespace-nowrap w-[130px]">
                  {t.columns.actions}
                </th>
              </tr>
            </thead>
            <tbody>
              {visibleManualRows.map(({ entry, originalIndex }) => {
                const isEditing = editingIndex === originalIndex;
                return (
                  <tr
                    key={`${entry.case}-${originalIndex}`}
                    className={`border-b border-black/[0.08] ${
                      isEditing
                        ? 'bg-[#00227A]/[0.06]'
                        : 'bg-white/45 hover:bg-white/75 transition-colors'
                    }`}
                  >
                    <td className="px-3.5 py-2 font-mono-num font-medium text-[#1d1d1f] border-r border-black/[0.08] whitespace-nowrap">
                      {entry.case}
                    </td>

                    {isEditing ? (
                      <>
                        <td className="p-1.5 border-r border-black/[0.08]">
                          <input
                            type="text"
                            list="manual-category-suggestions"
                            disabled={sectionBusy}
                            value={editCategory}
                            onChange={(e) => setEditCategory(e.target.value)}
                            className="glass-input h-9 w-full px-2.5 text-[16px] sm:text-[13px] disabled:opacity-60"
                          />
                        </td>
                        <td className="p-1.5 border-r border-black/[0.08]">
                          <input
                            type="text"
                            list="manual-product-suggestions"
                            disabled={sectionBusy}
                            value={editProduct}
                            onChange={(e) => setEditProduct(e.target.value)}
                            className="glass-input h-9 w-full px-2.5 text-[16px] sm:text-[13px] disabled:opacity-60"
                          />
                        </td>
                        <td className="p-1.5 border-r border-black/[0.08]">
                          <input
                            type="text"
                            list="manual-segment-suggestions"
                            disabled={sectionBusy}
                            value={editSegment}
                            onChange={(e) => setEditSegment(e.target.value)}
                            className="glass-input h-9 w-full px-2.5 text-[16px] sm:text-[13px] disabled:opacity-60"
                          />
                        </td>
                        <td className="px-3.5 py-2 whitespace-nowrap">
                          <div className="flex items-center gap-3">
                            <button
                              type="button"
                              disabled={sectionBusy}
                              onClick={() => void handleSaveEdit(entry.case)}
                              className="text-[13px] font-semibold text-[#00227A] hover:text-[#0a35a3] disabled:opacity-50"
                            >
                              {busyAction === 'save'
                                ? t.actions.saving
                                : t.actions.save}
                            </button>
                            <button
                              type="button"
                              disabled={sectionBusy}
                              onClick={cancelEditRow}
                              className="text-[13px] font-medium text-[#525257] hover:text-[#1d1d1f] disabled:opacity-50"
                            >
                              {t.actions.cancel}
                            </button>
                          </div>
                        </td>
                      </>
                    ) : (
                      <>
                        <td className="px-3.5 py-2 text-[#1d1d1f] border-r border-black/[0.08] break-words">
                          {entry.category}
                        </td>
                        <td className="px-3.5 py-2 text-[#1d1d1f] border-r border-black/[0.08] break-words">
                          {entry.product}
                        </td>
                        <td className="px-3.5 py-2 text-[#1d1d1f] border-r border-black/[0.08] break-words">
                          {entry.segment}
                        </td>
                        <td className="px-3.5 py-2 whitespace-nowrap">
                          <div className="flex items-center gap-3">
                            <button
                              type="button"
                              disabled={sectionBusy}
                              onClick={() => startEditRow(entry, originalIndex)}
                              className="text-[13px] font-medium text-[#00227A] hover:text-[#0a35a3] disabled:opacity-45"
                            >
                              {t.actions.edit}
                            </button>
                            <button
                              type="button"
                              disabled={sectionBusy}
                              onClick={() => {
                                setFeedback(null);
                                setDeleteTargetCase(entry.case);
                              }}
                              className="text-[13px] font-medium text-[#ff3b30] hover:text-[#d62c22] disabled:opacity-45"
                            >
                              {t.actions.delete}
                            </button>
                          </div>
                        </td>
                      </>
                    )}
                  </tr>
                );
              })}
            </tbody>
          </table>
        </div>
      )}

      {/* Delete Confirm Dialog */}
      <ConfirmDialog
        open={deleteTargetCase !== null}
        title={t.deleteConfirmTitle}
        message={formatTemplate(t.deleteConfirmMessage, {
          caseNo: deleteTargetCase ?? '',
        })}
        confirmLabel={
          busyAction === 'delete' ? t.actions.deleting : t.deleteConfirmAction
        }
        cancelLabel={t.actions.cancel}
        confirmTone="danger"
        busy={busyAction === 'delete'}
        onConfirm={() => void handleConfirmDelete()}
        onCancel={() => setDeleteTargetCase(null)}
      />

      {/* Undo Last Change Confirm Dialog */}
      <ConfirmDialog
        open={undoDialogOpen}
        title={t.undoConfirmTitle}
        message={t.undoConfirmMessage}
        confirmLabel={
          busyAction === 'undo' ? t.undoingButton : t.undoConfirmAction
        }
        cancelLabel={t.actions.cancel}
        busy={busyAction === 'undo'}
        onConfirm={() => void handleConfirmUndo()}
        onCancel={() => setUndoDialogOpen(false)}
      />
    </section>
  );
}
