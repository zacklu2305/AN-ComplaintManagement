import { useEffect, useMemo, useState } from 'react';
import { SETTINGS, UI_TEXT } from '../config';
import type {
  DisplayLanguage,
  ProcessedRow,
  TranslationsState,
} from '../types';
import {
  formatEur,
  formatInteger,
  formatTemplate,
  getRawField,
  lookupEnglishTranslation,
} from '../utils/dataProcessing';
import { TranslationToggleButton } from './TranslationToggleButton';

interface InsightsTabProps {
  rows: ProcessedRow[];
  categories: string[];
  onOpenCase: (caseNo: string) => void;
  displayLanguage: DisplayLanguage;
  onDisplayLanguageChange: (next: DisplayLanguage) => void;
  translationsState: TranslationsState;
}

type RegionChoice = 'North Asia' | 'South Asia' | 'Entire Asia';
type StatusChoice = 'Open' | 'Closed' | 'Both';

// CRM text columns that use the English lookup when rendered in Insights
const TRANSLATABLE_TEXT_HEADERS = new Set<string>([
  'account - Account Name',
  'Description',
  'research_comments',
  'Proposed / Agreed solution',
  'coatingsResolve - Resolution Action',
]);

export function InsightsTab({
  rows,
  categories,
  onOpenCase,
  displayLanguage,
  onDisplayLanguageChange,
  translationsState,
}: InsightsTabProps) {
  const [category, setCategory] = useState<string>(() => categories[0] ?? '');
  const [region, setRegion] = useState<RegionChoice>('Entire Asia');
  const [status, setStatus] = useState<StatusChoice>('Both');

  // Keep default category synced to the first sorted category if data loads/reloads
  useEffect(() => {
    if (categories.length === 0) {
      setCategory('');
      return;
    }
    if (!category || !categories.includes(category)) {
      setCategory(categories[0]);
    }
  }, [categories, category]);

  // Every matching CRM row (NOT distinct cases)
  const matchingRows = useMemo(() => {
    if (!category) return [];

    return rows.filter((r) => {
      if (
        SETTINGS.INSIGHTS_SEGMENT_FILTER !== null &&
        r.ocfMarketSegment !== SETTINGS.INSIGHTS_SEGMENT_FILTER
      ) {
        return false;
      }
      if (r.categoryOfComplaint !== category) return false;

      // Region: North Asia, South Asia, or Entire Asia (North Asia + South Asia)
      if (region === 'Entire Asia') {
        if (r.region !== 'North Asia' && r.region !== 'South Asia') return false;
      } else if (r.region !== region) {
        return false;
      }

      // Case Status: Open = exactly "Open", Closed = exactly "Closed", Both = Open or Closed (never Dismissed)
      if (status === 'Open') {
        if (r.internalStatus !== 'Open') return false;
      } else if (status === 'Closed') {
        if (r.internalStatus !== 'Closed') return false;
      } else {
        if (r.internalStatus !== 'Open' && r.internalStatus !== 'Closed') {
          return false;
        }
      }

      return true;
    });
  }, [rows, category, region, status]);

  const isTranslationsUnavailable =
    translationsState.status === 'unavailable' ||
    translationsState.status === 'empty';
  const showEnglish =
    SETTINGS.TRANSLATION_SWITCH_ENABLED &&
    displayLanguage === 'english' &&
    !isTranslationsUnavailable;
  const useEnglishLookup = showEnglish && translationsState.status === 'ready';

  const readDisplayField = (
    row: ProcessedRow,
    headerName: string
  ): { text: string; originalTitle?: string } => {
    const raw = getRawField(row, headerName);
    if (!useEnglishLookup || !TRANSLATABLE_TEXT_HEADERS.has(headerName)) {
      return { text: raw };
    }
    const lookup = lookupEnglishTranslation(raw, translationsState.map);
    return {
      text: lookup.text,
      originalTitle:
        lookup.isTranslated && lookup.text.trim() !== raw.trim()
          ? raw
          : undefined,
    };
  };

  const cols = UI_TEXT.insights.columns;

  return (
    <div className="space-y-6">
      {/* Controls Panel */}
      <section className="glass-panel p-5">
        <div className="flex flex-wrap items-end gap-5">
          {/* Category of complaint dropdown (first position on the left, sorted A-Z from manual list) */}
          <div className="flex flex-col gap-1.5 min-w-[220px] flex-1 sm:flex-initial sm:min-w-[260px]">
            <label
              htmlFor="insights-category-select"
              className="text-[11px] font-medium uppercase tracking-[0.04em] text-[#86868b] px-1"
            >
              {UI_TEXT.insights.controls.category}
            </label>
            <select
              id="insights-category-select"
              value={category}
              onChange={(e) => setCategory(e.target.value)}
              className="glass-input h-9 px-3 text-[13px] font-medium text-[#1d1d1f]"
            >
              {categories.length === 0 ? (
                <option value="">—</option>
              ) : (
                categories.map((cat) => (
                  <option key={cat} value={cat}>
                    {cat}
                  </option>
                ))
              )}
            </select>
          </div>

          {/* Region */}
          <div className="flex flex-col gap-1.5">
            <span className="text-[11px] font-medium uppercase tracking-[0.04em] text-[#86868b] px-1">
              {UI_TEXT.insights.controls.region}
            </span>
            <div
              className="flex flex-wrap items-center gap-1.5"
              role="group"
              aria-label={UI_TEXT.insights.controls.region}
            >
              {(['North Asia', 'South Asia', 'Entire Asia'] as const).map((reg) => (
                <button
                  key={reg}
                  type="button"
                  onClick={() => setRegion(reg)}
                  className={`${
                    region === reg ? 'glass-pill-active' : 'glass-pill'
                  } px-3.5 py-1.5 text-[13px] font-medium whitespace-nowrap shrink-0`}
                >
                  {reg === 'North Asia'
                    ? UI_TEXT.insights.regions.northAsia
                    : reg === 'South Asia'
                      ? UI_TEXT.insights.regions.southAsia
                      : UI_TEXT.insights.regions.entireAsia}
                </button>
              ))}
            </div>
          </div>

          {/* Case Status */}
          <div className="flex flex-col gap-1.5">
            <span className="text-[11px] font-medium uppercase tracking-[0.04em] text-[#86868b] px-1">
              {UI_TEXT.insights.controls.caseStatus}
            </span>
            <div
              className="flex items-center gap-1.5"
              role="group"
              aria-label={UI_TEXT.insights.controls.caseStatus}
            >
              {(['Open', 'Closed', 'Both'] as const).map((st) => (
                <button
                  key={st}
                  type="button"
                  onClick={() => setStatus(st)}
                  className={`${
                    status === st ? 'glass-pill-active' : 'glass-pill'
                  } px-3.5 py-1.5 text-[13px] font-medium whitespace-nowrap shrink-0`}
                >
                  {st === 'Open'
                    ? UI_TEXT.insights.statuses.open
                    : st === 'Closed'
                      ? UI_TEXT.insights.statuses.closed
                      : UI_TEXT.insights.statuses.both}
                </button>
              ))}
            </div>
          </div>
        </div>
      </section>

      {/* Results Table Panel */}
      <section className="glass-panel p-6">
        <div className="mb-4 flex flex-wrap items-center justify-between gap-3">
          <div className="flex items-baseline gap-3">
            <h2 className="text-[15px] font-semibold text-[#1d1d1f] tracking-[-0.01em]">
              {UI_TEXT.insights.title}
            </h2>
            <span className="text-[12px] text-[#86868b] font-mono-num">
              {formatTemplate(UI_TEXT.insights.matchingRows, {
                count: formatInteger(matchingRows.length),
              })}
            </span>
          </div>

          <TranslationToggleButton
            value={displayLanguage}
            onChange={onDisplayLanguageChange}
            translationsState={translationsState}
          />
        </div>

        {matchingRows.length === 0 ? (
          <div className="glass-inset flex h-44 items-center justify-center px-4 text-[14px] text-[#86868b]">
            {UI_TEXT.app.noRecordFound}
          </div>
        ) : (
          <>
            <div className="glass-table-wrap overflow-x-auto">
              <table className="w-full min-w-[1260px] border-collapse text-[13px]">
                <thead>
                  <tr className="bg-white/45 border-b border-black/[0.07]">
                    <th className="px-3.5 py-3 text-left text-[11px] font-medium uppercase tracking-[0.04em] text-[#86868b] whitespace-nowrap">
                      {cols.caseNo}
                    </th>
                    <th className="px-3.5 py-3 text-left text-[11px] font-medium uppercase tracking-[0.04em] text-[#86868b] whitespace-nowrap">
                      {cols.region}
                    </th>
                    <th className="px-3.5 py-3 text-left text-[11px] font-medium uppercase tracking-[0.04em] text-[#86868b] whitespace-nowrap">
                      {cols.country}
                    </th>
                    <th className="px-3.5 py-3 text-left text-[11px] font-medium uppercase tracking-[0.04em] text-[#86868b] whitespace-nowrap">
                      {cols.status}
                    </th>
                    <th className="px-3.5 py-3 text-left text-[11px] font-medium uppercase tracking-[0.04em] text-[#86868b] whitespace-nowrap">
                      {cols.createAt}
                    </th>
                    <th className="px-3.5 py-3 text-left text-[11px] font-medium uppercase tracking-[0.04em] text-[#86868b] whitespace-nowrap">
                      {cols.closeAt}
                    </th>
                    <th className="px-3.5 py-3 text-left text-[11px] font-medium uppercase tracking-[0.04em] text-[#86868b] whitespace-nowrap">
                      {cols.owner}
                    </th>
                    <th className="px-3.5 py-3 text-left text-[11px] font-medium uppercase tracking-[0.04em] text-[#86868b] whitespace-nowrap">
                      {cols.accountName}
                    </th>
                    <th className="px-3.5 py-3 text-left text-[11px] font-medium uppercase tracking-[0.04em] text-[#86868b] whitespace-nowrap">
                      {cols.settlementType}
                    </th>
                    <th className="px-3.5 py-3 text-right text-[11px] font-medium uppercase tracking-[0.04em] text-[#86868b] whitespace-nowrap">
                      {cols.settlementValueEur}
                    </th>
                    <th className="px-3.5 py-3 text-left text-[11px] font-medium uppercase tracking-[0.04em] text-[#86868b] whitespace-nowrap">
                      {cols.productionSite}
                    </th>
                    <th className="px-3.5 py-3 text-left text-[11px] font-medium uppercase tracking-[0.04em] text-[#86868b] whitespace-nowrap">
                      {cols.product}
                    </th>
                    <th className="px-3.5 py-3 text-left text-[11px] font-medium uppercase tracking-[0.04em] text-[#86868b] whitespace-nowrap">
                      {cols.segment}
                    </th>
                  </tr>
                </thead>
                <tbody className="divide-y divide-black/[0.06]">
                  {matchingRows.map((r) => {
                    const accountNameCell = readDisplayField(
                      r,
                      'account - Account Name'
                    );

                    return (
                      <tr
                        key={r.rowIndex}
                        className="hover:bg-white/45 transition-colors"
                      >
                        <td className="px-3.5 py-2.5 whitespace-nowrap">
                          {r.caseNo ? (
                            <button
                              type="button"
                              onClick={() => onOpenCase(r.caseNo)}
                              className="font-mono-num font-medium text-[#00227A] hover:text-[#0a35a3] hover:underline underline-offset-2 transition-colors text-left"
                            >
                              {r.caseNo}
                            </button>
                          ) : (
                            <span className="font-mono-num text-[#86868b]">—</span>
                          )}
                        </td>
                        <td className="px-3.5 py-2.5 text-[#1d1d1f] whitespace-nowrap">
                          {r.region || '—'}
                        </td>
                        <td className="px-3.5 py-2.5 text-[#1d1d1f] whitespace-nowrap">
                          {r.country || '—'}
                        </td>
                        <td
                          className={`px-3.5 py-2.5 font-medium whitespace-nowrap ${
                            r.internalStatus === 'Closed'
                              ? 'text-[#34c759]'
                              : 'text-[#ff9500]'
                          }`}
                        >
                          {r.internalStatus || '—'}
                        </td>
                        <td className="px-3.5 py-2.5 font-mono-num text-[#86868b] whitespace-nowrap">
                          {r.createdAtRaw || '—'}
                        </td>
                        <td className="px-3.5 py-2.5 font-mono-num text-[#86868b] whitespace-nowrap">
                          {getRawField(r, 'case_closing_date_time') || '—'}
                        </td>
                        <td className="px-3.5 py-2.5 text-[#1d1d1f] whitespace-nowrap">
                          {getRawField(r, 'owner - Full Name') || '—'}
                        </td>
                        <td
                          className="px-3.5 py-2.5 text-[#1d1d1f] min-w-[180px] max-w-[260px] break-words"
                          title={accountNameCell.originalTitle}
                        >
                          {accountNameCell.text || '—'}
                        </td>
                        <td className="px-3.5 py-2.5 text-[#1d1d1f] whitespace-nowrap">
                          {r.settlementType || '—'}
                        </td>
                        <td className="px-3.5 py-2.5 text-right tabular-nums font-medium text-[#1d1d1f] whitespace-nowrap">
                          {formatEur(r.settlementEur, 2)}
                        </td>
                        <td className="px-3.5 py-2.5 text-[#1d1d1f] whitespace-nowrap">
                          {getRawField(r, 'Production/dispatching site') || '—'}
                        </td>
                        <td className="px-3.5 py-2.5 text-[#1d1d1f] whitespace-nowrap">
                          {r.product || '—'}
                        </td>
                        <td className="px-3.5 py-2.5 text-[#1d1d1f] whitespace-nowrap">
                          {r.customerSegment || '—'}
                        </td>
                      </tr>
                    );
                  })}
                </tbody>
              </table>
            </div>

            {showEnglish && (
              <p className="mt-3 text-[12px] text-[#86868b]">
                {UI_TEXT.translationSwitch.autoTranslatedCaption}
              </p>
            )}
          </>
        )}
      </section>
    </div>
  );
}
