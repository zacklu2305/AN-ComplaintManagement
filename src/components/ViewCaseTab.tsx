import { useEffect, useMemo, useRef, useState } from 'react';
import { ChevronDown, Search, X } from 'lucide-react';
import { SETTINGS, UI_TEXT } from '../config';
import type {
  DisplayLanguage,
  ProcessedRow,
  TranslationsState,
} from '../types';
import {
  formatEur,
  getRawField,
  lookupEnglishTranslation,
} from '../utils/dataProcessing';
import { TranslationToggleButton } from './TranslationToggleButton';

interface ViewCaseTabProps {
  rows: ProcessedRow[];
  selectedCaseNo: string;
  onSelectCaseNo: (caseNo: string) => void;
  isLoadingData?: boolean;
  displayLanguage: DisplayLanguage;
  onDisplayLanguageChange: (next: DisplayLanguage) => void;
  translationsState: TranslationsState;
}

interface DetailRowItem {
  label: string;
  value: string;
  mono?: boolean;
  multiline?: boolean;
  originalTitle?: string;
}

function normalizeSearchToken(value: string): string {
  return value.replace(/\s+/g, '').toLowerCase();
}

export function ViewCaseTab({
  rows,
  selectedCaseNo,
  onSelectCaseNo,
  isLoadingData = false,
  displayLanguage,
  onDisplayLanguageChange,
  translationsState,
}: ViewCaseTabProps) {
  const [inputText, setInputText] = useState(selectedCaseNo);
  const [dropdownOpen, setDropdownOpen] = useState(false);
  const [highlightedIndex, setHighlightedIndex] = useState(0);

  const comboContainerRef = useRef<HTMLDivElement>(null);
  const inputRef = useRef<HTMLInputElement>(null);
  const listRef = useRef<HTMLUListElement>(null);

  const isDisabled = isLoadingData || rows.length === 0;

  // Every distinct non-empty Case number found in CRM data, sorted alphabetically
  const allCaseNumbers = useMemo(() => {
    const caseSet = new Set<string>();
    for (const r of rows) {
      const c = r.caseNo.trim();
      if (c) caseSet.add(c);
    }
    return Array.from(caseSet).sort((a, b) => a.localeCompare(b));
  }, [rows]);

  // Sync input text whenever selectedCaseNo changes externally (e.g., clicked from Insights)
  useEffect(() => {
    setInputText(selectedCaseNo);
  }, [selectedCaseNo]);

  // Live-filtered case numbers (contains, case-insensitive, spaces ignored)
  // When user clicks an already-selected field without editing it, show the full list
  const filteredCases = useMemo(() => {
    const normInput = normalizeSearchToken(inputText);
    const normSelected = normalizeSearchToken(selectedCaseNo);
    if (!normInput || (selectedCaseNo && normInput === normSelected)) {
      return allCaseNumbers;
    }
    return allCaseNumbers.filter((c) =>
      normalizeSearchToken(c).includes(normInput)
    );
  }, [allCaseNumbers, inputText, selectedCaseNo]);

  // Reset highlighted row whenever filtered list changes
  useEffect(() => {
    if (!dropdownOpen) return;
    if (selectedCaseNo) {
      const idx = filteredCases.indexOf(selectedCaseNo);
      setHighlightedIndex(idx >= 0 ? idx : 0);
    } else {
      setHighlightedIndex(0);
    }
  }, [filteredCases, dropdownOpen, selectedCaseNo]);

  // Keep highlighted option visible while navigating with arrow keys
  useEffect(() => {
    if (!dropdownOpen || !listRef.current) return;
    const activeEl = listRef.current.children[highlightedIndex] as
      | HTMLElement
      | undefined;
    if (activeEl) {
      activeEl.scrollIntoView({ block: 'nearest' });
    }
  }, [highlightedIndex, dropdownOpen]);

  // Close dropdown on outside click and restore input text to the chosen valid case
  useEffect(() => {
    if (!dropdownOpen) return;
    function handleOutsideClick(e: MouseEvent) {
      if (
        comboContainerRef.current &&
        !comboContainerRef.current.contains(e.target as Node)
      ) {
        setDropdownOpen(false);
        setInputText(selectedCaseNo);
      }
    }
    document.addEventListener('mousedown', handleOutsideClick);
    return () => document.removeEventListener('mousedown', handleOutsideClick);
  }, [dropdownOpen, selectedCaseNo]);

  // First CRM row matching the selected Case (trim spaces, ignore upper/lower case)
  const matchedRow = useMemo(() => {
    const trimmed = selectedCaseNo.trim();
    if (!trimmed) return null;
    const needle = trimmed.toLowerCase();
    for (const r of rows) {
      if (r.caseNo.trim().toLowerCase() === needle) {
        return r;
      }
    }
    return null;
  }, [rows, selectedCaseNo]);

  const handleChooseCase = (caseNo: string) => {
    onSelectCaseNo(caseNo);
    setInputText(caseNo);
    setDropdownOpen(false);
  };

  const handleClearChoice = () => {
    onSelectCaseNo('');
    setInputText('');
    setDropdownOpen(false);
    inputRef.current?.focus();
  };

  const handleKeyDown = (e: React.KeyboardEvent<HTMLInputElement>) => {
    if (isDisabled) return;

    if (e.key === 'ArrowDown') {
      e.preventDefault();
      if (!dropdownOpen) {
        setDropdownOpen(true);
        return;
      }
      if (filteredCases.length > 0) {
        setHighlightedIndex((prev) =>
          prev < filteredCases.length - 1 ? prev + 1 : 0
        );
      }
      return;
    }

    if (e.key === 'ArrowUp') {
      e.preventDefault();
      if (!dropdownOpen) {
        setDropdownOpen(true);
        return;
      }
      if (filteredCases.length > 0) {
        setHighlightedIndex((prev) =>
          prev > 0 ? prev - 1 : filteredCases.length - 1
        );
      }
      return;
    }

    if (e.key === 'Enter') {
      e.preventDefault();
      if (
        dropdownOpen &&
        filteredCases.length > 0 &&
        highlightedIndex >= 0 &&
        highlightedIndex < filteredCases.length
      ) {
        handleChooseCase(filteredCases[highlightedIndex]);
      }
      // Pressing Enter with no match does nothing
      return;
    }

    if (e.key === 'Escape') {
      if (dropdownOpen) {
        e.preventDefault();
        setDropdownOpen(false);
        setInputText(selectedCaseNo);
      }
    }
  };

  const fields = UI_TEXT.viewCase.fields;
  const isTranslationsUnavailable =
    translationsState.status === 'unavailable' ||
    translationsState.status === 'empty';
  const showEnglish =
    SETTINGS.TRANSLATION_SWITCH_ENABLED &&
    displayLanguage === 'english' &&
    !isTranslationsUnavailable;
  const useEnglishLookup = showEnglish && translationsState.status === 'ready';

  // Single seamless list of all 16 case rows in exact order
  const detailRows = useMemo<DetailRowItem[]>(() => {
    if (!matchedRow) return [];

    const resolveLongText = (rawVal: string) => {
      if (!useEnglishLookup) {
        return { value: rawVal, originalTitle: undefined };
      }
      const lookup = lookupEnglishTranslation(rawVal, translationsState.map);
      return {
        value: lookup.text,
        originalTitle:
          lookup.isTranslated && lookup.text.trim() !== rawVal.trim()
            ? rawVal
            : undefined,
      };
    };

    return [
      { label: fields.region, value: getRawField(matchedRow, 'account - Region') },
      { label: fields.country, value: getRawField(matchedRow, 'address - Country') },
      { label: fields.status, value: getRawField(matchedRow, 'Internal Status') },
      {
        label: fields.createdAt,
        value: getRawField(matchedRow, 'Created at'),
        mono: true,
      },
      {
        label: fields.closingDate,
        value: getRawField(matchedRow, 'case_closing_date_time'),
        mono: true,
      },
      { label: fields.owner, value: getRawField(matchedRow, 'owner - Full Name') },
      {
        label: fields.accountName,
        ...resolveLongText(getRawField(matchedRow, 'account - Account Name')),
      },
      {
        label: fields.settlementType,
        value: getRawField(matchedRow, 'settlements - Type'),
      },
      {
        label: fields.settlementValueEur,
        value: formatEur(matchedRow.settlementEur, 2),
      },
      { label: fields.category, value: matchedRow.categoryOfComplaint },
      { label: fields.product, value: matchedRow.product },
      { label: fields.segment, value: matchedRow.customerSegment },
      {
        label: fields.description,
        ...resolveLongText(getRawField(matchedRow, 'Description')),
        multiline: true,
      },
      {
        label: fields.searchComments,
        ...resolveLongText(getRawField(matchedRow, 'research_comments')),
        multiline: true,
      },
      {
        label: fields.agreedSolutions,
        ...resolveLongText(getRawField(matchedRow, 'Proposed / Agreed solution')),
        multiline: true,
      },
      {
        label: fields.resolutionActions,
        ...resolveLongText(
          getRawField(matchedRow, 'coatingsResolve - Resolution Action')
        ),
        multiline: true,
      },
    ];
  }, [matchedRow, fields, useEnglishLookup, translationsState.map]);

  return (
    <div className="space-y-6">
      {/* Searchable Combo Box Card (z-20 so solid white dropdown floats cleanly above details panel) */}
      <section className="glass-panel z-20 p-5">
        <div className="flex flex-wrap items-end justify-between gap-4">
          <div
            ref={comboContainerRef}
            className="relative flex flex-col gap-1.5 w-full sm:max-w-sm"
          >
            <label
              htmlFor="view-case-combobox"
              className="text-[11px] font-medium uppercase tracking-[0.04em] text-[#86868b] px-1"
            >
              {UI_TEXT.viewCase.inputLabel}
            </label>
            <div className="relative">
              <Search className="pointer-events-none absolute left-3 top-1/2 h-4 w-4 -translate-y-1/2 text-[#86868b]" />
              <input
                ref={inputRef}
                id="view-case-combobox"
                type="text"
                role="combobox"
                aria-expanded={dropdownOpen}
                aria-controls="view-case-listbox"
                aria-autocomplete="list"
                autoComplete="off"
                disabled={isDisabled}
                value={isDisabled ? '' : inputText}
                placeholder={
                  isDisabled
                    ? UI_TEXT.viewCase.loadingCases
                    : UI_TEXT.viewCase.inputPlaceholder
                }
                onClick={() => {
                  if (!isDisabled) setDropdownOpen(true);
                }}
                onFocus={() => {
                  if (!isDisabled) setDropdownOpen(true);
                }}
                onChange={(e) => {
                  setInputText(e.target.value);
                  if (!dropdownOpen) setDropdownOpen(true);
                }}
                onKeyDown={handleKeyDown}
                className="glass-input h-10 w-full pl-9 pr-14 text-[13px] font-mono-num placeholder:font-sans placeholder:text-[#86868b] disabled:opacity-60 disabled:cursor-not-allowed"
              />
              <div className="absolute right-2 top-1/2 -translate-y-1/2 flex items-center gap-1">
                {!isDisabled && (selectedCaseNo || inputText) && (
                  <button
                    type="button"
                    onClick={handleClearChoice}
                    aria-label={UI_TEXT.viewCase.clearCaseLabel}
                    className="flex h-6 w-6 items-center justify-center rounded-full text-[#86868b] hover:bg-black/[0.06] hover:text-[#1d1d1f] transition-colors"
                  >
                    <X className="h-3.5 w-3.5" />
                  </button>
                )}
                <button
                  type="button"
                  tabIndex={-1}
                  disabled={isDisabled}
                  aria-label={UI_TEXT.viewCase.inputLabel}
                  onClick={() => {
                    if (isDisabled) return;
                    setDropdownOpen((prev) => !prev);
                    inputRef.current?.focus();
                  }}
                  className="flex h-6 w-6 items-center justify-center rounded-full text-[#86868b] hover:text-[#1d1d1f] transition-colors disabled:opacity-50"
                >
                  <ChevronDown
                    className={`h-4 w-4 transition-transform duration-150 ${
                      dropdownOpen ? 'rotate-180 text-[#00227A]' : ''
                    }`}
                  />
                </button>
              </div>
            </div>

            {/* Plain solid white dropdown panel (NO backdrop-filter) */}
            {dropdownOpen && !isDisabled && (
              <div className="absolute left-0 top-[calc(100%+6px)] z-40 w-full rounded-[16px] bg-white border border-black/[0.1] shadow-[0_12px_32px_rgba(0,0,0,0.14)] overflow-hidden">
                {filteredCases.length === 0 ? (
                  <div className="px-4 py-3 text-[13px] text-[#86868b]">
                    {UI_TEXT.viewCase.noMatchingCase}
                  </div>
                ) : (
                  <ul
                    ref={listRef}
                    id="view-case-listbox"
                    role="listbox"
                    className="max-h-[288px] overflow-y-auto py-1"
                  >
                    {filteredCases.map((caseNo, idx) => {
                      const isHighlighted = idx === highlightedIndex;
                      const isSelected = caseNo === selectedCaseNo;
                      return (
                        <li
                          key={caseNo}
                          role="option"
                          aria-selected={isSelected}
                          onMouseEnter={() => setHighlightedIndex(idx)}
                          onMouseDown={(e) => {
                            e.preventDefault();
                            handleChooseCase(caseNo);
                          }}
                          className={`cursor-pointer px-3.5 py-2 text-[13px] font-mono-num transition-colors ${
                            isSelected
                              ? 'bg-[#00227A] text-white font-semibold'
                              : isHighlighted
                                ? 'bg-[#eef2fb] text-[#00227A] font-medium'
                                : 'text-[#1d1d1f] hover:bg-[#eef2fb]'
                          }`}
                        >
                          {caseNo}
                        </li>
                      );
                    })}
                  </ul>
                )}
              </div>
            )}
          </div>
        </div>
      </section>

      {/* Case Record Details Card — ONE continuous table inside ONE glass card */}
      <section className="glass-panel z-10 p-6">
        <div className="mb-4 flex flex-wrap items-center justify-between gap-3">
          <div className="flex items-baseline gap-2.5">
            <h2 className="text-[15px] font-semibold text-[#1d1d1f] tracking-[-0.01em]">
              {UI_TEXT.viewCase.title}
            </h2>
            {matchedRow && (
              <span className="text-[13px] font-semibold font-mono-num text-[#00227A]">
                {matchedRow.caseNo}
              </span>
            )}
          </div>

          {matchedRow && (
            <TranslationToggleButton
              value={displayLanguage}
              onChange={onDisplayLanguageChange}
              translationsState={translationsState}
            />
          )}
        </div>

        {!selectedCaseNo.trim() ? (
          <div className="glass-inset flex h-44 items-center justify-center px-4 text-[14px] text-[#86868b]">
            {UI_TEXT.viewCase.emptyPrompt}
          </div>
        ) : !matchedRow ? (
          <div className="glass-inset flex h-44 items-center justify-center px-4 text-[14px] text-[#86868b]">
            {UI_TEXT.app.noRecordFound}
          </div>
        ) : (
          <>
            <div className="glass-table-wrap overflow-x-auto">
              <table className="w-full border-collapse text-[13px]">
                <tbody className="divide-y divide-black/[0.06]">
                  {detailRows.map((item) => (
                    <tr
                      key={item.label}
                      className="hover:bg-white/40 transition-colors align-top"
                    >
                      <th
                        scope="row"
                        className="w-[150px] sm:w-[260px] px-4 py-3 text-left text-[11px] font-medium uppercase tracking-[0.04em] text-[#86868b] bg-white/30 whitespace-nowrap"
                      >
                        {item.label}
                      </th>
                      <td
                        className={`px-4 py-3 text-[#1d1d1f] break-words ${
                          item.mono ? 'font-mono-num' : ''
                        } ${
                          item.multiline
                            ? 'whitespace-pre-wrap leading-relaxed'
                            : ''
                        }`}
                        title={item.originalTitle}
                      >
                        {item.value || '—'}
                      </td>
                    </tr>
                  ))}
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
