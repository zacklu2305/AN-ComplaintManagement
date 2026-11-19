import { MONTH_LABELS, SETTINGS, UI_TEXT } from '../config';
import type {
  AdminCaseRecord,
  AgingBucket,
  ApiDataResponse,
  ApiPostResponse,
  ApiTranslationsResponse,
  ManualEntry,
  ProcessedDataset,
  ProcessedRow,
  TranslationsState,
} from '../types';

/**
 * Parse numbers that use a decimal comma (e.g. "192178,34" -> 192178.34).
 * Removes spaces, replaces "," with ".", then calls Number().
 * Empty or invalid values return 0. Never divides by 100.
 */
export function parseDecimalComma(value: string | number | null | undefined): number {
  if (value === null || value === undefined) return 0;
  const cleaned = String(value).replace(/\s+/g, '').replace(/,/g, '.');
  if (cleaned === '') return 0;
  const num = Number(cleaned);
  return Number.isFinite(num) ? num : 0;
}

/**
 * Parse "Created at" values such as "2024-01-01 17:23:21".
 * Returns local Date, year, and month (1..12), or null if unreadable.
 */
export function parseCreatedAt(
  raw: string | null | undefined
): { date: Date; year: number; month: number } | null {
  if (!raw) return null;
  const trimmed = String(raw).trim();
  if (!trimmed) return null;

  // ISO timestamp with explicit timezone (e.g. from Google Sheets Date serialization)
  const isoWithTz =
    /^\d{4}-\d{2}-\d{2}T\d{2}:\d{2}:\d{2}(?:\.\d+)?(?:Z|[+-]\d{2}:?\d{2})$/;
  if (isoWithTz.test(trimmed)) {
    const d = new Date(trimmed);
    if (!Number.isNaN(d.getTime()) && d.getFullYear() >= 1990 && d.getFullYear() <= 2100) {
      return { date: d, year: d.getFullYear(), month: d.getMonth() + 1 };
    }
  }

  // Standard CRM format: "2024-01-01 17:23:21" or "2024-01-01" or "2024/01/01 17:23"
  const match = trimmed.match(
    /^(\d{4})[-/](\d{1,2})[-/](\d{1,2})(?:[ T](\d{1,2}):(\d{2})(?::(\d{2}))?)?/
  );
  if (match) {
    const year = Number(match[1]);
    const month = Number(match[2]);
    const day = Number(match[3]);
    const hour = match[4] !== undefined ? Number(match[4]) : 0;
    const minute = match[5] !== undefined ? Number(match[5]) : 0;
    const second = match[6] !== undefined ? Number(match[6]) : 0;

    if (
      year >= 1990 &&
      year <= 2100 &&
      month >= 1 &&
      month <= 12 &&
      day >= 1 &&
      day <= 31 &&
      hour >= 0 &&
      hour <= 23 &&
      minute >= 0 &&
      minute <= 59 &&
      second >= 0 &&
      second <= 59
    ) {
      const date = new Date(year, month - 1, day, hour, minute, second, 0);
      if (
        date.getFullYear() === year &&
        date.getMonth() === month - 1 &&
        date.getDate() === day
      ) {
        return { date, year, month };
      }
    }
    return null;
  }

  // Fallback for other readable date strings (avoid bare numbers)
  if (!/^\d+$/.test(trimmed)) {
    const parsed = new Date(trimmed);
    if (
      !Number.isNaN(parsed.getTime()) &&
      parsed.getFullYear() >= 1990 &&
      parsed.getFullYear() <= 2100
    ) {
      return {
        date: parsed,
        year: parsed.getFullYear(),
        month: parsed.getMonth() + 1,
      };
    }
  }

  return null;
}

/**
 * Compute aging in days and bucket relative to today at 00:00 local time.
 * Closed cases belong to no bucket.
 * For not-closed cases ("Open", "Dismissed", etc.), a bucket exists ONLY when Aging >= 1.
 * Aging of 0 or less gets no bucket and is left out of Chart 3.
 */
export function computeAging(
  isClosed: boolean,
  createdAtDate: Date | null,
  todayMidnight: Date
): { agingDays: number | null; agingBucket: AgingBucket } {
  if (isClosed) {
    return { agingDays: null, agingBucket: '' };
  }
  if (!createdAtDate) {
    return { agingDays: null, agingBucket: '' };
  }

  const diffMs = todayMidnight.getTime() - createdAtDate.getTime();
  const days = Math.round(diffMs / 86_400_000);

  if (days < 1) {
    return { agingDays: days, agingBucket: '' };
  }

  let bucket: AgingBucket;
  if (days <= 10) {
    bucket = '1~10';
  } else if (days <= 20) {
    bucket = '11~20';
  } else if (days <= 30) {
    bucket = '21~30';
  } else if (days <= 60) {
    bucket = '31~60';
  } else {
    bucket = '60+';
  }

  return { agingDays: days, agingBucket: bucket };
}

function firstNonEmpty(current: string, incoming: string): string {
  return current.trim() ? current : incoming;
}

/**
 * Normalize blank display value consistently across charts and tables.
 */
export function displayOrBlank(value: string): string {
  const trimmed = value.trim();
  return trimmed === '' ? UI_TEXT.app.blankValue : trimmed;
}

/**
 * Read a CRM cell by exact header name from a ProcessedRow.
 */
export function getRawField(row: ProcessedRow, headerName: string): string {
  return (row.raw[headerName] ?? '').trim();
}

/**
 * Transform raw API payload into ProcessedDataset by header name (never column position).
 */
export function processDataset(payload: ApiDataResponse): ProcessedDataset {
  const rawHeaders = (payload.crm?.headers ?? []).map((h, idx) => {
    const str = h == null ? '' : String(h);
    return idx === 0 ? str.replace(/^\uFEFF/, '') : str;
  });
  const rawRows = payload.crm?.rows ?? [];
  const manualList: ManualEntry[] = (payload.manual ?? []).map((item) => ({
    case: item?.case == null ? '' : String(item.case).trim(),
    category: item?.category == null ? '' : String(item.category).trim(),
    product: item?.product == null ? '' : String(item.product).trim(),
    segment: item?.segment == null ? '' : String(item.segment).trim(),
  }));

  // First match wins in manual lookup
  const manualMap = new Map<string, ManualEntry>();
  const categorySet = new Set<string>();
  const customerSegmentSet = new Set<string>();

  for (const entry of manualList) {
    if (entry.case && !manualMap.has(entry.case)) {
      manualMap.set(entry.case, entry);
    }
    if (entry.category) categorySet.add(entry.category);
    if (entry.segment) customerSegmentSet.add(entry.segment);
  }

  const now = new Date();
  const todayMidnight = new Date(now.getFullYear(), now.getMonth(), now.getDate(), 0, 0, 0, 0);

  const processedRows: ProcessedRow[] = [];
  const adminCaseAccumulator = new Map<string, AdminCaseRecord>();
  const distinctCases = new Set<string>();
  const yearSet = new Set<number>();
  let skippedInvalidDateRows = 0;

  for (let rIdx = 0; rIdx < rawRows.length; rIdx++) {
    const rowArr = rawRows[rIdx] ?? [];
    const rawObj: Record<string, string> = {};

    for (let cIdx = 0; cIdx < rawHeaders.length; cIdx++) {
      const header = rawHeaders[cIdx];
      if (header !== '') {
        const cellVal = rowArr[cIdx];
        rawObj[header] = cellVal == null ? '' : String(cellVal);
      }
    }

    const caseNo = (rawObj['Case'] ?? '').trim();
    const region = (rawObj['account - Region'] ?? '').trim();
    const country = (rawObj['address - Country'] ?? '').trim();
    const ocfMarketSegment = (rawObj['account - OCF Market Segment level 1'] ?? '').trim();
    const caseType = (rawObj['Case Type'] ?? '').trim();
    const internalStatus = (rawObj['Internal Status'] ?? '').trim();
    const isClosed = internalStatus.toLowerCase() === 'closed';
    const createdAtRaw = (rawObj['Created at'] ?? '').trim();
    const settlementType = (rawObj['settlements - Type'] ?? '').trim();
    const settlementRaw = (rawObj['settlements - value_eur'] ?? '').trim();
    const settlementEur = parseDecimalComma(settlementRaw);

    const parsedDate = parseCreatedAt(createdAtRaw);
    const hasValidCreatedAt = parsedDate !== null;
    if (!hasValidCreatedAt) {
      skippedInvalidDateRows++;
    } else {
      yearSet.add(parsedDate.year);
    }

    const { agingDays, agingBucket } = computeAging(
      isClosed,
      parsedDate?.date ?? null,
      todayMidnight
    );

    const manualMatch = caseNo ? manualMap.get(caseNo) : undefined;
    const categoryOfComplaint = manualMatch?.category ?? '';
    const product = manualMatch?.product ?? '';
    const customerSegment = manualMatch?.segment ?? '';

    const processedRow: ProcessedRow = {
      rowIndex: rIdx,
      raw: rawObj,
      caseNo,
      region,
      country,
      ocfMarketSegment,
      caseType,
      internalStatus,
      isClosed,
      createdAtRaw,
      createdAtDate: parsedDate?.date ?? null,
      createdYear: parsedDate?.year ?? null,
      createdMonth: parsedDate?.month ?? null,
      hasValidCreatedAt,
      agingDays,
      agingBucket,
      settlementType,
      settlementEur,
      settlementRaw,
      categoryOfComplaint,
      product,
      customerSegment,
    };

    processedRows.push(processedRow);

    if (caseNo) {
      distinctCases.add(caseNo);
    }

    const caseKey = caseNo || `__row_${rIdx}`;
    const summary = (rawObj['Summary'] ?? rawObj['Subject'] ?? '').trim();
    const existing = adminCaseAccumulator.get(caseKey);

    if (!existing) {
      adminCaseAccumulator.set(caseKey, {
        caseNo: caseNo || UI_TEXT.app.blankValue,
        region,
        country,
        caseType,
        createdAtRaw,
        createdYear: parsedDate?.year ?? null,
        summary,
        categoryOfComplaint,
        product,
        customerSegment,
      });
    } else {
      existing.region = firstNonEmpty(existing.region, region);
      existing.country = firstNonEmpty(existing.country, country);
      existing.caseType = firstNonEmpty(existing.caseType, caseType);
      existing.summary = firstNonEmpty(existing.summary, summary);
    }
  }

  const allYears = Array.from(yearSet).sort((a, b) => b - a);
  const latestYear = allYears.length > 0 ? allYears[0] : null;

  const cases = Array.from(adminCaseAccumulator.values()).sort((a, b) =>
    b.createdAtRaw.localeCompare(a.createdAtRaw)
  );

  return {
    updatedAt: payload.updatedAt ? String(payload.updatedAt) : '—',
    headers: rawHeaders,
    rawRowCount: rawRows.length,
    rows: processedRows,
    cases,
    distinctCaseCount: distinctCases.size,
    skippedInvalidDateRows,
    manual: manualList,
    existingCategories: Array.from(categorySet).sort((a, b) => a.localeCompare(b)),
    existingCustomerSegments: Array.from(customerSegmentSet).sort((a, b) =>
      a.localeCompare(b)
    ),
    allYears,
    latestYear,
  };
}

// ============================================================================
// FORMATTING HELPERS
// ============================================================================

export function formatInteger(value: number): string {
  return Math.round(value).toLocaleString('en-US');
}

export function formatEur(value: number, decimals = 2): string {
  return value.toLocaleString('en-US', {
    minimumFractionDigits: decimals,
    maximumFractionDigits: decimals,
  });
}

export function formatPercent(value: number, decimals = 1): string {
  return `${value.toFixed(decimals)}%`;
}

export function formatMonthAxisLabel(
  year: number,
  month: number,
  includeYear: boolean
): string {
  const mLabel = MONTH_LABELS[month - 1] ?? String(month);
  return includeYear ? `${year} ${mLabel}` : mLabel;
}

export function formatTemplate(
  template: string,
  vars: Record<string, string | number>
): string {
  return template.replace(/\{(\w+)\}/g, (_, key) =>
    vars[key] !== undefined ? String(vars[key]) : ''
  );
}

// ============================================================================
// APPS SCRIPT & TRANSLATION API CALLS
// ============================================================================

export async function fetchDashboardData(): Promise<ProcessedDataset> {
  const url = `${SETTINGS.APPS_SCRIPT_URL}?action=data`;
  const response = await fetch(url, { method: 'GET' });
  if (!response.ok) {
    throw new Error(`Server responded with HTTP ${response.status}`);
  }
  const json = (await response.json()) as ApiDataResponse;
  if (!json || json.status === 'error') {
    throw new Error(json?.message || 'The Apps Script returned an error status.');
  }
  return processDataset(json);
}

export async function postAppsScript(
  payload: Record<string, unknown>
): Promise<ApiPostResponse> {
  const response = await fetch(SETTINGS.APPS_SCRIPT_URL, {
    method: 'POST',
    headers: {
      'Content-Type': 'text/plain;charset=utf-8',
    },
    body: JSON.stringify(payload),
  });
  if (!response.ok) {
    throw new Error(`Server responded with HTTP ${response.status}`);
  }
  const json = (await response.json()) as ApiPostResponse;
  if (!json || json.status === 'error') {
    throw new Error(json?.message || 'Action failed on the server.');
  }
  return json;
}

/**
 * Auth-aware Apps Script POST helper (keeps exact text/plain;charset=utf-8 JSON style).
 * Returns parsed JSON response so callers can inspect status ("success" | "error") and code ("AUTH").
 * Throws a user-friendly message on network failure or invalid JSON.
 */
export async function postAdminAction(
  payload: Record<string, unknown>
): Promise<ApiPostResponse> {
  let response: Response;
  try {
    response = await fetch(SETTINGS.APPS_SCRIPT_URL, {
      method: 'POST',
      headers: {
        'Content-Type': 'text/plain;charset=utf-8',
      },
      body: JSON.stringify(payload),
    });
  } catch {
    throw new Error(UI_TEXT.adminLogin.serverUnreachable);
  }

  if (!response.ok) {
    throw new Error(UI_TEXT.adminLogin.serverUnreachable);
  }

  let json: unknown;
  try {
    json = await response.json();
  } catch {
    throw new Error(UI_TEXT.adminLogin.serverUnreachable);
  }

  if (!json || typeof json !== 'object') {
    throw new Error(UI_TEXT.adminLogin.serverUnreachable);
  }

  return json as ApiPostResponse;
}

/**
 * Fetch saved English translations from Apps Script (?action=translations).
 * Never throws; returns a safe TranslationsState ("ready", "empty", or "unavailable").
 */
export async function fetchTranslations(): Promise<TranslationsState> {
  const url = `${SETTINGS.APPS_SCRIPT_URL}?action=translations`;
  try {
    const response = await fetch(url, { method: 'GET' });
    if (!response.ok) {
      return { status: 'unavailable', map: new Map() };
    }
    const json = (await response.json()) as ApiTranslationsResponse;
    if (!json || json.status !== 'success' || !Array.isArray(json.items)) {
      return { status: 'unavailable', map: new Map() };
    }

    const map = new Map<string, string>();
    for (const item of json.items) {
      if (!item || typeof item !== 'object') continue;
      const orig = typeof item.o === 'string' ? item.o.trim() : '';
      const eng = typeof item.e === 'string' ? item.e : '';
      if (orig && eng.trim()) {
        map.set(orig, eng);
      }
    }

    return {
      status: map.size > 0 ? 'ready' : 'empty',
      map,
    };
  } catch {
    return { status: 'unavailable', map: new Map() };
  }
}

/**
 * Exact trimmed lookup in the in-memory translations map.
 * Never mutates original text and never returns an empty string for a missing translation.
 */
export function lookupEnglishTranslation(
  originalText: string,
  translationsMap: ReadonlyMap<string, string>
): { text: string; isTranslated: boolean } {
  const trimmed = originalText.trim();
  if (!trimmed) {
    return { text: originalText, isTranslated: false };
  }
  const found = translationsMap.get(trimmed);
  if (found !== undefined && found.trim() !== '') {
    return { text: found, isTranslated: true };
  }
  return { text: originalText, isTranslated: false };
}
