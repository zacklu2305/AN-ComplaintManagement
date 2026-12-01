import type PptxGenJS from 'pptxgenjs';
import { AGING_BUCKETS, MONTH_LABELS, UI_TEXT } from '../config';
import type { ProcessedRow } from '../types';
import type { ExportDashboardPptxParams } from './pptxExport';

// ============================================================================
// SUMMARY SLIDE SWITCHES
// ============================================================================
export const SUMMARY_SLIDE_ENABLED = true;
export const SUMMARY_SLIDE_POSITION = 2;
export const SUMMARY_SHOW_CASE_CLOSED = false;
export const SUMMARY_SHOW_LOGO = true;
export const SUMMARY_SIMPLE_STYLE = false;
export const REPORT_CHART_CLEAN = true;
export const REPORT_AGES_SHOW_COUNT = true;

// ============================================================================
// CONSTANTS & COLORS (chart palette & exact layout specs, inches, 16:9 wide)
// ============================================================================
const TITLE_COLOR = '000394';
const NORTH_ASIA_COLOR = '005192';
const SOUTH_ASIA_COLOR = 'E0457A';
const ROW_LABEL_FILL = '008BC5';
const VALUE_CARD_FILL = 'EAF1F8';
const CARD_BORDER_COLOR = 'E3E8EF';
const FOOTER_LINE_COLOR = 'C9CED6';
const FOOTER_DATE_COLOR = 'E60000';
const LOGO_FALLBACK_COLOR = '00227A';
const NO_DATA_TEXT = 'No data for the current selection';
const CASE_CLOSED_LABEL = 'Case Closed';
const AKZONOBEL_LOGO_URL =
  'https://res.cloudinary.com/dorqvdstv/image/upload/v1785116299/AN_Logo_Color_xzz9l2.png';

// Factory function: pptxgenjs@4.0.1 mutates shadow objects in-place during write()
// (multiplying blur/offset by 12700, angle by 60000, opacity by 100000), so every
// shape MUST receive a fresh object literal to prevent exponential EMU overflow.
function createCardShadow() {
  return {
    type: 'outer' as const,
    color: '000000',
    blur: 6,
    offset: 2,
    angle: 90,
    opacity: 0.08,
  };
}

interface ClonedChartDef {
  type: PptxGenJS.CHART_NAME;
  data: { name: string; labels: string[]; values: number[] }[];
  opts: Record<string, unknown>;
}

interface InternalSlideLike {
  _slideNum?: number;
  _name?: string;
  _rId?: number;
  _slideId?: number;
  _relsChart?: {
    type: PptxGenJS.CHART_NAME;
    data: { name: string; labels: unknown[]; values: number[] }[];
    opts: Record<string, unknown>;
    Target?: string;
  }[];
  _slideObjects?: unknown[];
}

interface InternalPptxLike {
  _slides?: InternalSlideLike[];
}

export interface SummaryPeriodInfo {
  periodText: string;
  isRuleA: boolean;
  isTwoPeriod: boolean;
  twoPeriods?: [
    { year: number; label: string },
    { year: number; label: string },
  ];
}

export interface SummarySlideInsertResult {
  inserted: boolean;
  slideNumber?: number;
  settledClaimChartTarget?: string;
  warning?: string;
}

export interface SummarySlideSourceOptions {
  chart1Slide?: unknown;
  chart2Slide?: unknown;
  chart3Slide?: unknown;
  insertAtEnd?: boolean;
  targetPosition?: number;
}

// ============================================================================
// PERIOD & TITLE HELPERS
// ============================================================================
function isConsecutiveMonths(months: number[]): boolean {
  for (let i = 1; i < months.length; i++) {
    if (months[i] !== months[i - 1] + 1) return false;
  }
  return true;
}

function formatMonthsText(months: number[]): string {
  if (months.length === 0 || months.length === 12) {
    return `${MONTH_LABELS[0]} to ${MONTH_LABELS[11]}`;
  }
  if (months.length === 1) {
    return MONTH_LABELS[months[0] - 1] ?? String(months[0]);
  }
  if (isConsecutiveMonths(months)) {
    const first = MONTH_LABELS[months[0] - 1] ?? String(months[0]);
    const last =
      MONTH_LABELS[months[months.length - 1] - 1] ??
      String(months[months.length - 1]);
    return `${first} to ${last}`;
  }
  return months.map((m) => MONTH_LABELS[m - 1] ?? String(m)).join(', ');
}

function formatSingleYearPeriod(
  year: number,
  months: number[],
  exportYear: number,
  exportMonth: number
): { text: string; isRuleA: boolean } {
  const isAll12 = months.length === 0 || months.length === 12;
  const isJanToExportMonth =
    months.length === exportMonth &&
    months[0] === 1 &&
    months[months.length - 1] === exportMonth &&
    isConsecutiveMonths(months);

  if (year === exportYear && (isAll12 || isJanToExportMonth)) {
    const expMonthShort = MONTH_LABELS[exportMonth - 1] ?? String(exportMonth);
    return { text: `YTD ${expMonthShort} ${year}`, isRuleA: true };
  }

  return { text: `${formatMonthsText(months)} ${year}`, isRuleA: false };
}

export function buildSummaryPeriodInfo(
  slicersYears: string[],
  slicersMonths: string[],
  availableYears?: number[],
  exportDate: Date = new Date()
): SummaryPeriodInfo {
  const exportYear = exportDate.getFullYear();
  const exportMonth = exportDate.getMonth() + 1;

  // Resolve selected months (sorted 1..12; empty slicer means all 12 months)
  const parsedMonths = Array.from(
    new Set(
      slicersMonths
        .map(Number)
        .filter((m) => Number.isInteger(m) && m >= 1 && m <= 12)
    )
  ).sort((a, b) => a - b);
  const effectiveMonths =
    parsedMonths.length > 0
      ? parsedMonths
      : [1, 2, 3, 4, 5, 6, 7, 8, 9, 10, 11, 12];
  const all12Selected = effectiveMonths.length === 12;

  // Resolve selected years (empty slicer means all available years)
  let selectedYears = Array.from(
    new Set(
      slicersYears
        .map(Number)
        .filter((y) => Number.isInteger(y) && y >= 1990 && y <= 2100)
    )
  );
  if (selectedYears.length === 0 && availableYears && availableYears.length > 0) {
    selectedYears = Array.from(
      new Set(
        availableYears.filter(
          (y) => Number.isInteger(y) && y >= 1990 && y <= 2100
        )
      )
    );
  }
  if (selectedYears.length === 0) {
    selectedYears = [exportYear];
  }

  // Rule a / b: 1 year selected
  if (selectedYears.length === 1) {
    const single = formatSingleYearPeriod(
      selectedYears[0],
      effectiveMonths,
      exportYear,
      exportMonth
    );
    return {
      periodText: single.text,
      isRuleA: single.isRuleA,
      isTwoPeriod: false,
    };
  }

  // Rule c: Exactly 2 years selected (newest year first)
  if (selectedYears.length === 2) {
    const [newest, older] = [...selectedYears].sort((a, b) => b - a);
    const p1 = formatSingleYearPeriod(
      newest,
      effectiveMonths,
      exportYear,
      exportMonth
    );
    const p2 = formatSingleYearPeriod(
      older,
      effectiveMonths,
      exportYear,
      exportMonth
    );
    return {
      periodText: `${p1.text} vs ${p2.text}`,
      isRuleA: false,
      isTwoPeriod: true,
      twoPeriods: [
        { year: newest, label: p1.text },
        { year: older, label: p2.text },
      ],
    };
  }

  // Rule d: 3 or more years selected
  const sortedAsc = [...selectedYears].sort((a, b) => a - b);
  const firstYear = sortedAsc[0];
  const lastYear = sortedAsc[sortedAsc.length - 1];
  const rangeText = `${firstYear} to ${lastYear}`;
  const periodText = all12Selected
    ? rangeText
    : `${rangeText} (${formatMonthsText(effectiveMonths)})`;

  return {
    periodText,
    isRuleA: false,
    isTwoPeriod: false,
  };
}

function formatSummaryChartTitle(onScreenTitle: string, isRuleA: boolean): string {
  if (isRuleA) return onScreenTitle;
  return onScreenTitle
    .replace(/\bYTD\b/g, '')
    .replace(/\s{2,}/g, ' ')
    .replace(/\s+\(/g, ' (')
    .trim();
}

function formatIssuedDate(updatedAt?: string): string {
  let d: Date | null = null;
  if (updatedAt && updatedAt.trim() !== '' && updatedAt.trim() !== '—') {
    const parsed = new Date(updatedAt.trim());
    if (!Number.isNaN(parsed.getTime())) {
      d = parsed;
    }
  }
  if (!d) {
    d = new Date();
  }
  const dd = String(d.getDate()).padStart(2, '0');
  const mon = MONTH_LABELS[d.getMonth()] ?? '';
  const yyyy = d.getFullYear();
  return `Data issued on ${dd} ${mon} ${yyyy}`;
}

function formatWholeNumber(value: number): string {
  return Math.round(value).toLocaleString('en-US');
}

function computeTitleFontSize(text: string): number {
  const len = text.length;
  if (len > 82) return 18;
  if (len > 72) return 20;
  if (len > 62) return 22;
  if (len > 54) return 24;
  return 26;
}

function computeSinglePeriodValueFontSize(text: string): number {
  const len = text.length;
  if (len >= 9) return 18;
  if (len >= 7) return 22;
  return 26;
}

function computeTwoPeriodValueFontSize(text: string): number {
  const len = text.length;
  if (len >= 8) return 11;
  if (len >= 6) return 12;
  if (len >= 5) return 14;
  return 16;
}

// ============================================================================
// KPI MATRIX COMPUTATION (from existing filtered row sets — never copies chart logic)
// ============================================================================
interface RegionKpiValues {
  totalComplaints: number;
  totalOpen: number;
  settledEur: number;
}

function computeRegionKpiFromRows(
  charts12Rows: ProcessedRow[],
  chart3Rows: ProcessedRow[],
  region: 'North Asia' | 'South Asia',
  yearFilter: number | null
): RegionKpiValues {
  // 1. Total Complaint Cases: distinct cases per Region using exact Chart 1 filtered rows
  const complaintCases = new Set<string>();
  let settledEur = 0;

  for (const r of charts12Rows) {
    if (yearFilter !== null && r.createdYear !== yearFilter) continue;
    if (r.region.trim() !== region) continue;

    if (r.createdYear !== null && r.createdMonth !== null) {
      complaintCases.add(r.caseNo || `__row_${r.rowIndex}`);
      const trimmedType = r.settlementType.trim();
      if (!(trimmedType === '' && r.settlementEur === 0)) {
        settledEur += r.settlementEur;
      }
    }
  }

  // 2. Total Open Cases: sum of distinct cases in open buckets (1~10..60+) per Region
  //    from the exact Chart 3 filtered rows (Dismissed counts as open, Case Closed excluded)
  const openBucketSets = new Map<string, Set<string>>();
  for (const b of AGING_BUCKETS) {
    openBucketSets.set(b, new Set<string>());
  }

  for (const r of chart3Rows) {
    if (yearFilter !== null && r.createdYear !== yearFilter) continue;
    if (r.region.trim() !== region) continue;
    if (r.isClosed || !r.agingBucket) continue;
    const bucketSet = openBucketSets.get(r.agingBucket);
    if (bucketSet) {
      bucketSet.add(r.caseNo || `__row_${r.rowIndex}`);
    }
  }

  let totalOpen = 0;
  for (const s of openBucketSets.values()) {
    totalOpen += s.size;
  }

  return {
    totalComplaints: complaintCases.size,
    totalOpen,
    settledEur,
  };
}

function fallbackSinglePeriodKpiFromCharts(
  params: ExportDashboardPptxParams,
  region: 'North Asia' | 'South Asia'
): RegionKpiValues {
  // Fallback only if charts12Rows/chart3Rows were omitted by a caller (e.g., direct unit tests)
  const isFinishes = params.segmentKey === 'Finishes';
  if (!isFinishes) {
    return { totalComplaints: 0, totalOpen: 0, settledEur: 0 };
  }

  let totalComplaints = 0;
  for (const row of params.chart1.data) {
    totalComplaints += Number(row[region] ?? 0);
  }

  let totalOpen = 0;
  const openSet = new Set<string>(AGING_BUCKETS);
  params.chart3.data.forEach((row, idx) => {
    const label = String(row.label ?? '');
    if (openSet.has(label)) {
      totalOpen += params.chart3.countArraysBySeries[region]?.[idx] ?? 0;
    }
  });

  let settledEur = 0;
  if (params.chart2FinishesExcel) {
    for (const entry of params.chart2FinishesExcel.entries) {
      if (entry.groupName !== region) continue;
      for (const val of entry.byType.values()) {
        settledEur += val;
      }
    }
  }

  return { totalComplaints, totalOpen, settledEur };
}

// ============================================================================
// CHART WRAPPER: clones an existing slide's already-built chart at a new rect
// ============================================================================
function extractExistingChartDef(
  slide: InternalSlideLike | undefined
): ClonedChartDef | null {
  const rel = slide?._relsChart?.[0];
  if (!rel || !Array.isArray(rel.data) || rel.data.length === 0) {
    return null;
  }
  const clonedData = rel.data.map((ser) => {
    const rawLabels = ser.labels;
    const flatLabels = (
      Array.isArray(rawLabels?.[0])
        ? (rawLabels[0] as unknown[])
        : (rawLabels ?? [])
    ).map((lbl) => (lbl === null || lbl === undefined ? '' : String(lbl)));
    return {
      name: ser.name === null || ser.name === undefined ? '' : String(ser.name),
      labels: flatLabels,
      values: (ser.values ?? []).map((v) => {
        const n = Number(v);
        return Number.isFinite(n) ? n : 0;
      }),
    };
  });
  return {
    type: rel.type,
    data: clonedData,
    opts: { ...(rel.opts ?? {}) },
  };
}

function filterOutCaseClosedFromChart3(chartDef: ClonedChartDef): ClonedChartDef | null {
  const firstLabels = chartDef.data[0]?.labels ?? [];
  const keptIndices: number[] = [];
  for (let i = 0; i < firstLabels.length; i++) {
    if (firstLabels[i] !== CASE_CLOSED_LABEL) {
      keptIndices.push(i);
    }
  }
  if (keptIndices.length === 0) {
    return null;
  }
  const filteredData = chartDef.data.map((ser) => ({
    name: ser.name,
    labels: keptIndices.map((idx) => ser.labels[idx] ?? ''),
    values: keptIndices.map((idx) => ser.values[idx] ?? 0),
  }));
  return {
    ...chartDef,
    data: filteredData,
  };
}

function applyReportCleanStyle(chartDef: ClonedChartDef): ClonedChartDef {
  return {
    ...chartDef,
    opts: {
      ...chartDef.opts,
      // Remove all horizontal and vertical gridlines
      valGridLine: { style: 'none' },
      catGridLine: { style: 'none' },
      // Hide value axis completely (no numbers, no line, no ticks, no title)
      valAxisHidden: true,
      valAxisLineShow: false,
      valAxisMajorTickMark: 'none',
      valAxisMinorTickMark: 'none',
      showValAxisTitle: false,
      // Keep category axis labels and baseline line intact
      catAxisLineShow: true,
    },
  };
}

function applyReportAgesCountLabels(
  chartDef: ClonedChartDef,
  params: ExportDashboardPptxParams
): ClonedChartDef {
  const isPercentStacked = chartDef.opts.barGrouping === 'percentStacked';
  if (!isPercentStacked) {
    // Non-percent-stacked Ages chart (e.g. Wood Adhesives) already uses raw counts;
    // keep white bold count labels with 0 hidden.
    return {
      ...chartDef,
      opts: {
        ...chartDef.opts,
        dataLabelColor: 'FFFFFF',
        dataLabelFontBold: true,
        dataLabelFormatCode: '#,##0;-#,##0;""',
      },
    };
  }

  // Build label -> source index lookup from params.chart3.data so filtered buckets
  // (e.g. Case Closed hidden when SUMMARY_SHOW_CASE_CLOSED is false) align exactly.
  const indexByBucket = new Map<string, number>();
  params.chart3.data.forEach((row, idx) => {
    indexByBucket.set(String(row.label ?? ''), idx);
  });

  const countData = chartDef.data.map((ser) => {
    const rawCounts = params.chart3.countArraysBySeries[ser.name];
    if (!Array.isArray(rawCounts)) {
      throw new Error(`raw counts unavailable for series "${ser.name}"`);
    }
    const values = ser.labels.map((bucketLabel) => {
      const srcIdx = indexByBucket.get(bucketLabel);
      if (srcIdx === undefined || srcIdx >= rawCounts.length) {
        throw new Error(`raw count missing for bucket "${bucketLabel}"`);
      }
      const n = Number(rawCounts[srcIdx]);
      if (!Number.isFinite(n)) {
        throw new Error(`invalid raw count for bucket "${bucketLabel}"`);
      }
      return Math.round(n);
    });
    return {
      name: ser.name,
      labels: [...ser.labels],
      values,
    };
  });

  return {
    ...chartDef,
    data: countData,
    opts: {
      ...chartDef.opts,
      barGrouping: 'percentStacked',
      showValue: true,
      dataLabelPosition: 'ctr',
      dataLabelColor: 'FFFFFF',
      dataLabelFontBold: true,
      dataLabelFormatCode: '#,##0;-#,##0;""',
    },
  };
}

function addWrappedExistingChart(
  targetSlide: PptxGenJS.Slide,
  chartDef: ClonedChartDef | null,
  rect: { x: number; y: number; w: number; h: number }
): string | undefined {
  if (!chartDef || chartDef.data.length === 0) {
    targetSlide.addText(NO_DATA_TEXT, {
      ...rect,
      fontFace: 'Arial',
      fontSize: 12,
      color: '6E6E73',
      align: 'center',
      valign: 'middle',
    });
    return undefined;
  }

  // Strip only pptxgenjs internal tracking keys; keep every chart option identical,
  // changing ONLY x, y, w, h for the summary card placement.
  const { _type: _ignoredType, objectName: _ignoredName, ...cleanOpts } =
    chartDef.opts;
  const wrappedOpts: PptxGenJS.IChartOpts = {
    ...(cleanOpts as PptxGenJS.IChartOpts),
    x: rect.x,
    y: rect.y,
    w: rect.w,
    h: rect.h,
  };

  targetSlide.addChart(chartDef.type, chartDef.data, wrappedOpts);

  const internalSlide = targetSlide as unknown as InternalSlideLike;
  const addedRel =
    internalSlide._relsChart?.[internalSlide._relsChart.length - 1];
  return addedRel?.Target;
}

function addStyledSummaryChartWithFallback(
  targetSlide: PptxGenJS.Slide,
  baseDef: ClonedChartDef | null,
  rect: { x: number; y: number; w: number; h: number },
  chartDisplayName: string,
  styleTransform: (def: ClonedChartDef) => ClonedChartDef,
  warnings: string[]
): string | undefined {
  if (!baseDef || baseDef.data.length === 0) {
    return addWrappedExistingChart(targetSlide, baseDef, rect);
  }
  const internalSlide = targetSlide as unknown as InternalSlideLike;
  const relsLenBefore = internalSlide._relsChart?.length ?? 0;
  const objsLenBefore = internalSlide._slideObjects?.length ?? 0;
  try {
    const styledDef = styleTransform(baseDef);
    return addWrappedExistingChart(targetSlide, styledDef, rect);
  } catch (err) {
    if (Array.isArray(internalSlide._relsChart)) {
      internalSlide._relsChart.length = relsLenBefore;
    }
    if (Array.isArray(internalSlide._slideObjects)) {
      internalSlide._slideObjects.length = objsLenBefore;
    }
    const reason =
      err instanceof Error && err.message.trim()
        ? err.message.trim()
        : 'styling error';
    warnings.push(`Chart style skipped: ${chartDisplayName}, ${reason}`);
    return addWrappedExistingChart(targetSlide, baseDef, rect);
  }
}

// ============================================================================
// LOGO LOADER (aspect ratio preserved via PNG IHDR, graceful fallback)
// ============================================================================
function uint8ArrayToBase64(bytes: Uint8Array): string {
  if (typeof Buffer !== 'undefined') {
    return Buffer.from(bytes).toString('base64');
  }
  let binary = '';
  const chunkSize = 0x8000;
  for (let i = 0; i < bytes.length; i += chunkSize) {
    const chunk = bytes.subarray(i, i + chunkSize);
    binary += String.fromCharCode(...chunk);
  }
  return btoa(binary);
}

function readImageDimensions(
  bytes: Uint8Array,
  mimeType: string
): { width: number; height: number } | null {
  // PNG IHDR header: signature (8 bytes) + length (4) + "IHDR" (4) + width (4) + height (4)
  if (
    bytes.length >= 24 &&
    bytes[0] === 0x89 &&
    bytes[1] === 0x50 &&
    bytes[2] === 0x4e &&
    bytes[3] === 0x47
  ) {
    const dv = new DataView(bytes.buffer, bytes.byteOffset, bytes.byteLength);
    const width = dv.getUint32(16, false);
    const height = dv.getUint32(20, false);
    if (width > 0 && height > 0) {
      return { width, height };
    }
  }
  // JPEG SOF0/SOF2 fallback if needed
  if (mimeType.includes('jpeg') || mimeType.includes('jpg')) {
    let offset = 2;
    while (offset + 9 < bytes.length) {
      if (bytes[offset] !== 0xff) break;
      const marker = bytes[offset + 1];
      const len = (bytes[offset + 2] << 8) | bytes[offset + 3];
      if (marker === 0xc0 || marker === 0xc2) {
        const height = (bytes[offset + 5] << 8) | bytes[offset + 6];
        const width = (bytes[offset + 7] << 8) | bytes[offset + 8];
        if (width > 0 && height > 0) return { width, height };
        break;
      }
      offset += 2 + len;
    }
  }
  return null;
}

async function fetchLogoForFooter(): Promise<{
  dataUri: string;
  aspectRatio: number;
} | null> {
  try {
    const controller =
      typeof AbortController !== 'undefined' ? new AbortController() : null;
    const timer = controller
      ? setTimeout(() => controller.abort(), 5000)
      : null;
    try {
      const resp = await fetch(AKZONOBEL_LOGO_URL, {
        mode: 'cors',
        signal: controller?.signal,
      });
      if (!resp.ok) return null;
      const arr = new Uint8Array(await resp.arrayBuffer());
      // Strict PNG signature check (89 50 4E 47 0D 0A 1A 0A) so PowerPoint never receives non-PNG bytes
      if (
        arr.length < 24 ||
        arr[0] !== 0x89 ||
        arr[1] !== 0x50 ||
        arr[2] !== 0x4e ||
        arr[3] !== 0x47 ||
        arr[4] !== 0x0d ||
        arr[5] !== 0x0a ||
        arr[6] !== 0x1a ||
        arr[7] !== 0x0a
      ) {
        return null;
      }
      const dims = readImageDimensions(arr, 'image/png');
      if (!dims || dims.width <= 0 || dims.height <= 0) {
        return null;
      }
      const aspectRatio = dims.width / dims.height;
      return {
        dataUri: `data:image/png;base64,${uint8ArrayToBase64(arr)}`,
        aspectRatio,
      };
    } finally {
      if (timer) clearTimeout(timer);
    }
  } catch {
    return null;
  }
}

// ============================================================================
// SLIDE ORDERING & ROLLBACK HELPERS
// ============================================================================
function normalizeSlideNumbers(slides: InternalSlideLike[]): void {
  slides.forEach((sl, idx) => {
    sl._slideNum = idx + 1;
    sl._name = `Slide ${idx + 1}`;
    sl._rId = idx + 2;
    sl._slideId = idx + 256;
  });
}

export function removeSummarySlideAtPosition(
  pptx: PptxGenJS,
  slideNumber: number
): void {
  const internalPptx = pptx as unknown as InternalPptxLike;
  const slides = internalPptx._slides;
  if (!Array.isArray(slides)) return;
  const idx = slideNumber - 1;
  if (idx >= 0 && idx < slides.length) {
    slides.splice(idx, 1);
    normalizeSlideNumbers(slides);
  }
}

// ============================================================================
// MAIN ENTRY POINT: build & insert the summary slide (atomic — rollback on error)
// ============================================================================
export async function insertSummarySlideIfEnabled(
  pptx: PptxGenJS,
  params: ExportDashboardPptxParams,
  sourceOptions?: SummarySlideSourceOptions
): Promise<SummarySlideInsertResult> {
  if (!SUMMARY_SLIDE_ENABLED) {
    return { inserted: false };
  }

  const internalPptx = pptx as unknown as InternalPptxLike;
  const slidesBefore = internalPptx._slides;
  const hasExplicitSources = Boolean(
    sourceOptions?.chart1Slide ||
      sourceOptions?.chart2Slide ||
      sourceOptions?.chart3Slide
  );
  if (!Array.isArray(slidesBefore)) {
    return {
      inserted: false,
      warning: 'Summary slide skipped: presentation slide list unavailable.',
    };
  }
  if (!hasExplicitSources && slidesBefore.length < 4) {
    return {
      inserted: false,
      warning: 'Summary slide skipped: base slides unavailable.',
    };
  }

  // Snapshot existing chart slides (either passed from scratch collector or existing pptx slides)
  const origChart1Slide = (sourceOptions?.chart1Slide ??
    slidesBefore[1]) as InternalSlideLike | undefined;
  const origChart2Slide = (sourceOptions?.chart2Slide ??
    slidesBefore[2]) as InternalSlideLike | undefined;
  const origChart3Slide = (sourceOptions?.chart3Slide ??
    slidesBefore[3]) as InternalSlideLike | undefined;
  const originalSlideCount = slidesBefore.length;
  let addedSlideRef: InternalSlideLike | null = null;

  try {
    const isFinishes = params.segmentKey === 'Finishes';
    const segmentFullName = isFinishes ? 'Wood Finishes' : 'Wood Adhesives';

    // Determine available years if Year slicer is "All" (empty)
    let availableYears = params.availableYears;
    if ((!availableYears || availableYears.length === 0) && params.charts12Rows) {
      const ySet = new Set<number>();
      for (const r of params.charts12Rows) {
        if (r.createdYear !== null) ySet.add(r.createdYear);
      }
      availableYears = Array.from(ySet);
    }

    const periodInfo = buildSummaryPeriodInfo(
      params.slicers.years,
      params.slicers.months,
      availableYears
    );

    const slideTitleText = `${segmentFullName} - Complaint & Claim in CRM ${periodInfo.periodText} Asia`;
    const chart1Title = formatSummaryChartTitle(
      UI_TEXT.charts.complaintsYtdTitle,
      periodInfo.isRuleA
    );
    const chart3Title = formatSummaryChartTitle(
      UI_TEXT.charts.agingOpenCasesTitle,
      periodInfo.isRuleA
    );
    const chart2Title = formatSummaryChartTitle(
      UI_TEXT.charts.settledClaimFinishesTitle,
      periodInfo.isRuleA
    );

    // Clone the 3 existing charts before adding the slide
    const chart1Def = extractExistingChartDef(origChart1Slide);
    const chart2Def = extractExistingChartDef(origChart2Slide);
    const rawChart3Def = extractExistingChartDef(origChart3Slide);
    const chart3Def =
      rawChart3Def && !SUMMARY_SHOW_CASE_CLOSED
        ? filterOutCaseClosedFromChart3(rawChart3Def)
        : rawChart3Def;

    // Pre-fetch logo (never throws; returns null on failure -> fallback text)
    const logoAsset = SUMMARY_SHOW_LOGO ? await fetchLogoForFooter() : null;

    // Region slicer check: if Region slicer is active on Finishes, unselected region shows "-"
    const isRegionSelected = (reg: 'North Asia' | 'South Asia'): boolean => {
      if (!isFinishes || params.slicers.regions.length === 0) return true;
      return params.slicers.regions.includes(reg);
    };

    const getRegionKpi = (
      reg: 'North Asia' | 'South Asia',
      yearFilter: number | null
    ): RegionKpiValues => {
      if (params.charts12Rows && params.chart3Rows) {
        return computeRegionKpiFromRows(
          params.charts12Rows,
          params.chart3Rows,
          reg,
          yearFilter
        );
      }
      return fallbackSinglePeriodKpiFromCharts(params, reg);
    };

    // Create the summary slide
    const slide = pptx.addSlide();
    addedSlideRef = slide as unknown as InternalSlideLike;
    slide.background = { color: 'FFFFFF' };

    const shrinkOpt = SUMMARY_SIMPLE_STYLE
      ? {}
      : ({ fit: 'shrink' as const } as const);

    // ------------------------------------------------------------------------
    // 1. SLIDE TITLE
    // ------------------------------------------------------------------------
    slide.addText(slideTitleText, {
      x: 0.18,
      y: 0.04,
      w: 12.97,
      h: 0.46,
      fontFace: 'Arial',
      fontSize: computeTitleFontSize(slideTitleText),
      bold: true,
      color: TITLE_COLOR,
      valign: 'middle',
      align: 'left',
      margin: 0,
      ...shrinkOpt,
    });

    // ------------------------------------------------------------------------
    // 2. KPI MATRIX (top-left x: 0.18..4.18, y: 0.54..3.26)
    // ------------------------------------------------------------------------
    const rowLabels = [
      'Total Complaint Cases',
      'Total Open Cases',
      'Settled Claims Value (EUR)',
    ] as const;

    const formatKpiRowValues = (
      kpi: RegionKpiValues,
      selected: boolean
    ): [string, string, string] => {
      if (!selected) return ['-', '-', '-'];
      return [
        formatWholeNumber(kpi.totalComplaints),
        formatWholeNumber(kpi.totalOpen),
        formatWholeNumber(kpi.settledEur),
      ];
    };

    if (periodInfo.isTwoPeriod && periodInfo.twoPeriods) {
      // Two-period layout (title rule c): 4 narrow columns, newest period first
      const [p1, p2] = periodInfo.twoPeriods;
      const p1NA = formatKpiRowValues(
        getRegionKpi('North Asia', p1.year),
        isRegionSelected('North Asia')
      );
      const p1SA = formatKpiRowValues(
        getRegionKpi('South Asia', p1.year),
        isRegionSelected('South Asia')
      );
      const p2NA = formatKpiRowValues(
        getRegionKpi('North Asia', p2.year),
        isRegionSelected('North Asia')
      );
      const p2SA = formatKpiRowValues(
        getRegionKpi('South Asia', p2.year),
        isRegionSelected('South Asia')
      );

      // Period labels above each pair (y: 0.54, h: 0.22, bold 11pt #000394)
      slide.addText(p1.label, {
        x: 1.37,
        y: 0.54,
        w: 1.37,
        h: 0.22,
        fontFace: 'Arial',
        fontSize: 11,
        bold: true,
        color: TITLE_COLOR,
        align: 'center',
        valign: 'middle',
        margin: 0,
        ...shrinkOpt,
      });
      slide.addText(p2.label, {
        x: 2.81,
        y: 0.54,
        w: 1.37,
        h: 0.22,
        fontFace: 'Arial',
        fontSize: 11,
        bold: true,
        color: TITLE_COLOR,
        align: 'center',
        valign: 'middle',
        margin: 0,
        ...shrinkOpt,
      });

      // Region header chips (y: 0.78, h: 0.30, 10pt bold white)
      const fourCols: {
        x: number;
        label: string;
        color: string;
        values: [string, string, string];
      }[] = [
        { x: 1.37, label: 'North Asia', color: NORTH_ASIA_COLOR, values: p1NA },
        { x: 2.08, label: 'South Asia', color: SOUTH_ASIA_COLOR, values: p1SA },
        { x: 2.81, label: 'North Asia', color: NORTH_ASIA_COLOR, values: p2NA },
        { x: 3.52, label: 'South Asia', color: SOUTH_ASIA_COLOR, values: p2SA },
      ];

      for (const col of fourCols) {
        slide.addText(col.label, {
          shape: pptx.ShapeType.roundRect,
          x: col.x,
          y: 0.78,
          w: 0.66,
          h: 0.3,
          rectRadius: 0.08,
          fill: { color: col.color },
          fontFace: 'Arial',
          fontSize: 10,
          bold: true,
          color: 'FFFFFF',
          align: 'center',
          valign: 'middle',
          margin: 1,
          ...shrinkOpt,
        });
      }

      // 3 KPI rows: start y 1.12, h 0.68, gap 0.05 -> 1.12, 1.85, 2.58
      const rowYs = [1.12, 1.85, 2.58];
      rowLabels.forEach((label, rowIdx) => {
        const y = rowYs[rowIdx];
        slide.addText(label, {
          shape: pptx.ShapeType.roundRect,
          x: 0.18,
          y,
          w: 1.11,
          h: 0.68,
          rectRadius: 0.12,
          fill: { color: ROW_LABEL_FILL },
          fontFace: 'Arial',
          fontSize: 12,
          bold: true,
          color: 'FFFFFF',
          align: 'center',
          valign: 'middle',
          wrap: true,
          margin: 3,
          ...shrinkOpt,
        });

        for (const col of fourCols) {
          const valText = col.values[rowIdx];
          slide.addText(valText, {
            shape: pptx.ShapeType.roundRect,
            x: col.x,
            y,
            w: 0.66,
            h: 0.68,
            rectRadius: 0.12,
            fill: { color: VALUE_CARD_FILL },
            fontFace: 'Arial',
            fontSize: computeTwoPeriodValueFontSize(valText),
            bold: true,
            color: col.color,
            align: 'center',
            valign: 'middle',
            margin: 1,
            ...shrinkOpt,
          });
        }
      });
    } else {
      // Single-period layout: 2 columns (North Asia, South Asia)
      const naVals = formatKpiRowValues(
        getRegionKpi('North Asia', null),
        isRegionSelected('North Asia')
      );
      const saVals = formatKpiRowValues(
        getRegionKpi('South Asia', null),
        isRegionSelected('South Asia')
      );

      // Header chips: y 0.54, h 0.42, rounded, white bold 14pt
      slide.addText('North Asia', {
        shape: pptx.ShapeType.roundRect,
        x: 1.37,
        y: 0.54,
        w: 1.37,
        h: 0.42,
        rectRadius: 0.12,
        fill: { color: NORTH_ASIA_COLOR },
        fontFace: 'Arial',
        fontSize: 14,
        bold: true,
        color: 'FFFFFF',
        align: 'center',
        valign: 'middle',
        margin: 2,
      });
      slide.addText('South Asia', {
        shape: pptx.ShapeType.roundRect,
        x: 2.81,
        y: 0.54,
        w: 1.37,
        h: 0.42,
        rectRadius: 0.12,
        fill: { color: SOUTH_ASIA_COLOR },
        fontFace: 'Arial',
        fontSize: 14,
        bold: true,
        color: 'FFFFFF',
        align: 'center',
        valign: 'middle',
        margin: 2,
      });

      // Rows at y: 0.99, 1.76, 2.53; h: 0.72
      const rowYs = [0.99, 1.76, 2.53];
      rowLabels.forEach((label, rowIdx) => {
        const y = rowYs[rowIdx];

        // Row label card
        slide.addText(label, {
          shape: pptx.ShapeType.roundRect,
          x: 0.18,
          y,
          w: 1.11,
          h: 0.72,
          rectRadius: 0.12,
          fill: { color: ROW_LABEL_FILL },
          fontFace: 'Arial',
          fontSize: 12,
          bold: true,
          color: 'FFFFFF',
          align: 'center',
          valign: 'middle',
          wrap: true,
          margin: 3,
          ...shrinkOpt,
        });

        // North Asia value card
        const naText = naVals[rowIdx];
        slide.addText(naText, {
          shape: pptx.ShapeType.roundRect,
          x: 1.37,
          y,
          w: 1.37,
          h: 0.72,
          rectRadius: 0.12,
          fill: { color: VALUE_CARD_FILL },
          fontFace: 'Arial',
          fontSize: computeSinglePeriodValueFontSize(naText),
          bold: true,
          color: NORTH_ASIA_COLOR,
          align: 'center',
          valign: 'middle',
          margin: 2,
          ...shrinkOpt,
        });

        // South Asia value card
        const saText = saVals[rowIdx];
        slide.addText(saText, {
          shape: pptx.ShapeType.roundRect,
          x: 2.81,
          y,
          w: 1.37,
          h: 0.72,
          rectRadius: 0.12,
          fill: { color: VALUE_CARD_FILL },
          fontFace: 'Arial',
          fontSize: computeSinglePeriodValueFontSize(saText),
          bold: true,
          color: SOUTH_ASIA_COLOR,
          align: 'center',
          valign: 'middle',
          margin: 2,
          ...shrinkOpt,
        });
      });
    }

    // ------------------------------------------------------------------------
    // 3. CHART CARDS (white rounded rect r=0.15, border #E3E8EF, soft shadow)
    // ------------------------------------------------------------------------
    const addChartCardFrame = (
      x: number,
      y: number,
      w: number,
      h: number,
      title: string
    ): { x: number; y: number; w: number; h: number } => {
      slide.addShape(pptx.ShapeType.roundRect, {
        x,
        y,
        w,
        h,
        rectRadius: 0.15,
        fill: { color: 'FFFFFF' },
        line: { color: CARD_BORDER_COLOR, pt: 0.75 },
        ...(SUMMARY_SIMPLE_STYLE ? {} : { shadow: createCardShadow() }),
      });
      const titleH = 0.32;
      slide.addText(title, {
        x: x + 0.1,
        y: y + 0.06,
        w: w - 0.2,
        h: titleH,
        fontFace: 'Arial',
        fontSize: 16,
        bold: true,
        color: TITLE_COLOR,
        align: 'center',
        valign: 'middle',
        margin: 0,
        ...shrinkOpt,
      });
      // Chart area below title with 0.1" padding
      const chartTop = y + 0.06 + titleH + 0.04;
      return {
        x: x + 0.1,
        y: chartTop,
        w: w - 0.2,
        h: y + h - 0.1 - chartTop,
      };
    };

    const chartStyleWarnings: string[] = [];

    // Chart 1 (Complaint chart): card x 4.36, y 0.54, w 8.8, h 2.73
    const chart1Rect = addChartCardFrame(4.36, 0.54, 8.8, 2.73, chart1Title);
    addStyledSummaryChartWithFallback(
      slide,
      chart1Def,
      chart1Rect,
      chart1Title,
      (def) => (REPORT_CHART_CLEAN ? applyReportCleanStyle(def) : def),
      chartStyleWarnings
    );

    // Chart 3 (Ages of Open Case in Days): card x 0.18, y 3.38, w 4.07, h 3.5
    const chart3Rect = addChartCardFrame(0.18, 3.38, 4.07, 3.5, chart3Title);
    addStyledSummaryChartWithFallback(
      slide,
      chart3Def,
      chart3Rect,
      chart3Title,
      (def) => {
        let styled = REPORT_AGES_SHOW_COUNT
          ? applyReportAgesCountLabels(def, params)
          : def;
        if (REPORT_CHART_CLEAN) {
          styled = applyReportCleanStyle(styled);
        }
        return styled;
      },
      chartStyleWarnings
    );

    // Chart 2 (Settled Claim chart with its data table): card x 4.36, y 3.38, w 8.8, h 3.5
    const chart2Rect = addChartCardFrame(4.36, 3.38, 8.8, 3.5, chart2Title);
    const settledClaimChartTarget = addStyledSummaryChartWithFallback(
      slide,
      chart2Def,
      chart2Rect,
      chart2Title,
      (def) => (REPORT_CHART_CLEAN ? applyReportCleanStyle(def) : def),
      chartStyleWarnings
    );

    // ------------------------------------------------------------------------
    // 4. FOOTER (thin line at y 6.94, "Data issued on ...", AkzoNobel logo)
    // ------------------------------------------------------------------------
    slide.addShape(pptx.ShapeType.line, {
      x: 0.18,
      y: 6.94,
      w: 12.97,
      h: 0,
      line: { color: FOOTER_LINE_COLOR, pt: 0.75 },
    });

    slide.addText(formatIssuedDate(params.updatedAt), {
      x: 0.18,
      y: 7.02,
      w: 6,
      h: 0.38,
      fontFace: 'Arial',
      fontSize: 14,
      bold: true,
      color: FOOTER_DATE_COLOR,
      align: 'left',
      valign: 'middle',
      margin: 0,
    });

    if (SUMMARY_SHOW_LOGO) {
      const boxX = 11.9;
      const boxY = 7.03;
      const boxW = 1.3;
      const boxH = 0.35;

      if (logoAsset) {
        const boxRatio = boxW / boxH;
        let imgW: number;
        let imgH: number;
        if (logoAsset.aspectRatio >= boxRatio) {
          imgW = boxW;
          imgH = boxW / logoAsset.aspectRatio;
        } else {
          imgH = boxH;
          imgW = boxH * logoAsset.aspectRatio;
        }
        const imgX = boxX + (boxW - imgW);
        const imgY = boxY + (boxH - imgH) / 2;
        slide.addImage({
          data: logoAsset.dataUri,
          x: imgX,
          y: imgY,
          w: imgW,
          h: imgH,
        });
      } else {
        slide.addText('AkzoNobel', {
          x: boxX,
          y: boxY,
          w: boxW,
          h: boxH,
          fontFace: 'Arial',
          fontSize: 16,
          bold: true,
          color: LOGO_FALLBACK_COLOR,
          align: 'right',
          valign: 'middle',
          margin: 0,
        });
      }
    }

    // ------------------------------------------------------------------------
    // 5. PLACE SUMMARY SLIDE AT REQUESTED POSITION (or keep in-place if insertAtEnd)
    // ------------------------------------------------------------------------
    const slides = internalPptx._slides;
    if (!Array.isArray(slides)) {
      throw new Error('Could not access presentation slide list.');
    }
    const insertedIdx = slides.indexOf(addedSlideRef);
    if (insertedIdx === -1) {
      throw new Error('Summary slide was not registered.');
    }
    let finalSlideNumber = insertedIdx + 1;
    if (!sourceOptions?.insertAtEnd) {
      const [summarySlideObj] = slides.splice(insertedIdx, 1);
      const desiredPos = sourceOptions?.targetPosition ?? SUMMARY_SLIDE_POSITION;
      const targetIdx = Math.max(0, Math.min(slides.length, desiredPos - 1));
      slides.splice(targetIdx, 0, summarySlideObj);
      normalizeSlideNumbers(slides);
      finalSlideNumber = targetIdx + 1;
    }

    return {
      inserted: true,
      slideNumber: finalSlideNumber,
      settledClaimChartTarget,
      warning:
        chartStyleWarnings.length > 0
          ? chartStyleWarnings.join(' | ')
          : undefined,
    };
  } catch (err) {
    // Atomic rollback: remove any partially built summary slide so remaining slides export intact
    const slides = internalPptx._slides;
    if (Array.isArray(slides)) {
      if (addedSlideRef) {
        const idx = slides.indexOf(addedSlideRef);
        if (idx !== -1) {
          slides.splice(idx, 1);
        }
      } else if (slides.length > originalSlideCount) {
        slides.length = originalSlideCount;
      }
      normalizeSlideNumbers(slides);
    }
    const reason =
      err instanceof Error && err.message.trim()
        ? err.message.trim()
        : 'Unexpected error';
    return {
      inserted: false,
      warning: `Summary slide skipped: ${reason}`,
    };
  }
}
