import { MONTH_LABELS, UI_TEXT } from '../config';
import type {
  AdhesivesChart2Data,
  FinishesChart2Data,
} from '../components/DashboardTab';
import type { DashboardSlicerState, ProcessedRow } from '../types';
import { formatEur } from './dataProcessing';
import {
  SUMMARY_SLIDE_ENABLED,
  SUMMARY_SLIDE_POSITION,
  insertSummarySlideIfEnabled,
  type SummarySlideInsertResult,
} from './pptxSummarySlide';
import {
  SETTLEMENT_NOTE_PPTX,
  SETTLEMENT_SD_ENABLED,
  buildSettlementNotePptxRuns,
  getFinishesChart2ColorMap,
} from './settlementTypes';

// ============================================================================
// SAFETY SWITCHES
// ============================================================================
export const PPTX_EXPORT_ENABLED = true;
export const KEEP_TITLE_SLIDE = true;
export const REMOVE_DUPLICATE_CHART_SLIDES = true;

// Exact 6-color brand palette for PPTX chart series (no '#' prefix for PptxGenJS)
const PPTX_SERIES_PALETTE = [
  '005192',
  'E0457A',
  '542C97',
  '008BC5',
  'A8269A',
  '000394',
] as const;

const HEADER_FILL = '005192';
const FOOTER_TEXT = 'AkzoNobel Wood Coatings Asia';
const NO_DATA_TEXT = 'No data for the current selection';

// Exact fixed colors for Wood Finishes Chart 2 ("Settled Claim in CRM YTD (EUR)")
const FINISHES_CHART2_PPTX_COLORS: Record<string, string> = Object.fromEntries(
  Object.entries(getFinishesChart2ColorMap(SETTLEMENT_SD_ENABLED)).map(
    ([code, hex]) => [code, hex.replace(/^#/, '').toUpperCase()]
  )
);

const SETTLED_CLAIM_EXCEL_NUMBER_FORMAT = '#,##0;-#,##0;;';

/**
 * Verify Slide 3 ("Settled Claim in CRM YTD (EUR)") chart XML before download:
 * - native <c:dTable> present with horizontal/vertical borders, outline, and keys enabled
 * - no <c:legend>
 * - no enabled data labels on bars
 * - series value caches formatted with #,##0;-#,##0;;
 * Throws an explicit Error if any check fails so download is aborted.
 */
function verifySettledClaimSlide3ChartXml(
  chartXml: string,
  tabLabel: string
): void {
  const dTableMatch = chartXml.match(/<c:dTable\b[^>]*>[\s\S]*?<\/c:dTable>/);
  if (!dTableMatch) {
    throw new Error(
      `${tabLabel} Chart 2 verification failed: missing native data table (c:dTable). Export cancelled.`
    );
  }
  const dTableXml = dTableMatch[0];
  const requiredFlags = [
    { name: 'showHorzBorder', pattern: /<c:showHorzBorder\s+val="1"\s*\/>/ },
    { name: 'showVertBorder', pattern: /<c:showVertBorder\s+val="1"\s*\/>/ },
    { name: 'showOutline', pattern: /<c:showOutline\s+val="1"\s*\/>/ },
    { name: 'showKeys', pattern: /<c:showKeys\s+val="1"\s*\/>/ },
  ];
  for (const flag of requiredFlags) {
    if (!flag.pattern.test(dTableXml)) {
      throw new Error(
        `${tabLabel} Chart 2 verification failed: data table flag ${flag.name} is not enabled. Export cancelled.`
      );
    }
  }

  if (/<c:legend\b/.test(chartXml)) {
    throw new Error(
      `${tabLabel} Chart 2 verification failed: unexpected separate legend (c:legend) is present. Export cancelled.`
    );
  }

  if (/<c:dLbl\b/.test(chartXml)) {
    throw new Error(
      `${tabLabel} Chart 2 verification failed: per-point bar data labels (c:dLbl) are present. Export cancelled.`
    );
  }
  const enabledDataLabelFlag =
    /<c:show(?:Val|CatName|SerName|Percent|BubbleSize|LegendKey)\s+val="1"\s*\/>/;
  if (enabledDataLabelFlag.test(chartXml)) {
    throw new Error(
      `${tabLabel} Chart 2 verification failed: bar data labels are enabled. Export cancelled.`
    );
  }

  if (
    !chartXml.includes(
      `<c:formatCode>${SETTLED_CLAIM_EXCEL_NUMBER_FORMAT}</c:formatCode>`
    )
  ) {
    throw new Error(
      `${tabLabel} Chart 2 verification failed: series value format ${SETTLED_CLAIM_EXCEL_NUMBER_FORMAT} is missing. Export cancelled.`
    );
  }
}

function downloadPptxArrayBuffer(buffer: ArrayBuffer, fileName: string): void {
  const blob = new Blob([buffer], {
    type: 'application/vnd.openxmlformats-officedocument.presentationml.presentation',
  });
  const url = URL.createObjectURL(blob);
  const link = document.createElement('a');
  link.href = url;
  link.download = fileName;
  document.body.appendChild(link);
  link.click();
  document.body.removeChild(link);
  setTimeout(() => URL.revokeObjectURL(url), 1000);
}

export interface PptxChart1Data {
  data: Record<string, string | number>[];
  seriesList: string[];
}

export interface PptxChart2WoodEntry {
  year: number;
  month: number;
  groupName: string;
  byType: Map<string, number>;
}

export interface PptxChart2WoodData {
  data: Record<string, string | number>[];
  types: string[];
  entries?: PptxChart2WoodEntry[];
}

export interface PptxChart2LegacyData {
  data: Record<string, string | number>[];
  segments: { key: string; country: string; color: string }[];
}

export interface PptxChart3Data {
  data: Record<string, string | number>[];
  seriesList: string[];
  grandTotalOpen: number;
  countArraysBySeries: Record<string, number[]>;
}

export interface PptxSettlementTableData {
  types: string[];
  yearGroups: {
    year: number;
    yearByType: Record<string, number>;
    yearTotal: number;
    regionRows: {
      region: string;
      values: Record<string, number>;
      total: number;
    }[];
  }[];
  grandByType: Record<string, number>;
  grandTotal: number;
}

export interface ExportDashboardPptxParams {
  segmentKey: 'Finishes' | 'Adhesives';
  updatedAt?: string;
  slicers: DashboardSlicerState;
  useWoodMasterCharts: boolean;
  chart1: PptxChart1Data;
  chart2FinishesExcel: FinishesChart2Data | null;
  chart2AdhesivesExcel: AdhesivesChart2Data | null;
  chart2WoodStyle: PptxChart2WoodData | null;
  chart2AdhesivesLegacy: PptxChart2LegacyData | null;
  chart3: PptxChart3Data;
  settlementTable: PptxSettlementTableData;
  regionColorMap: ReadonlyMap<string, string>;
  countryColorMap: ReadonlyMap<string, string>;
  settlementTypeColorMap: ReadonlyMap<string, string>;
  charts12Rows?: ProcessedRow[];
  chart3Rows?: ProcessedRow[];
  availableYears?: number[];
}

function toHexByte(n: number): string {
  return Math.max(0, Math.min(255, Math.round(n)))
    .toString(16)
    .padStart(2, '0')
    .toUpperCase();
}

/**
 * Mix a 6-digit hex color with white (whiteRatio = 0.4 means 60% color + 40% white).
 */
function mixHexWithWhite(hex: string, whiteRatio: number): string {
  const clean = hex.replace(/^#/, '');
  const r = parseInt(clean.slice(0, 2), 16);
  const g = parseInt(clean.slice(2, 4), 16);
  const b = parseInt(clean.slice(4, 6), 16);
  const keep = 1 - whiteRatio;
  return (
    toHexByte(r * keep + 255 * whiteRatio) +
    toHexByte(g * keep + 255 * whiteRatio) +
    toHexByte(b * keep + 255 * whiteRatio)
  );
}

/**
 * Series color by index:
 * 0..5 -> exact 6 palette colors
 * 6+   -> same 6 colors in the same order, mixed 40% with white
 */
function getPptxSeriesColorByIndex(index: number): string {
  const safeIndex = Math.max(0, Math.floor(index));
  const baseHex = PPTX_SERIES_PALETTE[safeIndex % PPTX_SERIES_PALETTE.length];
  if (safeIndex < PPTX_SERIES_PALETTE.length) {
    return baseHex;
  }
  return mixHexWithWhite(baseHex, 0.4);
}

/**
 * Convert an on-screen CSS color ("#005192" or "rgba(0, 81, 146, 0.6)") to a 6-char PPTX hex.
 * Preserves the exact on-screen series color mapping even when slicers hide earlier series.
 */
function toPptxHexColor(cssColor: string | undefined, fallbackIndex: number): string {
  if (!cssColor) {
    return getPptxSeriesColorByIndex(fallbackIndex);
  }
  const trimmed = cssColor.trim();
  const hexMatch = /^#([0-9a-fA-F]{6})$/.exec(trimmed);
  if (hexMatch) {
    return hexMatch[1].toUpperCase();
  }
  const rgbaMatch =
    /^rgba?\(\s*(\d+)\s*,\s*(\d+)\s*,\s*(\d+)(?:\s*,\s*([0-9.]+))?\s*\)$/i.exec(
      trimmed
    );
  if (rgbaMatch) {
    const r = Number(rgbaMatch[1]);
    const g = Number(rgbaMatch[2]);
    const b = Number(rgbaMatch[3]);
    const alpha = rgbaMatch[4] !== undefined ? Number(rgbaMatch[4]) : 1;
    // Blend over white so 0.6 opacity becomes exact 40% mixed with white
    const whiteRatio = Math.max(0, Math.min(1, 1 - alpha));
    const keep = 1 - whiteRatio;
    return (
      toHexByte(r * keep + 255 * whiteRatio) +
      toHexByte(g * keep + 255 * whiteRatio) +
      toHexByte(b * keep + 255 * whiteRatio)
    );
  }
  return getPptxSeriesColorByIndex(fallbackIndex);
}

function getLocalDateAndTimestamp(): { date: string; fileStamp: string } {
  const now = new Date();
  const y = now.getFullYear();
  const m = String(now.getMonth() + 1).padStart(2, '0');
  const d = String(now.getDate()).padStart(2, '0');
  const hh = String(now.getHours()).padStart(2, '0');
  const mm = String(now.getMinutes()).padStart(2, '0');
  return {
    date: `${y}-${m}-${d}`,
    fileStamp: `${y}-${m}-${d}_${hh}${mm}`,
  };
}

function formatMonthSelection(months: string[]): string {
  if (months.length === 0) return 'All';
  const sorted = [...months]
    .map(Number)
    .filter((n) => Number.isFinite(n) && n >= 1 && n <= 12)
    .sort((a, b) => a - b);
  if (sorted.length === 0) return 'All';
  return sorted.map((m) => MONTH_LABELS[m - 1] ?? String(m)).join(', ');
}

function formatListSelection(values: string[]): string {
  if (values.length === 0) return 'All';
  return values.join(', ');
}

export async function exportDashboardToPptx(
  params: ExportDashboardPptxParams
): Promise<{ warning?: string } | void> {
  if (!PPTX_EXPORT_ENABLED) return;

  // Dynamically load pptxgenjs only when Export PPTX is clicked
  const PptxGenMod = await import('pptxgenjs');
  const PptxGenJS = PptxGenMod.default;

  const isFinishes = params.segmentKey === 'Finishes';
  const { date: exportDate, fileStamp } = getLocalDateAndTimestamp();
  const tabTitle = isFinishes ? 'Wood Finishes' : 'Wood Adhesives';
  const fileName = `${
    isFinishes ? 'Wood_Finishes' : 'Wood_Adhesives'
  }_${fileStamp}.pptx`;

  const pptx = new PptxGenJS();
  pptx.layout = 'LAYOUT_WIDE'; // 16:9 (13.333" x 7.5")
  pptx.author = FOOTER_TEXT;
  pptx.subject = `Complaint Management - ${tabTitle}`;
  pptx.title = `Complaint Management - ${tabTitle}`;

  let hasSlide3ExcelChart = false;
  let settlementWarning: string | undefined;

  type Slide = ReturnType<typeof pptx.addSlide>;

  const addFooter = (slide: Slide) => {
    slide.addText(FOOTER_TEXT, {
      x: 0.6,
      y: 7.05,
      w: 12.13,
      h: 0.28,
      fontFace: 'Arial',
      fontSize: 9,
      color: '7A7A80',
      align: 'left',
    });
  };

  const addSlideHeader = (slide: Slide, title: string, subtitle?: string) => {
    slide.background = { color: 'FFFFFF' };
    slide.addText(title, {
      x: 0.6,
      y: 0.3,
      w: 9.4,
      h: 0.45,
      fontFace: 'Arial',
      fontSize: 21,
      bold: true,
      color: '1D1D1F',
      valign: 'middle',
    });
    if (subtitle) {
      slide.addText(subtitle, {
        x: 9.8,
        y: 0.34,
        w: 2.93,
        h: 0.38,
        fontFace: 'Arial',
        fontSize: 11,
        color: '6E6E73',
        align: 'right',
        valign: 'middle',
      });
    }
    slide.addShape(pptx.ShapeType.line, {
      x: 0.6,
      y: 0.85,
      w: 12.13,
      h: 0,
      line: { color: 'E2E6EE', pt: 0.75 },
    });
    addFooter(slide);
  };

  const addNoDataMessage = (slide: Slide) => {
    slide.addText(NO_DATA_TEXT, {
      x: 0.6,
      y: 3.1,
      w: 12.13,
      h: 1.0,
      fontFace: 'Arial',
      fontSize: 16,
      color: '6E6E73',
      align: 'center',
      valign: 'middle',
    });
  };

  // ============================================================================
  // SLIDE 1: Cover Slide
  // ============================================================================
  if (KEEP_TITLE_SLIDE) {
    const slide = pptx.addSlide();
    slide.background = { color: 'FFFFFF' };

    // Top accent rule
    slide.addShape(pptx.ShapeType.rect, {
      x: 0,
      y: 0,
      w: 13.333,
      h: 0.1,
      fill: { color: HEADER_FILL },
      line: { color: HEADER_FILL, pt: 0 },
    });

    // Main title
    slide.addText(`Complaint Management - ${tabTitle}`, {
      x: 0.75,
      y: 1.55,
      w: 11.8,
      h: 0.9,
      fontFace: 'Arial',
      fontSize: 34,
      bold: true,
      color: HEADER_FILL,
    });

    // Subtitle / current slicer selections
    const filterLines: string[] = [
      `Year: ${formatListSelection(params.slicers.years)}`,
      `Month: ${formatMonthSelection(params.slicers.months)}`,
    ];
    if (isFinishes) {
      filterLines.push(
        `Region: ${formatListSelection(params.slicers.regions)}`
      );
      filterLines.push(
        `Aging Date: ${formatListSelection(params.slicers.agingBuckets)}`
      );
    }

    slide.addText(filterLines.join('   |   '), {
      x: 0.75,
      y: 2.55,
      w: 11.8,
      h: 0.85,
      fontFace: 'Arial',
      fontSize: 14,
      color: '3A3A3C',
      valign: 'top',
    });

    // Subtle divider
    slide.addShape(pptx.ShapeType.line, {
      x: 0.75,
      y: 3.65,
      w: 11.8,
      h: 0,
      line: { color: 'D8DCE3', pt: 0.75 },
    });

    // Export date (Data updated line intentionally omitted)
    slide.addText(`Export date: ${exportDate}`, {
      x: 0.75,
      y: 3.9,
      w: 11.8,
      h: 0.6,
      fontFace: 'Arial',
      fontSize: 12,
      color: '6E6E73',
      valign: 'top',
    });

    addFooter(slide);
  }

  // When REMOVE_DUPLICATE_CHART_SLIDES is true (and summary slide is enabled),
  // build the 3 single-chart slides on a scratch collector so their exact chart
  // definitions feed the summary slide without adding duplicate slides to pptx.
  const skipDuplicateChartSlides =
    REMOVE_DUPLICATE_CHART_SLIDES && SUMMARY_SLIDE_ENABLED;
  const chartSlidesTarget = skipDuplicateChartSlides ? new PptxGenJS() : pptx;
  let chart1SlideRef: Slide;
  let chart2SlideRef: Slide;
  let chart3SlideRef: Slide;

  // ============================================================================
  // SLIDE 2: Chart 1 — Complaint in CRM YTD (clustered columns)
  // ============================================================================
  {
    const slide = chartSlidesTarget.addSlide();
    chart1SlideRef = slide;
    addSlideHeader(
      slide,
      UI_TEXT.charts.complaintsYtdTitle,
      UI_TEXT.charts.complaintsYtdUnit
    );

    const { data, seriesList } = params.chart1;
    if (data.length === 0 || seriesList.length === 0) {
      addNoDataMessage(slide);
    } else {
      const labels = data.map((d) => String(d.label ?? ''));
      const seriesData = seriesList.map((series) => ({
        name: series,
        labels,
        values: data.map((d) => Number(d[series] ?? 0)),
      }));
      const chartColors = seriesList.map((series, idx) =>
        toPptxHexColor(
          isFinishes
            ? params.regionColorMap.get(series)
            : params.countryColorMap.get(series),
          idx
        )
      );

      slide.addChart(pptx.ChartType.bar, seriesData, {
        x: 0.6,
        y: 1.05,
        w: 12.13,
        h: 5.75,
        barDir: 'col',
        barGrouping: 'clustered',
        chartColors,
        showLegend: true,
        legendPos: 'b',
        legendFontFace: 'Arial',
        legendFontSize: 10,
        legendColor: '2C2C2E',
        showValue: true,
        dataLabelPosition: 'outEnd',
        dataLabelFontFace: 'Arial',
        dataLabelFontSize: 9,
        dataLabelColor: '1D1D1F',
        dataLabelFormatCode: '#,##0;-#,##0;""',
        catAxisLabelFontFace: 'Arial',
        catAxisLabelFontSize: 10,
        catAxisLabelColor: '2C2C2E',
        catAxisLineShow: true,
        valAxisLabelFontFace: 'Arial',
        valAxisLabelFontSize: 10,
        valAxisLabelColor: '2C2C2E',
        valAxisLabelFormatCode: '#,##0',
        valGridLine: { color: 'E5E7EB', size: 0.5 },
        catGridLine: { style: 'none' },
      });
    }
  }

  // ============================================================================
  // SLIDE 3: Chart 2 — Settled Claim in CRM YTD (EUR, stacked columns + native data table)
  // ============================================================================
  {
    const slide = chartSlidesTarget.addSlide();
    chart2SlideRef = slide;
    addSlideHeader(slide, UI_TEXT.charts.settledClaimFinishesTitle);

    const addSettledClaimExcelChart = (
      seriesData: { name: string; labels: string[]; values: number[] }[],
      chartColors: string[],
      colCount: number
    ) => {
      slide.addChart(pptx.ChartType.bar, seriesData, {
        x: 0.4,
        y: 1.0,
        w: 12.53,
        h: 5.9,
        barDir: 'col',
        barGrouping: 'stacked',
        barGapWidthPct: colCount > 14 ? 35 : 50,
        chartColors,
        showLegend: false,
        showValue: false,
        showDataTable: true,
        showDataTableKeys: true,
        showDataTableHorzBorder: true,
        showDataTableVertBorder: true,
        showDataTableOutline: true,
        dataTableFontSize: 9,
        dataTableFormatCode: SETTLED_CLAIM_EXCEL_NUMBER_FORMAT,
        catAxisLabelFontFace: 'Arial',
        catAxisLabelFontSize: colCount > 14 ? 7 : 8,
        catAxisLabelColor: '2C2C2E',
        catAxisLabelFrequency: '1',
        catAxisLineShow: true,
        valAxisLabelFontFace: 'Arial',
        valAxisLabelFontSize: 9,
        valAxisLabelColor: '2C2C2E',
        valAxisLabelFormatCode: SETTLED_CLAIM_EXCEL_NUMBER_FORMAT,
        valGridLine: { color: 'E5E7EB', size: 0.5 },
        catGridLine: { style: 'none' },
      });
      hasSlide3ExcelChart = true;
    };

    if (isFinishes) {
      // Wood Finishes Chart 2 ("Settled Claim in CRM YTD (EUR)")
      // Consumes the exact computeFinishesChart2Data output used on screen.
      // Option A: native PowerPoint data table (<c:dTable>) via pptxgenjs chart options
      // with color keys, borders, outline, 9pt font, and #,##0;-#,##0;; number format;
      // no bar value labels and no separate legend.
      // Two-line horizontal category labels ("Jan 2025\nNorth Asia") are used because
      // pptxgenjs@4.0.1's multi-level category axis writer generates corrupted duplicate
      // cell references in the embedded Excel sheet1.xml.
      const finishesData = params.chart2FinishesExcel;
      if (!finishesData) {
        throw new Error(
          'Wood Finishes Chart 2 data is missing. Export stopped.'
        );
      }
      if (
        !Array.isArray(finishesData.entries) ||
        finishesData.entries.length !== finishesData.data.length
      ) {
        throw new Error(
          'Wood Finishes Chart 2 column metadata is invalid. Export stopped.'
        );
      }

      let activeTypes =
        finishesData.data.length > 0
          ? finishesData.types.filter((sType) =>
              finishesData.data.some(
                (d) => Math.abs(Number(d[sType] ?? 0)) > 0.0001
              )
            )
          : [];

      const buildFinishesChartSeries = (typesList: string[]) => {
        const { data, entries } = finishesData;
        const labels = entries.map((entry) => {
          const mShort = MONTH_LABELS[entry.month - 1];
          if (!mShort) {
            throw new Error(
              `Invalid month (${entry.month}) in Wood Finishes Chart 2. Export stopped.`
            );
          }
          return `${mShort} ${entry.year}\n${entry.groupName}`;
        });

        const seriesData = typesList.map((sType) => ({
          name: sType,
          labels,
          values: data.map((d) => Number(d[sType] ?? 0)),
        }));
        const chartColors = typesList.map((sType) => {
          const fixedHex = FINISHES_CHART2_PPTX_COLORS[sType];
          if (!fixedHex) {
            throw new Error(
              `Unexpected settlement type "${sType}" in Wood Finishes Chart 2.`
            );
          }
          return fixedHex;
        });
        return { seriesData, chartColors, colCount: labels.length };
      };

      if (finishesData.data.length > 0 && activeTypes.length > 0) {
        let built: {
          seriesData: { name: string; labels: string[]; values: number[] }[];
          chartColors: string[];
          colCount: number;
        } | null = null;

        try {
          built = buildFinishesChartSeries(activeTypes);
        } catch (err) {
          if (SETTLEMENT_SD_ENABLED && activeTypes.includes('SD')) {
            const reason =
              err instanceof Error && err.message.trim()
                ? err.message.trim()
                : 'unable to include SD';
            settlementWarning = `Settlement note skipped: ${reason}`;
            activeTypes = activeTypes.filter((t) => t !== 'SD');
            if (activeTypes.length > 0) {
              built = buildFinishesChartSeries(activeTypes);
            }
          } else {
            throw err;
          }
        }

        if (built) {
          addSettledClaimExcelChart(
            built.seriesData,
            built.chartColors,
            built.colCount
          );
        } else {
          addNoDataMessage(slide);
        }
      } else {
        addNoDataMessage(slide);
      }
    } else {
      // Wood Adhesives Chart 2 ("Settled Claim in CRM YTD (EUR)")
      // Consumes the exact computeAdhesivesChart2Data output used on screen.
      // Uses the exact same native PowerPoint data table helper & XML verification as
      // Wood Finishes Slide 3, with horizontal "May 2026" column labels (since
      // pptxgenjs@4.0.1 multi-level category axes corrupt sheet1.xml).
      const adhesivesData = params.chart2AdhesivesExcel;
      if (!adhesivesData) {
        throw new Error(
          'Wood Adhesives Chart 2 data is missing. Export stopped.'
        );
      }
      if (
        !Array.isArray(adhesivesData.entries) ||
        adhesivesData.entries.length !== adhesivesData.data.length
      ) {
        throw new Error(
          'Wood Adhesives Chart 2 column metadata is invalid. Export stopped.'
        );
      }

      const activeSeries =
        adhesivesData.data.length > 0
          ? adhesivesData.seriesList.filter((series) =>
              adhesivesData.data.some(
                (d) => Math.abs(Number(d[series] ?? 0)) > 0.0001
              )
            )
          : [];

      if (adhesivesData.data.length > 0 && activeSeries.length > 0) {
        const { data, entries, colorMap } = adhesivesData;
        const labels = entries.map((entry) => {
          const mShort = MONTH_LABELS[entry.month - 1];
          if (!mShort) {
            throw new Error(
              `Invalid month (${entry.month}) in Wood Adhesives Chart 2. Export stopped.`
            );
          }
          return `${mShort} ${entry.year}`;
        });

        const seriesData = activeSeries.map((series) => ({
          name: series,
          labels,
          values: data.map((d) => Number(d[series] ?? 0)),
        }));
        const chartColors = activeSeries.map((series, idx) => {
          const cssColor = colorMap.get(series);
          if (!cssColor) {
            throw new Error(
              `Missing fixed color for series "${series}" in Wood Adhesives Chart 2. Export stopped.`
            );
          }
          return toPptxHexColor(cssColor, idx);
        });

        addSettledClaimExcelChart(seriesData, chartColors, labels.length);
      } else {
        addNoDataMessage(slide);
      }
    }
  }

  // ============================================================================
  // SLIDE 4: Chart 3 — Ages of Open Case in Days
  // Wood Finishes: 100% stacked (percent data labels)
  // Wood Adhesives: stacked (count data labels, NOT 100%)
  // ============================================================================
  {
    const slide = chartSlidesTarget.addSlide();
    chart3SlideRef = slide;
    addSlideHeader(
      slide,
      UI_TEXT.charts.agingOpenCasesTitle,
      isFinishes ? '% share' : UI_TEXT.charts.agingAdhesivesUnit
    );

    const { data, seriesList, grandTotalOpen, countArraysBySeries } =
      params.chart3;

    if (grandTotalOpen === 0 || seriesList.length === 0) {
      addNoDataMessage(slide);
    } else {
      const labels = data.map((d) => String(d.label ?? ''));
      const chartColors = seriesList.map((series, idx) =>
        toPptxHexColor(
          isFinishes
            ? params.regionColorMap.get(series)
            : params.countryColorMap.get(series),
          idx
        )
      );

      if (isFinishes) {
        // Pass 0..1 ratio directly from chart3.data percentages so PowerPoint percentStacked
        // displays exact percent data labels (e.g. 40%, 60%) while hiding 0% segments
        const seriesData = seriesList.map((series) => ({
          name: series,
          labels,
          values: data.map((d) => {
            const pct = Number(d[series] ?? 0);
            return Number((pct / 100).toFixed(4));
          }),
        }));

        slide.addChart(pptx.ChartType.bar, seriesData, {
          x: 0.6,
          y: 1.05,
          w: 12.13,
          h: 5.75,
          barDir: 'col',
          barGrouping: 'percentStacked',
          chartColors,
          showLegend: true,
          legendPos: 'b',
          legendFontFace: 'Arial',
          legendFontSize: 10,
          legendColor: '2C2C2E',
          showValue: true,
          dataLabelPosition: 'ctr',
          dataLabelFontFace: 'Arial',
          dataLabelFontSize: 9,
          dataLabelColor: 'FFFFFF',
          dataLabelFormatCode: '0%;-0%;""',
          catAxisLabelFontFace: 'Arial',
          catAxisLabelFontSize: 10,
          catAxisLabelColor: '2C2C2E',
          valAxisLabelFontFace: 'Arial',
          valAxisLabelFontSize: 10,
          valAxisLabelColor: '2C2C2E',
          valAxisLabelFormatCode: '0%',
          valGridLine: { color: 'E5E7EB', size: 0.5 },
          catGridLine: { style: 'none' },
        });
      } else {
        // Wood Adhesives: stacked (NOT 100%) using exact distinct open-case counts
        const seriesData = seriesList.map((series) => ({
          name: series,
          labels,
          values:
            countArraysBySeries[series] ??
            data.map((d) => Number(d[`__cnt_${series}`] ?? 0)),
        }));

        slide.addChart(pptx.ChartType.bar, seriesData, {
          x: 0.6,
          y: 1.05,
          w: 12.13,
          h: 5.75,
          barDir: 'col',
          barGrouping: 'stacked',
          chartColors,
          showLegend: true,
          legendPos: 'b',
          legendFontFace: 'Arial',
          legendFontSize: 10,
          legendColor: '2C2C2E',
          showValue: true,
          dataLabelPosition: 'ctr',
          dataLabelFontFace: 'Arial',
          dataLabelFontSize: 9,
          dataLabelColor: 'FFFFFF',
          dataLabelFormatCode: '#,##0;-#,##0;""',
          catAxisLabelFontFace: 'Arial',
          catAxisLabelFontSize: 10,
          catAxisLabelColor: '2C2C2E',
          valAxisLabelFontFace: 'Arial',
          valAxisLabelFontSize: 10,
          valAxisLabelColor: '2C2C2E',
          valAxisLabelFormatCode: '#,##0',
          valGridLine: { color: 'E5E7EB', size: 0.5 },
          catGridLine: { style: 'none' },
        });
      }
    }
  }

  // Summary slide placed right after Title slide (Slide 2, or Slide 1 if no title)
  // when duplicate single-chart slides are omitted.
  let summaryResult: SummarySlideInsertResult = { inserted: false };
  if (skipDuplicateChartSlides) {
    summaryResult = await insertSummarySlideIfEnabled(pptx, params, {
      chart1Slide: chart1SlideRef,
      chart2Slide: chart2SlideRef,
      chart3Slide: chart3SlideRef,
      insertAtEnd: true,
    });
  }

  // ============================================================================
  // SLIDE 5: Native Table — Settlement by type
  // ============================================================================
  {
    const slide = pptx.addSlide();
    addSlideHeader(
      slide,
      UI_TEXT.settlementTable.title,
      UI_TEXT.charts.settledClaimYtdUnit
    );

    const { types, yearGroups, grandByType, grandTotal } =
      params.settlementTable;

    if (yearGroups.length === 0 || types.length === 0) {
      addNoDataMessage(slide);
    } else {
      const thinBorder = { pt: 0.5, color: 'D8DCE3' };
      const colCount = types.length + 2; // Year/Region + types + Grand Total

      // Count total rows so font size and row height fit cleanly within the slide
      let bodyRowCount = 2; // header + grand total
      for (const g of yearGroups) {
        bodyRowCount += 1 + g.regionRows.length;
      }

      const fontSize = bodyRowCount > 18 ? 8.5 : bodyRowCount > 12 ? 9.5 : 10.5;
      const rowH = Math.min(0.36, Math.max(0.22, 5.6 / bodyRowCount));

      const firstColW = Math.min(3.2, Math.max(2.3, 12.13 / colCount + 0.6));
      const numColW = (12.13 - firstColW) / (colCount - 1);
      const colW = [firstColW, ...Array(colCount - 1).fill(numColW)];

      type Cell = {
        text: string;
        options: {
          fontFace: string;
          fontSize: number;
          bold?: boolean;
          color: string;
          fill?: { color: string };
          align: 'left' | 'right';
          valign: 'middle';
          border: typeof thinBorder;
          margin?: [number, number, number, number];
        };
      };

      const rows: Cell[][] = [];

      // Header row
      rows.push([
        {
          text: UI_TEXT.settlementTable.yearRegionHeader,
          options: {
            fontFace: 'Arial',
            fontSize,
            bold: true,
            color: 'FFFFFF',
            fill: { color: HEADER_FILL },
            align: 'left',
            valign: 'middle',
            border: thinBorder,
            margin: [3, 6, 3, 6],
          },
        },
        ...types.map(
          (sType): Cell => ({
            text: sType,
            options: {
              fontFace: 'Arial',
              fontSize,
              bold: true,
              color: 'FFFFFF',
              fill: { color: HEADER_FILL },
              align: 'right',
              valign: 'middle',
              border: thinBorder,
              margin: [3, 6, 3, 6],
            },
          })
        ),
        {
          text: UI_TEXT.settlementTable.grandTotal,
          options: {
            fontFace: 'Arial',
            fontSize,
            bold: true,
            color: 'FFFFFF',
            fill: { color: HEADER_FILL },
            align: 'right',
            valign: 'middle',
            border: thinBorder,
            margin: [3, 6, 3, 6],
          },
        },
      ]);

      // Year groups and indented Region rows
      for (const group of yearGroups) {
        rows.push([
          {
            text: String(group.year),
            options: {
              fontFace: 'Arial',
              fontSize,
              bold: true,
              color: '2C2C2E',
              fill: { color: 'F4F6FA' },
              align: 'left',
              valign: 'middle',
              border: thinBorder,
              margin: [3, 6, 3, 6],
            },
          },
          ...types.map(
            (sType): Cell => ({
              text: formatEur(group.yearByType[sType] ?? 0, 2),
              options: {
                fontFace: 'Arial',
                fontSize,
                bold: true,
                color: '2C2C2E',
                fill: { color: 'F4F6FA' },
                align: 'right',
                valign: 'middle',
                border: thinBorder,
                margin: [3, 6, 3, 6],
              },
            })
          ),
          {
            text: formatEur(group.yearTotal, 2),
            options: {
              fontFace: 'Arial',
              fontSize,
              bold: true,
              color: '2C2C2E',
              fill: { color: 'F4F6FA' },
              align: 'right',
              valign: 'middle',
              border: thinBorder,
              margin: [3, 6, 3, 6],
            },
          },
        ]);

        for (const regRow of group.regionRows) {
          rows.push([
            {
              text: `    ${regRow.region}`,
              options: {
                fontFace: 'Arial',
                fontSize,
                bold: false,
                color: '3A3A3C',
                fill: { color: 'FFFFFF' },
                align: 'left',
                valign: 'middle',
                border: thinBorder,
                margin: [3, 6, 3, 6],
              },
            },
            ...types.map(
              (sType): Cell => ({
                text: formatEur(regRow.values[sType] ?? 0, 2),
                options: {
                  fontFace: 'Arial',
                  fontSize,
                  bold: false,
                  color: '3A3A3C',
                  fill: { color: 'FFFFFF' },
                  align: 'right',
                  valign: 'middle',
                  border: thinBorder,
                  margin: [3, 6, 3, 6],
                },
              })
            ),
            {
              text: formatEur(regRow.total, 2),
              options: {
                fontFace: 'Arial',
                fontSize,
                bold: false,
                color: '2C2C2E',
                fill: { color: 'FFFFFF' },
                align: 'right',
                valign: 'middle',
                border: thinBorder,
                margin: [3, 6, 3, 6],
              },
            },
          ]);
        }
      }

      // Grand Total row
      rows.push([
        {
          text: UI_TEXT.settlementTable.grandTotal,
          options: {
            fontFace: 'Arial',
            fontSize,
            bold: true,
            color: '1D1D1F',
            fill: { color: 'EBF0F8' },
            align: 'left',
            valign: 'middle',
            border: thinBorder,
            margin: [3, 6, 3, 6],
          },
        },
        ...types.map(
          (sType): Cell => ({
            text: formatEur(grandByType[sType] ?? 0, 2),
            options: {
              fontFace: 'Arial',
              fontSize,
              bold: true,
              color: '1D1D1F',
              fill: { color: 'EBF0F8' },
              align: 'right',
              valign: 'middle',
              border: thinBorder,
              margin: [3, 6, 3, 6],
            },
          })
        ),
        {
          text: formatEur(grandTotal, 2),
          options: {
            fontFace: 'Arial',
            fontSize,
            bold: true,
            color: '1D1D1F',
            fill: { color: 'EBF0F8' },
            align: 'right',
            valign: 'middle',
            border: thinBorder,
            margin: [3, 6, 3, 6],
          },
        },
      ]);

      slide.addTable(rows, {
        x: 0.6,
        y: 1.05,
        w: 12.13,
        colW,
        rowH,
        border: thinBorder,
      });

      if (SETTLEMENT_NOTE_PPTX) {
        try {
          const tableBottomY = 1.05 + rows.length * rowH;
          const noteY = tableBottomY + 0.15;
          const footerSafeBottom = 7.03;
          const availableH = footerSafeBottom - noteY;
          if (availableH < 0.18) {
            throw new Error('not enough room under table');
          }
          const noteFontSize = availableH >= 0.22 ? 11 : 10;
          const noteH = availableH >= 0.22 ? 0.22 : availableH;
          slide.addText(buildSettlementNotePptxRuns(), {
            x: 0.6,
            y: noteY,
            w: 12.13,
            h: noteH,
            fontFace: 'Arial',
            fontSize: noteFontSize,
            color: '3A3A3C',
            align: 'left',
            valign: 'top',
            margin: 0,
            wrap: true,
          });
        } catch (err) {
          const reason =
            err instanceof Error && err.message.trim()
              ? err.message.trim()
              : 'note placement error';
          settlementWarning = settlementWarning
            ? `${settlementWarning} | Settlement note skipped: ${reason}`
            : `Settlement note skipped: ${reason}`;
        }
      }
    }
  }

  if (!skipDuplicateChartSlides) {
    summaryResult = await insertSummarySlideIfEnabled(pptx, params, {
      chart1Slide: chart1SlideRef,
      chart2Slide: chart2SlideRef,
      chart3Slide: chart3SlideRef,
      targetPosition: KEEP_TITLE_SLIDE ? SUMMARY_SLIDE_POSITION : 1,
    });
  }

  // ============================================================================
  // PRE-DOWNLOAD POST-PROCESSING & OOXML VERIFICATION (never downloads invalid files)
  // ============================================================================
  const rawBuffer = (await pptx.write({
    outputType: 'arraybuffer',
  })) as ArrayBuffer;

  const JSZipMod = await import('jszip');
  const JSZip = JSZipMod.default;
  const zip = await JSZip.loadAsync(rawBuffer);

  // Post-process 1: remove ghost slideMaster Override entries whose target part does not exist
  let archiveModified = false;
  const ctFile = zip.file('[Content_Types].xml');
  if (ctFile) {
    const ctXml = await ctFile.async('string');
    const cleanedCtXml = ctXml.replace(
      /<Override\b[^>]*PartName="(\/ppt\/slideMasters\/slideMaster\d+\.xml)"[^>]*\/>/g,
      (fullMatch, partName: string) => {
        const zipKey = partName.replace(/^\//, '');
        if (!zip.file(zipKey)) {
          archiveModified = true;
          return '';
        }
        return fullMatch;
      }
    );
    if (cleanedCtXml !== ctXml) {
      zip.file('[Content_Types].xml', cleanedCtXml);
    }
  }

  // Post-process 2: normalize empty numeric <c r="..."><v></v></c> cells inside embedded
  // chart workbooks into true OOXML blank cells (<c r="..."/>) so no cell has empty <v></v> text.
  const embeddedXlsxPaths = Object.keys(zip.files).filter(
    (p) => p.startsWith('ppt/embeddings/') && p.endsWith('.xlsx')
  );
  for (const xlsxPath of embeddedXlsxPaths) {
    const xlsxBytes = await zip.file(xlsxPath)!.async('uint8array');
    const xlsxZip = await JSZip.loadAsync(xlsxBytes);
    let xlsxModified = false;
    for (const sheetPath of Object.keys(xlsxZip.files).filter(
      (p) => p.startsWith('xl/worksheets/') && p.endsWith('.xml')
    )) {
      const sheetXml = await xlsxZip.file(sheetPath)!.async('string');
      const cleanedSheetXml = sheetXml.replace(
        /<c(\s+[^>]*?)><v><\/v><\/c>/g,
        '<c$1/>'
      );
      if (cleanedSheetXml !== sheetXml) {
        xlsxZip.file(sheetPath, cleanedSheetXml);
        xlsxModified = true;
      }
    }
    if (xlsxModified) {
      const updatedXlsx = await xlsxZip.generateAsync({
        type: 'uint8array',
        compression: 'DEFLATE',
      });
      zip.file(xlsxPath, updatedXlsx);
      archiveModified = true;
    }
  }

  // Post-process 3: ensure every <p:cNvPr id="..."> on each slide has a unique ID
  // (fixes pptxgenjs@4.0.1's addTable emitting colliding shape IDs on slides with headers/footers),
  // and strip duplicate <a:pPr> tags emitted by pptxgenjs@4.0.1 inside multi-run <a:p> paragraphs.
  for (const slidePath of Object.keys(zip.files).filter((p) =>
    /^ppt\/slides\/slide\d+\.xml$/.test(p)
  )) {
    const slideXml = await zip.file(slidePath)!.async('string');
    const seenIds = new Set<number>();
    let maxId = 0;
    for (const m of slideXml.matchAll(/<p:cNvPr\b[^>]*\bid="(\d+)"/g)) {
      const n = Number(m[1]);
      if (n > maxId) maxId = n;
    }
    let nextId = maxId + 1;
    let slideChanged = false;
    const fixedIdsXml = slideXml.replace(
      /(<p:cNvPr\b[^>]*\bid=")(\d+)(")/g,
      (full, prefix: string, idStr: string, suffix: string) => {
        const n = Number(idStr);
        if (!seenIds.has(n)) {
          seenIds.add(n);
          return full;
        }
        const replacementId = nextId++;
        seenIds.add(replacementId);
        slideChanged = true;
        return `${prefix}${replacementId}${suffix}`;
      }
    );
    const fixedSlideXml = fixedIdsXml.replace(
      /<a:p\b[^>]*>[\s\S]*?<\/a:p>/g,
      (paraXml) => {
        let seenPPr = false;
        return paraXml.replace(
          /<a:pPr\b[^>]*>[\s\S]*?<\/a:pPr>|<a:pPr\b[^>]*\/>/g,
          (pprTag) => {
            if (!seenPPr) {
              seenPPr = true;
              return pprTag;
            }
            slideChanged = true;
            return '';
          }
        );
      }
    );
    if (slideChanged) {
      zip.file(slidePath, fixedSlideXml);
      archiveModified = true;
    }
  }

  const finalBuffer = archiveModified
    ? ((await zip.generateAsync({
        type: 'arraybuffer',
        compression: 'DEFLATE',
      })) as ArrayBuffer)
    : rawBuffer;

  // Verify the exact bytes that will be saved/downloaded
  const verifiedZip = archiveModified ? await JSZip.loadAsync(finalBuffer) : zip;
  const allZipPaths = Object.keys(verifiedZip.files).filter(
    (p) => !verifiedZip.files[p].dir
  );

  const normalizeZipPath = (baseRelsPath: string, target: string): string => {
    if (target.startsWith('/')) {
      return target.slice(1);
    }
    const baseDir = baseRelsPath.replace(/(^|\/)_rels\/[^/]*\.rels$/, '$1');
    const parts = `${baseDir}${target}`.split('/');
    const resolved: string[] = [];
    for (const part of parts) {
      if (part === '..') resolved.pop();
      else if (part && part !== '.') resolved.push(part);
    }
    return resolved.join('/');
  };

  const assertXmlWellFormed = (xml: string, partPath: string): void => {
    if (
      /&(?!amp;|lt;|gt;|quot;|apos;|#\d+;|#x[0-9a-fA-F]+;)/.test(xml)
    ) {
      throw new Error(
        `PPTX check failed: unescaped '&' in ${partPath}. Export cancelled.`
      );
    }
    if (typeof DOMParser !== 'undefined') {
      const doc = new DOMParser().parseFromString(xml, 'application/xml');
      if (doc.getElementsByTagName('parsererror').length > 0) {
        throw new Error(
          `PPTX check failed: malformed XML in ${partPath}. Export cancelled.`
        );
      }
    }
  };

  // Check 1: Every XML and .rels part in the PPTX is well-formed
  for (const partPath of allZipPaths.filter(
    (p) => p.endsWith('.xml') || p.endsWith('.rels')
  )) {
    const xml = await verifiedZip.file(partPath)!.async('string');
    assertXmlWellFormed(xml, partPath);
  }

  // Check 2: [Content_Types].xml covers every chart and workbook and has no dead Overrides
  const finalCtXml = await verifiedZip
    .file('[Content_Types].xml')
    ?.async('string');
  if (!finalCtXml) {
    throw new Error(
      'PPTX check failed: [Content_Types].xml is missing. Export cancelled.'
    );
  }
  const ctOverrides = new Set<string>();
  for (const m of finalCtXml.matchAll(/<Override\b[^>]*PartName="([^"]+)"/g)) {
    const normalized = m[1].replace(/^\//, '');
    if (ctOverrides.has(normalized)) {
      throw new Error(
        `PPTX check failed: duplicate Content_Types override for ${normalized}. Export cancelled.`
      );
    }
    ctOverrides.add(normalized);
    if (!verifiedZip.file(normalized)) {
      throw new Error(
        `PPTX check failed: Content_Types references missing part ${normalized}. Export cancelled.`
      );
    }
  }
  const hasXlsxDefault =
    /<Default\b[^>]*Extension="xlsx"/i.test(finalCtXml);

  const chartPartsInZip = allZipPaths.filter(
    (p) => /^ppt\/charts\/chart\d+\.xml$/.test(p)
  );
  for (const cp of chartPartsInZip) {
    if (!ctOverrides.has(cp)) {
      throw new Error(
        `PPTX check failed: Content_Types missing chart part ${cp}. Export cancelled.`
      );
    }
  }
  const workbookPartsInZip = allZipPaths.filter(
    (p) => p.startsWith('ppt/embeddings/') && p.endsWith('.xlsx')
  );
  for (const wp of workbookPartsInZip) {
    if (!hasXlsxDefault && !ctOverrides.has(wp)) {
      throw new Error(
        `PPTX check failed: Content_Types missing workbook part ${wp}. Export cancelled.`
      );
    }
  }

  // Check 3: Every relationship target exists; no duplicate chart or workbook references
  const chartClaimedBy = new Map<string, string>();
  const workbookClaimedBy = new Map<string, string>();
  const slideChartRels = new Map<number, string[]>();

  for (const relsPath of allZipPaths.filter((p) => p.endsWith('.rels'))) {
    const relsXml = await verifiedZip.file(relsPath)!.async('string');
    const seenIds = new Set<string>();
    const slideMatch = /^ppt\/slides\/_rels\/slide(\d+)\.xml\.rels$/.exec(
      relsPath
    );
    const slideNum = slideMatch ? Number(slideMatch[1]) : null;
    const chartTargetsForSlide: string[] = [];

    for (const tagMatch of relsXml.matchAll(/<Relationship\b[^>]+>/g)) {
      const tag = tagMatch[0];
      const id = tag.match(/Id="([^"]+)"/)?.[1];
      const target = tag.match(/Target="([^"]+)"/)?.[1];
      const type = tag.match(/Type="([^"]+)"/)?.[1] ?? '';
      const targetMode = tag.match(/TargetMode="([^"]+)"/)?.[1];

      if (id) {
        if (seenIds.has(id)) {
          throw new Error(
            `PPTX check failed: duplicate relationship ID ${id} in ${relsPath}. Export cancelled.`
          );
        }
        seenIds.add(id);
      }
      if (!target || targetMode === 'External') continue;

      const resolved = normalizeZipPath(relsPath, target);
      if (!verifiedZip.file(resolved)) {
        throw new Error(
          `PPTX check failed: broken relationship target ${target} in ${relsPath}. Export cancelled.`
        );
      }

      if (type.endsWith('/chart')) {
        if (chartClaimedBy.has(resolved)) {
          throw new Error(
            `PPTX check failed: chart part ${resolved} referenced more than once. Export cancelled.`
          );
        }
        chartClaimedBy.set(resolved, relsPath);
        chartTargetsForSlide.push(resolved);
      }

      if (
        resolved.startsWith('ppt/embeddings/') &&
        resolved.endsWith('.xlsx')
      ) {
        if (workbookClaimedBy.has(resolved)) {
          throw new Error(
            `PPTX check failed: embedded workbook ${resolved} referenced more than once. Export cancelled.`
          );
        }
        workbookClaimedBy.set(resolved, relsPath);
      }
    }

    if (slideNum !== null) {
      slideChartRels.set(slideNum, chartTargetsForSlide);
    }
  }

  // Check 4: Per-slide shape ID uniqueness, shadow/corner/autofit validity, and valid PNG media
  for (const slidePath of allZipPaths.filter((p) =>
    /^ppt\/slides\/slide\d+\.xml$/.test(p)
  )) {
    const slideXml = await verifiedZip.file(slidePath)!.async('string');

    // Unique shape IDs per slide
    const shapeIds = new Set<string>();
    for (const m of slideXml.matchAll(/<p:cNvPr\b[^>]*id="([^"]+)"/g)) {
      if (shapeIds.has(m[1])) {
        throw new Error(
          `PPTX check failed: duplicate shape id ${m[1]} in ${slidePath}. Export cancelled.`
        );
      }
      shapeIds.add(m[1]);
    }

    // Valid rounded rectangle corner adjust values (0..50000)
    for (const m of slideXml.matchAll(
      /<a:gd\b[^>]*name="adj"[^>]*fmla="val\s+([^"]+)"/g
    )) {
      const valStr = m[1].trim();
      const valNum = Number(valStr);
      if (!/^\d+$/.test(valStr) || valNum < 0 || valNum > 50000) {
        throw new Error(
          `PPTX check failed: invalid rounded corner value (${valStr}) in ${slidePath}. Export cancelled.`
        );
      }
    }

    // Valid outer shadow values (plain non-negative integers in OOXML ranges, no scientific notation)
    for (const m of slideXml.matchAll(
      /<a:outerShdw\b([^>]*)>([\s\S]*?)<\/a:outerShdw>/g
    )) {
      const attrs = m[1];
      const inner = m[2];
      const blurStr = attrs.match(/\bblurRad="([^"]+)"/)?.[1];
      const distStr = attrs.match(/\bdist="([^"]+)"/)?.[1];
      const dirStr = attrs.match(/\bdir="([^"]+)"/)?.[1];
      const alphaStr = inner.match(/<a:alpha\b[^>]*val="([^"]+)"/)?.[1];
      const isValidInt = (s: string | undefined, max: number) =>
        s === undefined || (/^\d+$/.test(s) && Number(s) <= max);
      if (
        !isValidInt(blurStr, 2147483647) ||
        !isValidInt(distStr, 2147483647) ||
        !isValidInt(dirStr, 21599999) ||
        !isValidInt(alphaStr, 100000)
      ) {
        throw new Error(
          `PPTX check failed: invalid shadow attributes in ${slidePath}. Export cancelled.`
        );
      }
    }

    // Valid shrink-to-fit elements
    for (const m of slideXml.matchAll(/<a:normAutofit\b[^>]*>/g)) {
      if (/NaN|undefined|null/i.test(m[0])) {
        throw new Error(
          `PPTX check failed: invalid shrink-to-fit element in ${slidePath}. Export cancelled.`
        );
      }
    }

    // Valid paragraph property cardinality (at most one <a:pPr> per <a:p>)
    for (const pm of slideXml.matchAll(/<a:p\b[^>]*>[\s\S]*?<\/a:p>/g)) {
      const pprCount = [...pm[0].matchAll(/<a:pPr\b/g)].length;
      if (pprCount > 1) {
        throw new Error(
          `PPTX check failed: duplicate paragraph properties in ${slidePath}. Export cancelled.`
        );
      }
    }
  }

  for (const pngPath of allZipPaths.filter(
    (p) => p.startsWith('ppt/media/') && p.toLowerCase().endsWith('.png')
  )) {
    const bytes = await verifiedZip.file(pngPath)!.async('uint8array');
    const isPng =
      bytes.length >= 24 &&
      bytes[0] === 0x89 &&
      bytes[1] === 0x50 &&
      bytes[2] === 0x4e &&
      bytes[3] === 0x47 &&
      bytes[4] === 0x0d &&
      bytes[5] === 0x0a &&
      bytes[6] === 0x1a &&
      bytes[7] === 0x0a;
    if (!isPng) {
      throw new Error(
        `PPTX check failed: invalid PNG image data in ${pngPath}. Export cancelled.`
      );
    }
  }

  // Check 5: Settled Claim <c:dTable> exists ONLY on the Settled Claim chart(s)
  // found via slide relationships, placed after the last axis and before spPr/extLst
  const expectedSettledChartPaths = new Set<string>();
  if (hasSlide3ExcelChart) {
    if (summaryResult.inserted && summaryResult.slideNumber !== undefined) {
      const sTargets = slideChartRels.get(summaryResult.slideNumber) ?? [];
      if (!summaryResult.settledClaimChartTarget) {
        throw new Error(
          `${tabTitle} Chart 2 verification failed: summary slide Settled Claim relationship missing. Export cancelled.`
        );
      }
      const wantedPath = normalizeZipPath(
        `ppt/slides/_rels/slide${summaryResult.slideNumber}.xml.rels`,
        summaryResult.settledClaimChartTarget
      );
      if (!sTargets.includes(wantedPath)) {
        throw new Error(
          `${tabTitle} Chart 2 verification failed: summary slide Settled Claim chart not linked in slide ${summaryResult.slideNumber} relationships. Export cancelled.`
        );
      }
      expectedSettledChartPaths.add(wantedPath);
    }

    if (!skipDuplicateChartSlides) {
      const baseSettledSlideNum = KEEP_TITLE_SLIDE ? 3 : 2;
      const standaloneSettledSlideNum =
        summaryResult.inserted &&
        summaryResult.slideNumber !== undefined &&
        summaryResult.slideNumber <= baseSettledSlideNum
          ? baseSettledSlideNum + 1
          : baseSettledSlideNum;
      const standaloneTargets =
        slideChartRels.get(standaloneSettledSlideNum) ?? [];
      if (standaloneTargets.length !== 1) {
        throw new Error(
          `${tabTitle} Chart 2 verification failed: slide ${standaloneSettledSlideNum} chart relationship missing. Export cancelled.`
        );
      }
      expectedSettledChartPaths.add(standaloneTargets[0]);
    }
  }

  for (const chartPath of chartPartsInZip) {
    const chartXml = await verifiedZip.file(chartPath)!.async('string');

    // No empty, NaN, undefined or literal null values in any chart cache
    for (const vMatch of chartXml.matchAll(/<c:v>([\s\S]*?)<\/c:v>/g)) {
      const val = vMatch[1].trim();
      if (
        val === '' ||
        val === 'NaN' ||
        val === 'undefined' ||
        val === 'null'
      ) {
        throw new Error(
          `PPTX check failed: invalid chart value "${val}" in ${chartPath}. Export cancelled.`
        );
      }
    }
    if (/\bNaN\b|\bundefined\b/.test(chartXml)) {
      throw new Error(
        `PPTX check failed: invalid numeric token in ${chartPath}. Export cancelled.`
      );
    }

    const dTableMatches = [...chartXml.matchAll(/<c:dTable\b/g)];
    if (expectedSettledChartPaths.has(chartPath)) {
      if (dTableMatches.length !== 1) {
        throw new Error(
          `${tabTitle} Chart 2 verification failed: expected exactly 1 c:dTable in ${chartPath}, found ${dTableMatches.length}. Export cancelled.`
        );
      }
      verifySettledClaimSlide3ChartXml(chartXml, tabTitle);

      // Verify OOXML plotArea element order: after last axis, before plotArea spPr and extLst
      const plotArea =
        chartXml.match(/<c:plotArea\b[^>]*>([\s\S]*?)<\/c:plotArea>/)?.[1] ?? '';
      const dTablePos = plotArea.indexOf('<c:dTable');
      const dTableEnd = plotArea.indexOf('</c:dTable>');
      const lastAxisEnd = Math.max(
        plotArea.lastIndexOf('</c:valAx>'),
        plotArea.lastIndexOf('</c:catAx>'),
        plotArea.lastIndexOf('</c:dateAx>'),
        plotArea.lastIndexOf('</c:serAx>')
      );
      if (dTablePos === -1 || lastAxisEnd === -1 || dTablePos < lastAxisEnd) {
        throw new Error(
          `${tabTitle} Chart 2 verification failed: c:dTable placed before axis in ${chartPath}. Export cancelled.`
        );
      }
      const afterLastAxis = plotArea.slice(lastAxisEnd);
      const dTableRelPos = afterLastAxis.indexOf('<c:dTable');
      const dTableRelEnd = afterLastAxis.indexOf('</c:dTable>');
      const afterDTable =
        dTableRelEnd !== -1 ? afterLastAxis.slice(dTableRelEnd) : '';
      const spPrBeforeDTable = afterLastAxis
        .slice(0, dTableRelPos)
        .includes('<c:spPr');
      const extLstBeforeDTable = afterLastAxis
        .slice(0, dTableRelPos)
        .includes('<c:extLst');
      if (
        dTableEnd === -1 ||
        spPrBeforeDTable ||
        extLstBeforeDTable ||
        afterDTable.includes('</c:valAx>') ||
        afterDTable.includes('</c:catAx>')
      ) {
        throw new Error(
          `${tabTitle} Chart 2 verification failed: c:dTable out of OOXML plotArea order in ${chartPath}. Export cancelled.`
        );
      }
    } else if (dTableMatches.length > 0) {
      throw new Error(
        `PPTX check failed: unexpected c:dTable in non-Settled-Claim chart ${chartPath}. Export cancelled.`
      );
    }
  }

  // Check 6: Embedded workbook XMLs are well-formed with no NaN/undefined/null/empty <v> cells
  for (const wp of workbookPartsInZip) {
    const xlsxBytes = await verifiedZip.file(wp)!.async('uint8array');
    const xlsxZip = await JSZip.loadAsync(xlsxBytes);
    for (const innerPath of Object.keys(xlsxZip.files).filter(
      (p) => !xlsxZip.files[p].dir && (p.endsWith('.xml') || p.endsWith('.rels'))
    )) {
      const innerXml = await xlsxZip.file(innerPath)!.async('string');
      assertXmlWellFormed(innerXml, `${wp}!${innerPath}`);
      if (innerPath.startsWith('xl/worksheets/')) {
        for (const vm of innerXml.matchAll(/<v>([\s\S]*?)<\/v>/g)) {
          const val = vm[1].trim();
          if (
            val === '' ||
            val === 'NaN' ||
            val === 'undefined' ||
            val === 'null'
          ) {
            throw new Error(
              `PPTX check failed: invalid workbook cell value "${val}" in ${wp}!${innerPath}. Export cancelled.`
            );
          }
        }
      }
    }
  }

  // Write/download the exact verified buffer (never calls pptx.write() a second time)
  if (typeof document !== 'undefined') {
    downloadPptxArrayBuffer(finalBuffer, fileName);
  } else {
    const nodeFsSpecifier = ['node', 'fs'].join(':');
    const fsMod = (await import(/* @vite-ignore */ nodeFsSpecifier)) as {
      writeFileSync: (path: string, data: Uint8Array) => void;
    };
    fsMod.writeFileSync(fileName, new Uint8Array(finalBuffer));
  }

  const combinedWarning = [summaryResult.warning, settlementWarning]
    .filter((w): w is string => Boolean(w && w.trim()))
    .join(' | ');

  return combinedWarning ? { warning: combinedWarning } : undefined;
}
