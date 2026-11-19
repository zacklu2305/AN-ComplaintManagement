import { MONTH_LABELS, UI_TEXT } from '../config';
import type {
  AdhesivesChart2Data,
  FinishesChart2Data,
} from '../components/DashboardTab';
import type { DashboardSlicerState } from '../types';
import { formatEur } from './dataProcessing';

// ============================================================================
// SAFETY SWITCH — set to false to hide Export PPTX everywhere
// ============================================================================
export const PPTX_EXPORT_ENABLED = true;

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
const FINISHES_CHART2_PPTX_COLORS: Record<string, string> = {
  CR: '005192',
  FD: 'E0457A',
  ZZRE: '542C97',
  None: '008BC5',
};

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
): Promise<void> {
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
  {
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

  // ============================================================================
  // SLIDE 2: Chart 1 — Complaint in CRM YTD (clustered columns)
  // ============================================================================
  {
    const slide = pptx.addSlide();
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
    const slide = pptx.addSlide();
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

      const activeTypes =
        finishesData.data.length > 0
          ? finishesData.types.filter((sType) =>
              finishesData.data.some(
                (d) => Math.abs(Number(d[sType] ?? 0)) > 0.0001
              )
            )
          : [];

      if (finishesData.data.length > 0 && activeTypes.length > 0) {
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

        const seriesData = activeTypes.map((sType) => ({
          name: sType,
          labels,
          values: data.map((d) => Number(d[sType] ?? 0)),
        }));
        const chartColors = activeTypes.map((sType) => {
          const fixedHex = FINISHES_CHART2_PPTX_COLORS[sType];
          if (!fixedHex) {
            throw new Error(
              `Unexpected settlement type "${sType}" in Wood Finishes Chart 2. Export stopped.`
            );
          }
          return fixedHex;
        });

        addSettledClaimExcelChart(seriesData, chartColors, labels.length);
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
    const slide = pptx.addSlide();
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
    }
  }

  if (hasSlide3ExcelChart) {
    // Pre-download verification of Slide 3 chart XML (lazy-loads JSZip only on click)
    const buffer = (await pptx.write({
      outputType: 'arraybuffer',
    })) as ArrayBuffer;
    const JSZipMod = await import('jszip');
    const JSZip = JSZipMod.default;
    const zip = await JSZip.loadAsync(buffer);

    const slide3RelsXml = await zip
      .file('ppt/slides/_rels/slide3.xml.rels')
      ?.async('string');
    if (!slide3RelsXml) {
      throw new Error(
        `${tabTitle} Chart 2 verification failed: slide 3 relationships not found. Export cancelled.`
      );
    }

    const chartRelMatch = slide3RelsXml.match(
      /<Relationship[^>]+Type="http:\/\/schemas\.openxmlformats\.org\/officeDocument\/2006\/relationships\/chart"[^>]+Target="([^"]+)"/
    );
    const chartRelMatchAlt = !chartRelMatch
      ? slide3RelsXml.match(
          /<Relationship[^>]+Target="([^"]+)"[^>]+Type="http:\/\/schemas\.openxmlformats\.org\/officeDocument\/2006\/relationships\/chart"/
        )
      : null;
    const chartTarget = chartRelMatch?.[1] ?? chartRelMatchAlt?.[1];
    if (!chartTarget) {
      throw new Error(
        `${tabTitle} Chart 2 verification failed: slide 3 chart reference not found. Export cancelled.`
      );
    }

    const chartZipPath = chartTarget
      .replace(/^\//, '')
      .replace(/^\.\.\//, 'ppt/');
    const slide3ChartXml = await zip.file(chartZipPath)?.async('string');
    if (!slide3ChartXml) {
      throw new Error(
        `${tabTitle} Chart 2 verification failed: ${chartZipPath} missing from archive. Export cancelled.`
      );
    }

    verifySettledClaimSlide3ChartXml(slide3ChartXml, tabTitle);

    if (typeof document !== 'undefined') {
      downloadPptxArrayBuffer(buffer, fileName);
    } else {
      await pptx.writeFile({ fileName });
    }
    return;
  }

  await pptx.writeFile({ fileName });
}
