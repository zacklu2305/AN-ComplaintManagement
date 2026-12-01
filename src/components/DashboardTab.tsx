import {
  useEffect,
  useLayoutEffect,
  useMemo,
  useRef,
  useState,
  type ReactNode,
} from 'react';
import { createPortal } from 'react-dom';
import {
  Bar,
  BarChart,
  CartesianGrid,
  LabelList,
  Legend,
  ReferenceLine,
  ResponsiveContainer,
  Tooltip,
  XAxis,
  YAxis,
} from 'recharts';
import {
  ADHESIVES_CHART1_COUNTRY_ORDER,
  AGING_BUCKETS,
  CHART_SERIES_PALETTE,
  MONTH_LABELS,
  SETTINGS,
  SHARED_CHART_STYLE,
  UI_TEXT,
  getChartPaletteColor,
} from '../config';
import type { DashboardSlicerState, ProcessedRow } from '../types';
import {
  displayOrBlank,
  formatEur,
  formatInteger,
  formatMonthAxisLabel,
  formatPercent,
} from '../utils/dataProcessing';
import {
  SETTLEMENT_NOTE_HOVER,
  SETTLEMENT_SD_ENABLED,
  SETTLEMENT_SHOW_NONE,
  SETTLEMENT_TYPE_DEFINITIONS,
  getAdhesivesChart2TypeOrder,
  getFinishesChart2ColorMap,
  getFinishesChart2StackOrder,
  getFinishesChart2TableOrder,
  getSettlementTypeMeaning,
  isKnownSettlementType,
} from '../utils/settlementTypes';
import { ExportPptxButton } from './ExportPptxButton';

// ============================================================================
// SAFETY SWITCH — Wood Finishes Chart 3 ("Ages of Open Case in Days")
// When true: matches Excel pivot columns (1~10, 11~20, 21~30, 31~60, 60+, Case Closed)
//            and hides empty columns on Wood Finishes only.
// When false: Wood Finishes Chart 3 behaves identically to the previous version.
// ============================================================================
export const AGING_CHART_MATCH_EXCEL = true;

const FINISHES_CASE_CLOSED_BUCKET = 'Case Closed' as const;
const FINISHES_AGING_BUCKETS_EXCEL = [
  ...AGING_BUCKETS,
  FINISHES_CASE_CLOSED_BUCKET,
] as const;

function getFinishesExcelAgingBucket(row: ProcessedRow): string {
  if (row.isClosed) return FINISHES_CASE_CLOSED_BUCKET;
  return row.agingBucket;
}

interface DashboardTabProps {
  segmentKey: 'Finishes' | 'Adhesives';
  allRows: ProcessedRow[];
  datasetLatestYear: number | null;
  updatedAt?: string;
}

function sortWithBlankLast(values: string[]): string[] {
  const blank = UI_TEXT.app.blankValue;
  return [...values].sort((a, b) => {
    if (a === blank && b !== blank) return 1;
    if (b === blank && a !== blank) return -1;
    return a.localeCompare(b);
  });
}

function sortRegions(values: string[]): string[] {
  const order = ['North Asia', 'South Asia'];
  const blank = UI_TEXT.app.blankValue;
  return [...values].sort((a, b) => {
    if (a === blank && b !== blank) return 1;
    if (b === blank && a !== blank) return -1;
    const ia = order.indexOf(a);
    const ib = order.indexOf(b);
    if (ia !== -1 && ib !== -1) return ia - ib;
    if (ia !== -1) return -1;
    if (ib !== -1) return 1;
    return a.localeCompare(b);
  });
}

function sortSettlementTypes(values: string[]): string[] {
  const priority = ['CR', 'FD', 'ZZRE'];
  const blank = UI_TEXT.app.blankValue;
  return [...values].sort((a, b) => {
    if (a === blank && b !== blank) return 1;
    if (b === blank && a !== blank) return -1;
    const ia = priority.indexOf(a);
    const ib = priority.indexOf(b);
    if (ia !== -1 && ib !== -1) return ia - ib;
    if (ia !== -1) return -1;
    if (ib !== -1) return 1;
    return a.localeCompare(b);
  });
}

// Wood Finishes Chart 2 ("Settled Claim in CRM YTD (EUR)") Excel-style config
// Used ONLY by Wood Finishes Chart 2; Wood Adhesives Chart 2 is untouched.
const FINISHES_CHART2_COLORS: Record<string, string> = getFinishesChart2ColorMap();
const FINISHES_CHART2_Y_AXIS_WIDTH = 76;
const FINISHES_CHART2_MIN_COL_WIDTH = 56;

export function computeFinishesChart2Data(
  charts12Rows: ProcessedRow[],
  isMultiYear: boolean,
  sdEnabled: boolean = SETTLEMENT_SD_ENABLED
) {
  const typesPresent = new Set<string>();
  let hasNonZeroNone = false;

  const comboMap = new Map<
    string,
    { year: number; month: number; groupName: string; byType: Map<string, number> }
  >();

  for (const r of charts12Rows) {
    if (r.createdYear === null || r.createdMonth === null) continue;
    const trimmedType = r.settlementType.trim();
    if (trimmedType === '' && r.settlementEur === 0) continue;

    const groupName = displayOrBlank(r.region);
    const sType = trimmedType === '' ? 'None' : trimmedType;
    if (!SETTLEMENT_SHOW_NONE && sType === 'None') continue;
    typesPresent.add(sType);

    const comboKey = `${r.createdYear}-${String(r.createdMonth).padStart(2, '0')}::${groupName}`;
    let entry = comboMap.get(comboKey);
    if (!entry) {
      entry = {
        year: r.createdYear,
        month: r.createdMonth,
        groupName,
        byType: new Map(),
      };
      comboMap.set(comboKey, entry);
    }
    entry.byType.set(sType, (entry.byType.get(sType) ?? 0) + r.settlementEur);
  }

  const entries = Array.from(comboMap.values()).sort((a, b) => {
    if (a.year !== b.year) return a.year - b.year;
    if (a.month !== b.month) return a.month - b.month;
    return sortRegions([a.groupName, b.groupName])[0] === a.groupName ? -1 : 1;
  });

  for (const entry of entries) {
    const noneVal = entry.byType.get('None') ?? 0;
    if (Math.abs(noneVal) > 0.0001) {
      hasNonZeroNone = true;
      break;
    }
  }

  const stackOrder = getFinishesChart2StackOrder(sdEnabled, SETTLEMENT_SHOW_NONE);
  const tableOrder = getFinishesChart2TableOrder(sdEnabled, SETTLEMENT_SHOW_NONE);
  const types = stackOrder.filter((t) => {
    if (t === 'None') return hasNonZeroNone;
    if (!typesPresent.has(t)) return false;
    if (sdEnabled) {
      return entries.some((e) => Math.abs(e.byType.get(t) ?? 0) > 0.0001);
    }
    return true;
  });
  const tableTypes = tableOrder.filter((t) => types.includes(t));

  const colorMap = new Map<string, string>(
    Object.entries(getFinishesChart2ColorMap(sdEnabled))
  );

  const topSeriesByIndex: string[] = [];
  const monthBoundaryKeys: string[] = [];
  const monthStartFlags: boolean[] = [];

  const data = entries.map((entry, idx) => {
    const mShort = MONTH_LABELS[entry.month - 1] ?? String(entry.month);
    const mLabel = formatMonthAxisLabel(entry.year, entry.month, isMultiYear);
    const colKey = `${entry.year}-${String(entry.month).padStart(2, '0')}-${entry.groupName}`;
    const isNewMonth =
      idx > 0 &&
      (entry.year !== entries[idx - 1].year ||
        entry.month !== entries[idx - 1].month);
    monthStartFlags.push(isNewMonth);
    if (isNewMonth) {
      monthBoundaryKeys.push(colKey);
    }

    const datum: Record<string, string | number> = {
      colKey,
      label: `${mLabel} / ${entry.groupName}`,
      __tooltipLabel: `${entry.year} ${mShort} / ${entry.groupName}`,
    };
    let topSeries = '';
    for (const t of types) {
      const rawVal = entry.byType.get(t) ?? 0;
      const rounded = Number(rawVal.toFixed(2));
      datum[t] = rounded;
      if (rounded > 0) {
        topSeries = t;
      }
    }
    topSeriesByIndex.push(topSeries);
    return datum;
  });

  // Group consecutive columns into Month spans and Year spans for the 3-level axis
  const monthGroups: {
    key: string;
    year: number;
    month: number;
    label: string;
    colSpan: number;
    isNewMonth: boolean;
  }[] = [];
  for (let i = 0; i < entries.length; i++) {
    const e = entries[i];
    const prev = monthGroups[monthGroups.length - 1];
    if (prev && prev.year === e.year && prev.month === e.month) {
      prev.colSpan++;
    } else {
      monthGroups.push({
        key: `${e.year}-${e.month}`,
        year: e.year,
        month: e.month,
        label: MONTH_LABELS[e.month - 1] ?? String(e.month),
        colSpan: 1,
        isNewMonth: monthGroups.length > 0,
      });
    }
  }

  const yearGroups: { year: number; colSpan: number; isNewYear: boolean }[] = [];
  for (let i = 0; i < entries.length; i++) {
    const e = entries[i];
    const prev = yearGroups[yearGroups.length - 1];
    if (prev && prev.year === e.year) {
      prev.colSpan++;
    } else {
      yearGroups.push({
        year: e.year,
        colSpan: 1,
        isNewYear: yearGroups.length > 0,
      });
    }
  }

  return {
    data,
    entries,
    types: [...types],
    tableTypes: [...tableTypes],
    colorMap,
    topSeriesByIndex,
    monthBoundaryKeys,
    monthStartFlags,
    monthGroups,
    yearGroups,
  };
}

export type FinishesChart2Data = ReturnType<typeof computeFinishesChart2Data>;

// Wood Adhesives Chart 2 ("Settled Claim in CRM YTD (EUR)") Excel-style config
// Used ONLY by Wood Adhesives Chart 2; Wood Finishes Chart 2 is untouched.
const ADHESIVES_CHART2_Y_AXIS_WIDTH = 150;
const ADHESIVES_CHART2_MIN_COL_WIDTH = 56;

function getAdhesivesChart2Color(index: number): string {
  const safeIndex = Math.max(0, Math.floor(index));
  const hex = CHART_SERIES_PALETTE[safeIndex % CHART_SERIES_PALETTE.length];
  if (safeIndex < CHART_SERIES_PALETTE.length) {
    return hex;
  }
  const r = parseInt(hex.slice(1, 3), 16);
  const g = parseInt(hex.slice(3, 5), 16);
  const b = parseInt(hex.slice(5, 7), 16);
  const alpha = safeIndex < CHART_SERIES_PALETTE.length * 2 ? 0.6 : 0.35;
  return `rgba(${r}, ${g}, ${b}, ${alpha})`;
}

function compareAdhesivesSeriesMeta(
  a: { country: string; sType: string },
  b: { country: string; sType: string },
  typeOrder: readonly string[]
): number {
  const blank = UI_TEXT.app.blankValue;
  if (a.country !== b.country) {
    if (a.country === blank) return 1;
    if (b.country === blank) return -1;
    return a.country.localeCompare(b.country);
  }
  const ia = typeOrder.indexOf(a.sType);
  const ib = typeOrder.indexOf(b.sType);
  if (ia !== -1 && ib !== -1) return ia - ib;
  if (ia !== -1) return -1;
  if (ib !== -1) return 1;
  return a.sType.localeCompare(b.sType);
}

export function computeAdhesivesChart2Data(
  charts12Rows: ProcessedRow[],
  allSegmentRows: ProcessedRow[],
  sdEnabled: boolean = SETTLEMENT_SD_ENABLED
) {
  const typeOrder = getAdhesivesChart2TypeOrder(sdEnabled, SETTLEMENT_SHOW_NONE);

  // 1. Build fixed color map from ALL Wood Adhesives rows (ignoring slicers, still excluding
  //    Cameroon, Australia, New Zealand via segmentRows) so colors never shift when sliced.
  const allSeriesMeta = new Map<string, { country: string; sType: string }>();
  for (const r of allSegmentRows) {
    if (r.createdYear === null || r.createdMonth === null) continue;
    const trimmedType = r.settlementType.trim();
    if (trimmedType === '' && r.settlementEur === 0) continue;

    const country = displayOrBlank(r.country);
    const sType = trimmedType === '' ? 'None' : trimmedType;
    if (!SETTLEMENT_SHOW_NONE && sType === 'None') continue;
    const seriesKey = `${country} - ${sType}`;
    if (!allSeriesMeta.has(seriesKey)) {
      allSeriesMeta.set(seriesKey, { country, sType });
    }
  }

  const allSeriesOrdered = Array.from(allSeriesMeta.entries())
    .sort(([, a], [, b]) => compareAdhesivesSeriesMeta(a, b, typeOrder))
    .map(([key]) => key);

  const colorMap = new Map<string, string>();
  allSeriesOrdered.forEach((key, idx) => {
    colorMap.set(key, getAdhesivesChart2Color(idx));
  });

  // 2. Aggregate current slicer-filtered rows by Year + Month and "Country - Type"
  const monthMap = new Map<
    number,
    { year: number; month: number; bySeries: Map<string, number> }
  >();
  const presentMeta = new Map<string, { country: string; sType: string }>();

  for (const r of charts12Rows) {
    if (r.createdYear === null || r.createdMonth === null) continue;
    const trimmedType = r.settlementType.trim();
    if (trimmedType === '' && r.settlementEur === 0) continue;

    const country = displayOrBlank(r.country);
    const sType = trimmedType === '' ? 'None' : trimmedType;
    if (!SETTLEMENT_SHOW_NONE && sType === 'None') continue;
    const seriesKey = `${country} - ${sType}`;
    if (!presentMeta.has(seriesKey)) {
      presentMeta.set(seriesKey, { country, sType });
    }

    const ymKey = r.createdYear * 100 + r.createdMonth;
    let entry = monthMap.get(ymKey);
    if (!entry) {
      entry = {
        year: r.createdYear,
        month: r.createdMonth,
        bySeries: new Map(),
      };
      monthMap.set(ymKey, entry);
    }
    entry.bySeries.set(
      seriesKey,
      (entry.bySeries.get(seriesKey) ?? 0) + r.settlementEur
    );
  }

  const rawEntries = Array.from(monthMap.values()).sort((a, b) => {
    if (a.year !== b.year) return a.year - b.year;
    return a.month - b.month;
  });

  // Keep only series with a non-zero value for the current selection, ordered bottom-to-top
  const seriesList = Array.from(presentMeta.entries())
    .filter(([seriesKey]) =>
      rawEntries.some(
        (e) => Math.abs(e.bySeries.get(seriesKey) ?? 0) > 0.0001
      )
    )
    .sort(([, a], [, b]) => compareAdhesivesSeriesMeta(a, b, typeOrder))
    .map(([key]) => key);

  // Keep only month columns that have non-zero settlement data
  const entries = rawEntries.filter((e) =>
    seriesList.some((s) => Math.abs(e.bySeries.get(s) ?? 0) > 0.0001)
  );

  // Data table rows: reverse of stack order (topmost series first, bottommost series last)
  const tableSeries = [...seriesList].reverse();

  const topSeriesByIndex: string[] = [];
  const monthBoundaryKeys: string[] = [];
  const monthStartFlags: boolean[] = [];

  const data = entries.map((entry, idx) => {
    const mShort = MONTH_LABELS[entry.month - 1] ?? String(entry.month);
    const colKey = `${entry.year}-${String(entry.month).padStart(2, '0')}`;
    const isNewMonth = idx > 0;
    monthStartFlags.push(isNewMonth);
    if (isNewMonth) {
      monthBoundaryKeys.push(colKey);
    }

    const datum: Record<string, string | number> = {
      colKey,
      label: `${mShort} ${entry.year}`,
      __tooltipLabel: `${entry.year} ${mShort}`,
    };
    let topSeries = '';
    for (const s of seriesList) {
      const rawVal = entry.bySeries.get(s) ?? 0;
      const rounded = Number(rawVal.toFixed(2));
      datum[s] = rounded;
      if (rounded > 0) {
        topSeries = s;
      }
    }
    topSeriesByIndex.push(topSeries);
    return datum;
  });

  const monthGroups = entries.map((entry, idx) => ({
    key: `${entry.year}-${entry.month}`,
    year: entry.year,
    month: entry.month,
    label: MONTH_LABELS[entry.month - 1] ?? String(entry.month),
    colSpan: 1,
    isNewMonth: idx > 0,
  }));

  const yearGroups: { year: number; colSpan: number; isNewYear: boolean }[] = [];
  for (let i = 0; i < entries.length; i++) {
    const e = entries[i];
    const prev = yearGroups[yearGroups.length - 1];
    if (prev && prev.year === e.year) {
      prev.colSpan++;
    } else {
      yearGroups.push({
        year: e.year,
        colSpan: 1,
        isNewYear: yearGroups.length > 0,
      });
    }
  }

  return {
    data,
    entries,
    seriesList,
    tableSeries,
    colorMap,
    topSeriesByIndex,
    monthBoundaryKeys,
    monthStartFlags,
    monthGroups,
    yearGroups,
  };
}

export type AdhesivesChart2Data = ReturnType<typeof computeAdhesivesChart2Data>;

// Wood Finishes Chart 3 ("Ages of Open Case in Days") Excel-matching column builder
// Used ONLY on Wood Finishes when AGING_CHART_MATCH_EXCEL === true; Wood Adhesives is untouched.
export function computeFinishesChart3ExcelData(
  chart3Rows: ProcessedRow[],
  selectedAgingBuckets: string[]
) {
  const candidateBuckets =
    selectedAgingBuckets.length > 0
      ? FINISHES_AGING_BUCKETS_EXCEL.filter((b) =>
          selectedAgingBuckets.includes(b)
        )
      : [...FINISHES_AGING_BUCKETS_EXCEL];

  const seriesPresent = new Set<string>();
  const bucketMap = new Map<string, Map<string, Set<string>>>();
  for (const b of candidateBuckets) {
    bucketMap.set(b, new Map());
  }

  for (const r of chart3Rows) {
    const bucket = getFinishesExcelAgingBucket(r);
    const regMap = bucketMap.get(bucket);
    if (!regMap) continue;
    const seriesKey = displayOrBlank(r.region);
    seriesPresent.add(seriesKey);

    let caseSet = regMap.get(seriesKey);
    if (!caseSet) {
      caseSet = new Set();
      regMap.set(seriesKey, caseSet);
    }
    caseSet.add(r.caseNo || `__row_${r.rowIndex}`);
  }

  const seriesList = sortRegions(Array.from(seriesPresent));

  // Keep only columns with at least one distinct case after current filters
  const nonEmptyBuckets = candidateBuckets.filter((bucket) => {
    const sMap = bucketMap.get(bucket);
    if (!sMap) return false;
    for (const s of seriesList) {
      if ((sMap.get(s)?.size ?? 0) > 0) return true;
    }
    return false;
  });

  let grandTotalOpen = 0;
  const countArraysBySeries: Record<string, number[]> = {};
  for (const s of seriesList) countArraysBySeries[s] = [];
  const totalsCount: number[] = [];

  const data = nonEmptyBuckets.map((bucket) => {
    const sMap = bucketMap.get(bucket)!;
    const datum: Record<string, string | number> = { label: bucket };

    let bucketTotal = 0;
    const counts: Record<string, number> = {};
    for (const s of seriesList) {
      const cnt = sMap.get(s)?.size ?? 0;
      counts[s] = cnt;
      bucketTotal += cnt;
    }

    grandTotalOpen += bucketTotal;
    totalsCount.push(bucketTotal);

    for (const s of seriesList) {
      const cnt = counts[s];
      countArraysBySeries[s].push(cnt);
      datum[`__cnt_${s}`] = cnt;
      datum[s] =
        bucketTotal > 0 ? Number(((cnt / bucketTotal) * 100).toFixed(2)) : 0;
    }

    return datum;
  });

  return {
    data,
    seriesList,
    grandTotalOpen,
    countArraysBySeries,
    totalsCount,
  };
}

interface CustomTooltipPayloadItem {
  name?: string;
  value?: number;
  color?: string;
  payload?: Record<string, unknown>;
}

interface CustomTooltipProps {
  active?: boolean;
  label?: string;
  payload?: CustomTooltipPayloadItem[];
  mode: 'count' | 'countStacked' | 'eur' | 'aging100' | 'agingCount';
}

function ChartTooltip({ active, label, payload, mode }: CustomTooltipProps) {
  if (!active || !payload || payload.length === 0) return null;

  const nonZero = payload.filter((entry) => Number(entry.value ?? 0) !== 0);
  if (nonZero.length === 0) return null;

  const rawPayload = nonZero[0]?.payload ?? {};
  const headerLabel =
    typeof rawPayload.__tooltipLabel === 'string'
      ? rawPayload.__tooltipLabel
      : label;
  const totalValue = nonZero.reduce((acc, item) => {
    if (mode === 'aging100') {
      const name = String(item.name ?? '');
      return acc + Number(rawPayload[`__cnt_${name}`] ?? 0);
    }
    return acc + Number(item.value ?? 0);
  }, 0);

  return (
    <div className="rounded-[16px] bg-white/[0.96] px-3.5 py-2.5 shadow-[0_8px_24px_rgba(0,0,0,0.14)] border border-black/[0.08] text-[12px] min-w-[176px]">
      <div className="font-semibold text-[#1d1d1f] mb-1.5 pb-1 border-b border-black/[0.06]">
        {headerLabel}
      </div>
      <div className="space-y-1">
        {nonZero.map((entry) => {
          const val = Number(entry.value ?? 0);
          const name = String(entry.name ?? '');
          let formatted = '';
          if (mode === 'count' || mode === 'countStacked' || mode === 'agingCount') {
            formatted = formatInteger(val);
          } else if (mode === 'eur') {
            formatted = `${formatEur(val, 2)} EUR`;
          } else {
            const cnt = Number(rawPayload[`__cnt_${name}`] ?? 0);
            formatted = `${formatInteger(cnt)} (${formatPercent(val, 1)})`;
          }

          return (
            <div key={name} className="flex items-center justify-between gap-4">
              <span className="flex items-center gap-1.5 text-[#1d1d1f] truncate">
                <span
                  className="h-2.5 w-2.5 shrink-0 rounded-[3px]"
                  style={{ backgroundColor: entry.color }}
                />
                <span className="truncate">{name}</span>
              </span>
              <span className="font-mono-num font-medium text-[#1d1d1f] whitespace-nowrap">
                {formatted}
              </span>
            </div>
          );
        })}
      </div>
      {(nonZero.length > 1 || mode === 'countStacked') && (
        <div className="mt-1.5 pt-1.5 border-t border-black/[0.06] flex items-center justify-between gap-4 font-semibold text-[#1d1d1f]">
          <span>{UI_TEXT.charts.totalLabel}</span>
          <span className="font-mono-num whitespace-nowrap">
            {mode === 'eur'
              ? `${formatEur(totalValue, 2)} EUR`
              : formatInteger(totalValue)}
          </span>
        </div>
      )}
    </div>
  );
}

interface StackedTotalLabelProps {
  x?: number | string;
  y?: number | string;
  width?: number | string;
  index?: number;
  totals: number[];
  formatter: (v: number) => string;
}

function StackedTopTotalLabel({
  x = 0,
  y = 0,
  width = 0,
  index = 0,
  totals,
  formatter,
}: StackedTotalLabelProps) {
  const total = totals[index] ?? 0;
  if (!total || Math.abs(total) < 0.0001) return null;
  const cx = Number(x) + Number(width) / 2;
  const cy = Number(y) - 6;
  return (
    <text
      x={cx}
      y={cy}
      textAnchor="middle"
      fill={SHARED_CHART_STYLE.topLabelStyle.fill}
      fontSize={SHARED_CHART_STYLE.topLabelStyle.fontSize}
      fontWeight={SHARED_CHART_STYLE.topLabelStyle.fontWeight}
      className="font-mono-num"
    >
      {formatter(total)}
    </text>
  );
}

interface InsideSegmentLabelProps {
  x?: number | string;
  y?: number | string;
  width?: number | string;
  height?: number | string;
  value?: unknown;
  index?: number;
  overrideCounts?: number[];
  formatter: (v: number) => string;
}

function InsideSegmentLabel({
  x = 0,
  y = 0,
  width = 0,
  height = 0,
  value = 0,
  index = 0,
  overrideCounts,
  formatter,
}: InsideSegmentLabelProps) {
  const num = overrideCounts ? overrideCounts[index] ?? 0 : Number(value);
  const h = Number(height);
  const w = Number(width);
  if (!num || Math.abs(num) < 0.0001 || h < 16 || w < 22) return null;
  return (
    <text
      x={Number(x) + w / 2}
      y={Number(y) + h / 2 + 4}
      textAnchor="middle"
      fill="#ffffff"
      fontSize={10}
      fontWeight={600}
      style={{ textShadow: '0 1px 2px rgba(0, 0, 0, 0.28)' }}
      className="font-mono-num pointer-events-none"
    >
      {formatter(num)}
    </text>
  );
}

interface StackedBarSegmentShapeProps {
  x?: number;
  y?: number;
  width?: number;
  height?: number;
  fill?: string;
  index?: number;
  seriesKey: string;
  topSeriesByIndex: string[];
}

function StackedBarSegmentShape({
  x = 0,
  y = 0,
  width = 0,
  height = 0,
  fill = CHART_SERIES_PALETTE[0],
  index = 0,
  seriesKey,
  topSeriesByIndex,
}: StackedBarSegmentShapeProps) {
  if (width <= 0 || height <= 0) return null;
  const isTopVisible = topSeriesByIndex[index] === seriesKey;
  if (!isTopVisible) {
    return <rect x={x} y={y} width={width} height={height} fill={fill} />;
  }
  const r = Math.min(SHARED_CHART_STYLE.barRadiusTop[0], width / 2, height);
  const d = [
    `M ${x},${y + height}`,
    `L ${x},${y + r}`,
    `Q ${x},${y} ${x + r},${y}`,
    `L ${x + width - r},${y}`,
    `Q ${x + width},${y} ${x + width},${y + r}`,
    `L ${x + width},${y + height}`,
    'Z',
  ].join(' ');
  return <path d={d} fill={fill} />;
}

interface SettlementTooltipAnchorProps {
  triggerType: 'info' | 'code';
  label: ReactNode;
  ariaLabel?: string;
  tooltipContent: ReactNode;
}

function SettlementTooltipAnchor({
  triggerType,
  label,
  ariaLabel,
  tooltipContent,
}: SettlementTooltipAnchorProps) {
  const [hovered, setHovered] = useState(false);
  const [focused, setFocused] = useState(false);
  const [pinned, setPinned] = useState(false);
  const [coords, setCoords] = useState<{ top: number; left: number } | null>(
    null
  );
  const triggerRef = useRef<HTMLButtonElement | null>(null);
  const tooltipRef = useRef<HTMLDivElement | null>(null);
  const wasPinnedOnPointerDownRef = useRef(false);

  const isOpen = hovered || focused || pinned;

  const updatePosition = () => {
    const triggerEl = triggerRef.current;
    const tipEl = tooltipRef.current;
    if (!triggerEl || !tipEl || typeof window === 'undefined') return;
    const anchor = triggerEl.getBoundingClientRect();
    const tip = tipEl.getBoundingClientRect();
    const pad = 12;
    const gap = 8;

    let top = anchor.bottom + gap;
    if (top + tip.height > window.innerHeight - pad) {
      top = anchor.top - tip.height - gap;
    }
    top = Math.max(pad, Math.min(top, window.innerHeight - tip.height - pad));

    let left = anchor.left + anchor.width / 2 - tip.width / 2;
    left = Math.max(pad, Math.min(left, window.innerWidth - tip.width - pad));

    setCoords({ top, left });
  };

  useLayoutEffect(() => {
    if (!isOpen) {
      setCoords(null);
      return;
    }
    updatePosition();
  }, [isOpen, tooltipContent]);

  useEffect(() => {
    if (!isOpen || typeof document === 'undefined') return;
    const handlePointerDown = (e: PointerEvent) => {
      if (
        triggerRef.current &&
        e.target instanceof Node &&
        triggerRef.current.contains(e.target)
      ) {
        return;
      }
      setPinned(false);
      setHovered(false);
      setFocused(false);
    };
    const handleKeyDown = (e: KeyboardEvent) => {
      if (e.key === 'Escape') {
        setPinned(false);
        setHovered(false);
        setFocused(false);
      }
    };
    const handleViewportChange = () => {
      updatePosition();
    };

    document.addEventListener('pointerdown', handlePointerDown);
    document.addEventListener('keydown', handleKeyDown);
    window.addEventListener('scroll', handleViewportChange, true);
    window.addEventListener('resize', handleViewportChange);
    return () => {
      document.removeEventListener('pointerdown', handlePointerDown);
      document.removeEventListener('keydown', handleKeyDown);
      window.removeEventListener('scroll', handleViewportChange, true);
      window.removeEventListener('resize', handleViewportChange);
    };
  }, [isOpen]);

  return (
    <>
      <button
        ref={triggerRef}
        type="button"
        aria-label={ariaLabel}
        aria-expanded={isOpen}
        onPointerDown={() => {
          wasPinnedOnPointerDownRef.current = pinned;
        }}
        onClick={(e) => {
          e.stopPropagation();
          setPinned(!wasPinnedOnPointerDownRef.current);
        }}
        onMouseEnter={() => setHovered(true)}
        onMouseLeave={() => setHovered(false)}
        onFocus={() => setFocused(true)}
        onBlur={() => setFocused(false)}
        className={
          triggerType === 'info'
            ? 'settlement-info-btn'
            : 'settlement-code-trigger'
        }
      >
        {label}
      </button>
      {isOpen &&
        typeof document !== 'undefined' &&
        createPortal(
          <div
            ref={tooltipRef}
            role="tooltip"
            className="settlement-note-tooltip"
            style={
              coords
                ? { top: `${coords.top}px`, left: `${coords.left}px` }
                : { top: '-9999px', left: '-9999px', opacity: 0 }
            }
          >
            {tooltipContent}
          </div>,
          document.body
        )}
    </>
  );
}

function SettlementAllTypesInfoMark({
  showColorSquares,
}: {
  showColorSquares: boolean;
}) {
  if (!SETTLEMENT_NOTE_HOVER) return null;
  return (
    <SettlementTooltipAnchor
      triggerType="info"
      label="i"
      ariaLabel="Settlement type meanings"
      tooltipContent={
        <div className="settlement-note-list">
          {SETTLEMENT_TYPE_DEFINITIONS.map((item) => (
            <div key={item.code} className="settlement-note-row">
              {showColorSquares && (
                <span
                  className="settlement-note-swatch"
                  style={{ backgroundColor: item.color }}
                />
              )}
              <span>
                <span className="settlement-note-code">{item.code}</span>:{' '}
                {item.meaning}
              </span>
            </div>
          ))}
        </div>
      }
    />
  );
}

function SettlementCodeTrigger({ code }: { code: string }) {
  if (!SETTLEMENT_NOTE_HOVER) return <>{code}</>;
  const meaning = getSettlementTypeMeaning(code);
  if (!meaning) return <>{code}</>;
  return (
    <SettlementTooltipAnchor
      triggerType="code"
      label={code}
      tooltipContent={
        <span>
          <span className="settlement-note-code">{code}</span>: {meaning}
        </span>
      }
    />
  );
}

function renderDataTableSeriesLabel(series: string): ReactNode {
  if (!SETTLEMENT_NOTE_HOVER) return series;
  if (isKnownSettlementType(series)) {
    return <SettlementCodeTrigger code={series} />;
  }
  const sepIdx = series.lastIndexOf(' - ');
  if (sepIdx !== -1) {
    const prefix = series.slice(0, sepIdx + 3);
    const typePart = series.slice(sepIdx + 3);
    if (isKnownSettlementType(typePart)) {
      return (
        <>
          {prefix}
          <SettlementCodeTrigger code={typePart} />
        </>
      );
    }
  }
  return series;
}

interface SettledClaimExcelChartProps {
  data: Record<string, string | number>[];
  columnKeys: string[];
  regionLabels?: string[];
  monthGroups: {
    key: string;
    label: string;
    colSpan: number;
    isNewMonth: boolean;
  }[];
  yearGroups: {
    year: number;
    colSpan: number;
    isNewYear: boolean;
  }[];
  monthBoundaryKeys: string[];
  monthStartFlags: boolean[];
  stackSeries: string[];
  tableSeries: string[];
  getSeriesColor: (series: string) => string;
  getCellValue: (series: string, colIndex: number) => number;
  topSeriesByIndex: string[];
  stackId: string;
  yAxisWidth: number;
  minColWidth: number;
}

function SettledClaimExcelChart({
  data,
  columnKeys,
  regionLabels,
  monthGroups,
  yearGroups,
  monthBoundaryKeys,
  monthStartFlags,
  stackSeries,
  tableSeries,
  getSeriesColor,
  getCellValue,
  topSeriesByIndex,
  stackId,
  yAxisWidth,
  minColWidth,
}: SettledClaimExcelChartProps) {
  return (
    <div className="overflow-x-auto pb-1">
      <div
        style={{
          minWidth: `${yAxisWidth + columnKeys.length * minColWidth}px`,
        }}
      >
        {/* Stacked Column Chart (aligned 1:1 with the horizontal axis & table below) */}
        <div className={`${SHARED_CHART_STYLE.chart2.heightClass} w-full`}>
          <ResponsiveContainer width="100%" height="100%">
            <BarChart
              data={data}
              margin={{ top: 16, right: 0, left: 0, bottom: 0 }}
              barCategoryGap={SHARED_CHART_STYLE.chart2.barCategoryGap}
            >
              <CartesianGrid
                strokeDasharray={SHARED_CHART_STYLE.gridDasharray}
                vertical={false}
                stroke={SHARED_CHART_STYLE.gridStroke}
              />
              <XAxis
                dataKey="colKey"
                hide={true}
                padding={{ left: 0, right: 0 }}
              />
              <YAxis
                tick={{
                  fill: SHARED_CHART_STYLE.tickFill,
                  fontSize: SHARED_CHART_STYLE.tickFontSizeCompact,
                  fontFamily: SHARED_CHART_STYLE.monoFontFamily,
                }}
                axisLine={false}
                tickLine={false}
                width={yAxisWidth}
                tickFormatter={(v: number) => formatInteger(v)}
              />
              <Tooltip
                cursor={{ fill: SHARED_CHART_STYLE.cursorFill }}
                content={<ChartTooltip mode="eur" />}
              />
              {monthBoundaryKeys.map((colKey) => (
                <ReferenceLine
                  key={`sep-${colKey}`}
                  x={colKey}
                  position="start"
                  stroke="rgba(0,0,0,0.08)"
                  strokeWidth={1}
                />
              ))}
              {stackSeries.map((series) => (
                <Bar
                  key={series}
                  dataKey={series}
                  name={series}
                  stackId={stackId}
                  fill={getSeriesColor(series)}
                  maxBarSize={SHARED_CHART_STYLE.chart2.maxBarSize}
                  shape={(props: unknown) => {
                    const p = props as {
                      x?: number;
                      y?: number;
                      width?: number;
                      height?: number;
                      fill?: string;
                      index?: number;
                    };
                    return (
                      <StackedBarSegmentShape
                        x={p.x}
                        y={p.y}
                        width={p.width}
                        height={p.height}
                        fill={p.fill}
                        index={p.index}
                        seriesKey={series}
                        topSeriesByIndex={topSeriesByIndex}
                      />
                    );
                  }}
                />
              ))}
            </BarChart>
          </ResponsiveContainer>
        </div>

        {/* Aligned Multi-level Horizontal Axis + Excel Data Table */}
        <table className="w-full table-fixed border-collapse text-[11px] border-t border-black/[0.12]">
          <colgroup>
            <col style={{ width: `${yAxisWidth}px` }} />
            {columnKeys.map((colKey, idx) => (
              <col key={`col-${colKey}-${idx}`} />
            ))}
          </colgroup>
          <tbody>
            {/* Optional Axis Row 1: Region (Wood Finishes only) */}
            {regionLabels && (
              <tr className="border-b border-black/[0.06]">
                <td className="border-r border-black/[0.08]" />
                {regionLabels.map((regionLabel, idx) => (
                  <th
                    key={`reg-${columnKeys[idx]}-${idx}`}
                    scope="col"
                    className={`px-1 py-1.5 text-center font-normal text-[#1d1d1f] leading-[1.2] break-words whitespace-normal align-top ${
                      monthStartFlags[idx] ? 'border-l border-black/[0.08]' : ''
                    }`}
                  >
                    {regionLabel}
                  </th>
                ))}
              </tr>
            )}

            {/* Axis Row: Month */}
            <tr className="border-b border-black/[0.06]">
              <td className="border-r border-black/[0.08]" />
              {monthGroups.map((mg) => (
                <th
                  key={`mon-${mg.key}`}
                  colSpan={mg.colSpan}
                  className={`px-1 py-1 text-center font-medium text-[#1d1d1f] whitespace-nowrap ${
                    mg.isNewMonth ? 'border-l border-black/[0.08]' : ''
                  }`}
                >
                  {mg.label}
                </th>
              ))}
            </tr>

            {/* Axis Row: Year */}
            <tr className="border-b border-black/[0.1]">
              <td className="border-r border-black/[0.08]" />
              {yearGroups.map((yg) => (
                <th
                  key={`yr-${yg.year}`}
                  colSpan={yg.colSpan}
                  className={`px-1 py-1 text-center font-semibold font-mono-num text-[#525257] whitespace-nowrap ${
                    yg.isNewYear ? 'border-l border-black/[0.08]' : ''
                  }`}
                >
                  {yg.year}
                </th>
              ))}
            </tr>

            {/* Data Table Rows (top to bottom = reverse of stack order) */}
            {tableSeries.map((series) => (
              <tr
                key={`row-${series}`}
                className="border-b border-black/[0.06] last:border-b-0 hover:bg-white/40 transition-colors"
              >
                <th
                  scope="row"
                  className="px-2 py-1.5 text-left font-medium text-[#1d1d1f] border-r border-black/[0.08] whitespace-nowrap overflow-hidden"
                >
                  <span className="inline-flex items-center gap-1.5 max-w-full">
                    <span
                      className="h-2.5 w-2.5 shrink-0 rounded-[2px]"
                      style={{
                        backgroundColor: getSeriesColor(series),
                      }}
                    />
                    <span className="truncate">
                      {renderDataTableSeriesLabel(series)}
                    </span>
                  </span>
                </th>
                {columnKeys.map((colKey, idx) => {
                  const rawVal = getCellValue(series, idx);
                  const hasVal = Math.abs(rawVal) > 0.0001;
                  return (
                    <td
                      key={`cell-${series}-${colKey}-${idx}`}
                      className={`px-1 py-1.5 text-center font-mono-num text-[#1d1d1f] whitespace-nowrap ${
                        monthStartFlags[idx]
                          ? 'border-l border-black/[0.08]'
                          : ''
                      }`}
                    >
                      {hasVal ? formatInteger(rawVal) : ''}
                    </td>
                  );
                })}
              </tr>
            ))}
          </tbody>
        </table>
      </div>
    </div>
  );
}

interface SlicerChipRowProps {
  label: string;
  options: { value: string; label: string }[];
  selected: string[];
  onToggle: (value: string) => void;
  onClear: () => void;
}

function SlicerChipRow({
  label,
  options,
  selected,
  onToggle,
  onClear,
}: SlicerChipRowProps) {
  return (
    <div className="flex flex-col sm:flex-row sm:items-center gap-2 sm:gap-3">
      <div className="flex items-center justify-between sm:justify-start gap-2 sm:w-[116px] shrink-0">
        <span className="text-[11px] font-medium uppercase tracking-[0.04em] text-[#86868b]">
          {label}
        </span>
        {selected.length > 0 && (
          <button
            type="button"
            onClick={onClear}
            className="text-[11px] font-medium text-[#00227A] hover:text-[#0a35a3] underline underline-offset-2 transition-colors whitespace-nowrap shrink-0"
          >
            {UI_TEXT.slicers.clear}
          </button>
        )}
      </div>
      <div className="flex flex-wrap items-center gap-1.5">
        {options.map((opt) => {
          const isSelected = selected.includes(opt.value);
          return (
            <button
              key={opt.value}
              type="button"
              aria-pressed={isSelected}
              onClick={() => onToggle(opt.value)}
              className={`${
                isSelected ? 'glass-pill-active' : 'glass-pill'
              } px-3 py-1 text-[12px] font-medium whitespace-nowrap shrink-0`}
            >
              {opt.label}
            </button>
          );
        })}
      </div>
    </div>
  );
}

export function DashboardTab({
  segmentKey,
  allRows,
  datasetLatestYear,
  updatedAt,
}: DashboardTabProps) {
  const isFinishes = segmentKey === 'Finishes';
  const useWoodMasterCharts = isFinishes || SETTINGS.ADHESIVES_MATCH_WOOD_STYLE;
  const isAdhesivesChart1Stacked =
    !isFinishes &&
    SETTINGS.ADHESIVES_MATCH_WOOD_STYLE &&
    SETTINGS.ADHESIVES_CHART1_STACKED;

  // Fixed country inclusion/exclusion rules (always applied)
  const segmentRows = useMemo(() => {
    const finishesAllowed = new Set<string>(SETTINGS.COUNTRIES_FINISHES);
    const adhesivesExcluded = new Set<string>(SETTINGS.COUNTRIES_EXCLUDED_ADHESIVES);

    return allRows.filter((r) => {
      if (r.ocfMarketSegment !== segmentKey) return false;
      if (!r.hasValidCreatedAt) return false;
      if (isFinishes) {
        return r.country !== '' && finishesAllowed.has(r.country);
      }
      return !adhesivesExcluded.has(r.country);
    });
  }, [allRows, segmentKey, isFinishes]);

  // Available slicer options derived from the fixed-country filtered rows
  const slicerOptions = useMemo(() => {
    const yearSet = new Set<number>();
    const regionSet = new Set<string>();
    const countrySet = new Set<string>();

    for (const r of segmentRows) {
      if (r.createdYear !== null) yearSet.add(r.createdYear);
      regionSet.add(displayOrBlank(r.region));
      countrySet.add(displayOrBlank(r.country));
    }

    const years = Array.from(yearSet).sort((a, b) => b - a);
    const regions = sortRegions(Array.from(regionSet));
    const countries = sortWithBlankLast(Array.from(countrySet));

    return {
      years,
      latestYear: years[0] ?? datasetLatestYear,
      yearChips: years.map((y) => ({ value: String(y), label: String(y) })),
      monthChips: MONTH_LABELS.map((m, idx) => ({
        value: String(idx + 1),
        label: m,
      })),
      regionChips: regions.map((reg) => ({ value: reg, label: reg })),
      agingChips: (isFinishes && AGING_CHART_MATCH_EXCEL
        ? FINISHES_AGING_BUCKETS_EXCEL
        : AGING_BUCKETS
      ).map((b) => ({ value: b, label: b })),
      regions,
      countries,
    };
  }, [segmentRows, datasetLatestYear, isFinishes]);

  const defaultYearSelection = useMemo(
    () =>
      slicerOptions.latestYear !== null ? [String(slicerOptions.latestYear)] : [],
    [slicerOptions.latestYear]
  );

  const [slicers, setSlicers] = useState<DashboardSlicerState>({
    years: defaultYearSelection,
    months: [],
    regions: [],
    agingBuckets: [],
  });

  const [hasInitializedYears, setHasInitializedYears] = useState(
    defaultYearSelection.length > 0
  );

  useEffect(() => {
    if (!hasInitializedYears && defaultYearSelection.length > 0) {
      setSlicers((prev) => ({ ...prev, years: defaultYearSelection }));
      setHasInitializedYears(true);
      return;
    }
    setSlicers((prev) => {
      if (prev.years.length === 0) return prev;
      const validYears = new Set(slicerOptions.years.map(String));
      const stillValid = prev.years.filter((y) => validYears.has(y));
      if (stillValid.length !== prev.years.length) {
        return {
          ...prev,
          years: stillValid.length > 0 ? stillValid : defaultYearSelection,
        };
      }
      return prev;
    });
  }, [hasInitializedYears, defaultYearSelection, slicerOptions.years]);

  const toggleChip = (key: keyof DashboardSlicerState, value: string) => {
    setSlicers((prev) => {
      const current = prev[key];
      const next = current.includes(value)
        ? current.filter((v) => v !== value)
        : [...current, value];
      return { ...prev, [key]: next };
    });
  };

  const clearSlicer = (key: keyof DashboardSlicerState) => {
    setSlicers((prev) => ({ ...prev, [key]: [] }));
  };

  // Multi-year X-axis label formatting ("2025 Jan")
  const isMultiYear = useMemo(() => {
    if (slicers.years.length > 1) return true;
    if (slicers.years.length === 0 && slicerOptions.years.length > 1) return true;
    return false;
  }, [slicers.years, slicerOptions.years]);

  // Rows filtered for Charts 1 & 2: Year + Month (+ Region on Finishes)
  const charts12Rows = useMemo(() => {
    const yearSet = slicers.years.length > 0 ? new Set(slicers.years) : null;
    const monthSet = slicers.months.length > 0 ? new Set(slicers.months) : null;
    const regionSet =
      isFinishes && slicers.regions.length > 0 ? new Set(slicers.regions) : null;

    return segmentRows.filter((r) => {
      if (yearSet && !yearSet.has(String(r.createdYear))) return false;
      if (monthSet && !monthSet.has(String(r.createdMonth))) return false;
      if (regionSet && !regionSet.has(displayOrBlank(r.region))) return false;
      return true;
    });
  }, [segmentRows, slicers.years, slicers.months, slicers.regions, isFinishes]);

  // Rows filtered for Chart 3: Year + Month (+ Region on Finishes) + Aging Date
  // Wood Finishes (AGING_CHART_MATCH_EXCEL = true): includes Closed cases under "Case Closed"
  // Wood Adhesives / fallback: not-closed, Aging >= 1 (unchanged)
  const chart3Rows = useMemo(() => {
    const agingSet =
      slicers.agingBuckets.length > 0 ? new Set(slicers.agingBuckets) : null;

    if (isFinishes && AGING_CHART_MATCH_EXCEL) {
      return charts12Rows.filter((r) => {
        const bucket = getFinishesExcelAgingBucket(r);
        if (!bucket) return false; // Not-closed with Aging <= 0 excluded
        if (agingSet && !agingSet.has(bucket)) return false;
        return true;
      });
    }

    return charts12Rows.filter((r) => {
      if (r.isClosed) return false;
      if (!r.agingBucket) return false; // Aging <= 0 or closed excluded
      if (agingSet && !agingSet.has(r.agingBucket)) return false;
      return true;
    });
  }, [charts12Rows, slicers.agingBuckets, isFinishes]);

  // Rows filtered for Settlement by type Table:
  // Finishes: Year + Region (NOT Month, NOT Aging Date)
  // Adhesives: Year ONLY (NOT Month, NOT Aging Date)
  const tableRows = useMemo(() => {
    const yearSet = slicers.years.length > 0 ? new Set(slicers.years) : null;
    const regionSet =
      isFinishes && slicers.regions.length > 0 ? new Set(slicers.regions) : null;

    return segmentRows.filter((r) => {
      if (yearSet && !yearSet.has(String(r.createdYear))) return false;
      if (regionSet && !regionSet.has(displayOrBlank(r.region))) return false;
      return true;
    });
  }, [segmentRows, slicers.years, slicers.regions, isFinishes]);

  // Consistent fixed color maps across all charts on this tab (derived from unfiltered segmentRows
  // so hiding a series with slicers never shifts the colors of the remaining series)
  const regionColorMap = useMemo(() => {
    const map = new Map<string, string>();
    slicerOptions.regions.forEach((reg, idx) => {
      map.set(reg, getChartPaletteColor(idx));
    });
    return map;
  }, [slicerOptions.regions]);

  const countryColorMap = useMemo(() => {
    const map = new Map<string, string>();
    let orderedCountries: string[];
    if (!isFinishes && isAdhesivesChart1Stacked) {
      const baseOrder: string[] = [...ADHESIVES_CHART1_COUNTRY_ORDER];
      const baseSet = new Set(baseOrder);
      const extras = slicerOptions.countries.filter((c) => !baseSet.has(c));
      orderedCountries = [...baseOrder, ...extras];
    } else {
      orderedCountries = slicerOptions.countries;
    }
    orderedCountries.forEach((ctry, idx) => {
      map.set(ctry, getChartPaletteColor(idx));
    });
    return map;
  }, [isFinishes, isAdhesivesChart1Stacked, slicerOptions.countries]);

  const settlementTypeColorMap = useMemo(() => {
    const allTypesSet = new Set<string>();
    for (const r of segmentRows) {
      if (r.settlementType === '' && r.settlementEur === 0) continue;
      allTypesSet.add(displayOrBlank(r.settlementType));
    }
    const orderedTypes = sortSettlementTypes(Array.from(allTypesSet));
    const map = new Map<string, string>();
    orderedTypes.forEach((t, idx) => {
      map.set(t, getChartPaletteColor(idx));
    });
    return map;
  }, [segmentRows]);

  // ============================================================================
  // CHART 1: Complaint in CRM YTD
  // Finishes: clustered columns, X = month, series = Region
  // Adhesives (ADHESIVES_MATCH_WOOD_STYLE && ADHESIVES_CHART1_STACKED):
  //   stacked columns, 1 wide bar per month, bottom-to-top China -> India -> Indonesia -> Malaysia -> Vietnam
  // Adhesives (fallback when either switch is false): clustered columns by Country
  // ============================================================================
  const chart1 = useMemo(() => {
    const seriesPresent = new Set<string>();
    const bucketMap = new Map<
      number,
      { year: number; month: number; bySeries: Map<string, Set<string>> }
    >();

    for (const r of charts12Rows) {
      if (r.createdYear === null || r.createdMonth === null) continue;
      const seriesKey = isFinishes
        ? displayOrBlank(r.region)
        : displayOrBlank(r.country);
      seriesPresent.add(seriesKey);

      const sortKey = r.createdYear * 100 + r.createdMonth;
      let entry = bucketMap.get(sortKey);
      if (!entry) {
        entry = { year: r.createdYear, month: r.createdMonth, bySeries: new Map() };
        bucketMap.set(sortKey, entry);
      }
      let caseSet = entry.bySeries.get(seriesKey);
      if (!caseSet) {
        caseSet = new Set();
        entry.bySeries.set(seriesKey, caseSet);
      }
      caseSet.add(r.caseNo || `__row_${r.rowIndex}`);
    }

    let seriesList: string[];
    if (isFinishes) {
      seriesList = sortRegions(Array.from(seriesPresent));
    } else if (isAdhesivesChart1Stacked) {
      const baseOrder: string[] = [...ADHESIVES_CHART1_COUNTRY_ORDER];
      const baseSet = new Set(baseOrder);
      const extras = sortWithBlankLast(
        Array.from(seriesPresent).filter((c) => !baseSet.has(c))
      );
      seriesList = [...baseOrder, ...extras];
    } else {
      seriesList = sortWithBlankLast(Array.from(seriesPresent));
    }

    // For stacked Adhesives Chart 1, fill empty months between min/max month (or selected months)
    // so a month with no cases still shows its month label with no bar
    if (isAdhesivesChart1Stacked && bucketMap.size > 0) {
      const yearsInData = new Map<number, { minMonth: number; maxMonth: number }>();
      for (const entry of bucketMap.values()) {
        const cur = yearsInData.get(entry.year);
        if (!cur) {
          yearsInData.set(entry.year, {
            minMonth: entry.month,
            maxMonth: entry.month,
          });
        } else {
          if (entry.month < cur.minMonth) cur.minMonth = entry.month;
          if (entry.month > cur.maxMonth) cur.maxMonth = entry.month;
        }
      }

      const selectedMonths =
        slicers.months.length > 0
          ? slicers.months.map(Number).filter((m) => m >= 1 && m <= 12)
          : null;

      for (const [year, range] of yearsInData.entries()) {
        const monthsToEnsure =
          selectedMonths ??
          Array.from(
            { length: range.maxMonth - range.minMonth + 1 },
            (_, i) => range.minMonth + i
          );
        for (const m of monthsToEnsure) {
          const sortKey = year * 100 + m;
          if (!bucketMap.has(sortKey)) {
            bucketMap.set(sortKey, { year, month: m, bySeries: new Map() });
          }
        }
      }
    }

    const sortedKeys = Array.from(bucketMap.keys()).sort((a, b) => a - b);
    const totals: number[] = [];
    const topSeriesByIndex: string[] = [];

    const data = sortedKeys.map((key) => {
      const entry = bucketMap.get(key)!;
      const datum: Record<string, string | number> = {
        label: formatMonthAxisLabel(entry.year, entry.month, isMultiYear),
      };
      let monthSum = 0;
      let topSeries = '';
      for (const s of seriesList) {
        const cnt = entry.bySeries.get(s)?.size ?? 0;
        datum[s] = cnt;
        monthSum += cnt;
        if (cnt > 0) {
          topSeries = s;
        }
      }
      totals.push(monthSum);
      topSeriesByIndex.push(topSeries);
      return datum;
    });

    return { data, seriesList, totals, topSeriesByIndex };
  }, [charts12Rows, isFinishes, isAdhesivesChart1Stacked, isMultiYear, slicers.months]);

  // ============================================================================
  // CHART 2 (Wood Finishes ONLY): "Settled Claim in CRM YTD (EUR)"
  // Matches Excel chart: includes empty settlement type as "None" (shown only if non-zero),
  // stack bottom-to-top CR, FD, None, ZZRE; 3-level horizontal axis (Region / Month / Year);
  // aligned data table underneath (ZZRE, None, FD, CR).
  // ============================================================================
  const chart2FinishesResult = useMemo(() => {
    if (!isFinishes) {
      return {
        data: null as FinishesChart2Data | null,
        warning: null as string | null,
      };
    }
    try {
      return {
        data: computeFinishesChart2Data(
          charts12Rows,
          isMultiYear,
          SETTLEMENT_SD_ENABLED
        ),
        warning: null as string | null,
      };
    } catch (err) {
      const reason =
        err instanceof Error && err.message.trim()
          ? err.message.trim()
          : 'unable to include SD';
      try {
        return {
          data: computeFinishesChart2Data(charts12Rows, isMultiYear, false),
          warning: `Settlement note skipped: ${reason}`,
        };
      } catch {
        return {
          data: null as FinishesChart2Data | null,
          warning: `Settlement note skipped: ${reason}`,
        };
      }
    }
  }, [charts12Rows, isFinishes, isMultiYear]);
  const chart2FinishesExcel = chart2FinishesResult.data;

  // ============================================================================
  // CHART 2 (Wood Adhesives ONLY): "Settled Claim in CRM YTD (EUR)"
  // Matches Excel chart: monthly columns, 2-level horizontal axis (Month / Year),
  // stacks = "Country - Type" (Countries alphabetical, types CR, FD, None, ZZRE, SD),
  // fixed 3-tier color map from all Adhesives rows, aligned 150px data table underneath.
  // ============================================================================
  const chart2AdhesivesResult = useMemo(() => {
    if (isFinishes) {
      return {
        data: null as AdhesivesChart2Data | null,
        warning: null as string | null,
      };
    }
    try {
      return {
        data: computeAdhesivesChart2Data(
          charts12Rows,
          segmentRows,
          SETTLEMENT_SD_ENABLED
        ),
        warning: null as string | null,
      };
    } catch (err) {
      const reason =
        err instanceof Error && err.message.trim()
          ? err.message.trim()
          : 'unable to include SD';
      try {
        return {
          data: computeAdhesivesChart2Data(charts12Rows, segmentRows, false),
          warning: `Settlement note skipped: ${reason}`,
        };
      } catch {
        return {
          data: null as AdhesivesChart2Data | null,
          warning: `Settlement note skipped: ${reason}`,
        };
      }
    }
  }, [charts12Rows, segmentRows, isFinishes]);
  const chart2AdhesivesExcel = chart2AdhesivesResult.data;

  // ============================================================================
  // CHART 2 (Wood Adhesives): YTD Settled Claim (UNTOUCHED)
  // Wood master mode (Adhesives when ADHESIVES_MATCH_WOOD_STYLE = true):
  //   stacked columns, X = "Month / Country",
  //   only combinations with data, stacks = settlement type (CR, FD, ZZRE, ...)
  // Legacy Adhesives mode (when ADHESIVES_MATCH_WOOD_STYLE = false):
  //   stacked columns, X = month, stacks = Country + settlement type colored by Country
  // ============================================================================
  const chart2WoodStyle = useMemo(() => {
    if (isFinishes || !useWoodMasterCharts) return null;

    const typesPresent = new Set<string>();
    const comboMap = new Map<
      string,
      { year: number; month: number; groupName: string; byType: Map<string, number> }
    >();

    for (const r of charts12Rows) {
      if (r.createdYear === null || r.createdMonth === null) continue;
      if (r.settlementType === '' && r.settlementEur === 0) continue;

      const groupName = isFinishes
        ? displayOrBlank(r.region)
        : displayOrBlank(r.country);
      const sType = displayOrBlank(r.settlementType);
      typesPresent.add(sType);

      const comboKey = `${r.createdYear}-${String(r.createdMonth).padStart(2, '0')}::${groupName}`;
      let entry = comboMap.get(comboKey);
      if (!entry) {
        entry = {
          year: r.createdYear,
          month: r.createdMonth,
          groupName,
          byType: new Map(),
        };
        comboMap.set(comboKey, entry);
      }
      entry.byType.set(sType, (entry.byType.get(sType) ?? 0) + r.settlementEur);
    }

    const types = sortSettlementTypes(Array.from(typesPresent));
    const entries = Array.from(comboMap.values()).sort((a, b) => {
      if (a.year !== b.year) return a.year - b.year;
      if (a.month !== b.month) return a.month - b.month;
      if (isFinishes) {
        return sortRegions([a.groupName, b.groupName])[0] === a.groupName ? -1 : 1;
      }
      return sortWithBlankLast([a.groupName, b.groupName])[0] === a.groupName
        ? -1
        : 1;
    });

    const totals: number[] = [];
    const data = entries.map((entry) => {
      const mLabel = formatMonthAxisLabel(entry.year, entry.month, isMultiYear);
      const datum: Record<string, string | number> = {
        label: `${mLabel} / ${entry.groupName}`,
      };
      let total = 0;
      for (const t of types) {
        const rawVal = entry.byType.get(t) ?? 0;
        datum[t] = Number(rawVal.toFixed(2));
        total += rawVal;
      }
      totals.push(total);
      return datum;
    });

    return { data, types, totals };
  }, [charts12Rows, useWoodMasterCharts, isFinishes, isMultiYear]);

  const chart2AdhesivesLegacy = useMemo(() => {
    if (useWoodMasterCharts) return null;

    const segmentMeta = new Map<string, { country: string; sType: string }>();
    const bucketMap = new Map<
      number,
      { year: number; month: number; bySeg: Map<string, number> }
    >();

    for (const r of charts12Rows) {
      if (r.createdYear === null || r.createdMonth === null) continue;
      if (r.settlementType === '' && r.settlementEur === 0) continue;

      const ctry = displayOrBlank(r.country);
      const sType = displayOrBlank(r.settlementType);
      const segKey = `${ctry} ${sType}`;
      if (!segmentMeta.has(segKey)) {
        segmentMeta.set(segKey, { country: ctry, sType });
      }

      const sortKey = r.createdYear * 100 + r.createdMonth;
      let entry = bucketMap.get(sortKey);
      if (!entry) {
        entry = { year: r.createdYear, month: r.createdMonth, bySeg: new Map() };
        bucketMap.set(sortKey, entry);
      }
      entry.bySeg.set(segKey, (entry.bySeg.get(segKey) ?? 0) + r.settlementEur);
    }

    const segments = Array.from(segmentMeta.entries())
      .sort(([, a], [, b]) => {
        if (a.country !== b.country) {
          return sortWithBlankLast([a.country, b.country])[0] === a.country ? -1 : 1;
        }
        return sortSettlementTypes([a.sType, b.sType])[0] === a.sType ? -1 : 1;
      })
      .map(([key, meta], idx) => ({
        key,
        country: meta.country,
        color: countryColorMap.get(meta.country) ?? getChartPaletteColor(idx),
      }));

    const sortedKeys = Array.from(bucketMap.keys()).sort((a, b) => a - b);
    const totals: number[] = [];

    const data = sortedKeys.map((key) => {
      const entry = bucketMap.get(key)!;
      const datum: Record<string, string | number> = {
        label: formatMonthAxisLabel(entry.year, entry.month, isMultiYear),
      };
      let total = 0;
      for (const seg of segments) {
        const rawVal = entry.bySeg.get(seg.key) ?? 0;
        datum[seg.key] = Number(rawVal.toFixed(2));
        total += rawVal;
      }
      totals.push(total);
      return datum;
    });

    return { data, segments, totals };
  }, [charts12Rows, useWoodMasterCharts, isMultiYear, countryColorMap]);

  // ============================================================================
  // CHART 3: Ages of Open Case in Days
  // Wood master mode (Finishes always, Adhesives when ADHESIVES_MATCH_WOOD_STYLE = true):
  //   100% stacked columns, X = aging bucket, count inside bars
  // Legacy Adhesives mode (when ADHESIVES_MATCH_WOOD_STYLE = false):
  //   normal stacked columns, X = aging bucket, stacks = Country, count inside segments
  // ============================================================================
  const chart3 = useMemo(() => {
    if (isFinishes && AGING_CHART_MATCH_EXCEL) {
      try {
        return computeFinishesChart3ExcelData(chart3Rows, slicers.agingBuckets);
      } catch {
        return {
          data: [],
          seriesList: [],
          grandTotalOpen: 0,
          countArraysBySeries: {},
          totalsCount: [],
        };
      }
    }

    const activeBuckets =
      slicers.agingBuckets.length > 0
        ? AGING_BUCKETS.filter((b) => slicers.agingBuckets.includes(b))
        : [...AGING_BUCKETS];

    const seriesPresent = new Set<string>();
    const bucketMap = new Map<string, Map<string, Set<string>>>();
    for (const b of activeBuckets) {
      bucketMap.set(b, new Map());
    }

    for (const r of chart3Rows) {
      const regMap = bucketMap.get(r.agingBucket);
      if (!regMap) continue;
      const seriesKey = isFinishes
        ? displayOrBlank(r.region)
        : displayOrBlank(r.country);
      seriesPresent.add(seriesKey);

      let caseSet = regMap.get(seriesKey);
      if (!caseSet) {
        caseSet = new Set();
        regMap.set(seriesKey, caseSet);
      }
      caseSet.add(r.caseNo || `__row_${r.rowIndex}`);
    }

    const seriesList = isFinishes
      ? sortRegions(Array.from(seriesPresent))
      : sortWithBlankLast(Array.from(seriesPresent));

    let grandTotalOpen = 0;
    const countArraysBySeries: Record<string, number[]> = {};
    for (const s of seriesList) countArraysBySeries[s] = [];
    const totalsCount: number[] = [];

    const data = activeBuckets.map((bucket) => {
      const sMap = bucketMap.get(bucket)!;
      const datum: Record<string, string | number> = { label: bucket };

      let bucketTotal = 0;
      const counts: Record<string, number> = {};
      for (const s of seriesList) {
        const cnt = sMap.get(s)?.size ?? 0;
        counts[s] = cnt;
        bucketTotal += cnt;
      }

      grandTotalOpen += bucketTotal;
      totalsCount.push(bucketTotal);

      for (const s of seriesList) {
        const cnt = counts[s];
        countArraysBySeries[s].push(cnt);
        datum[`__cnt_${s}`] = cnt;
        if (useWoodMasterCharts) {
          datum[s] =
            bucketTotal > 0 ? Number(((cnt / bucketTotal) * 100).toFixed(2)) : 0;
        } else {
          datum[s] = cnt;
        }
      }

      return datum;
    });

    return {
      data,
      seriesList,
      grandTotalOpen,
      countArraysBySeries,
      totalsCount,
    };
  }, [chart3Rows, slicers.agingBuckets, isFinishes, useWoodMasterCharts]);

  // ============================================================================
  // TABLE: Settlement by type (unchanged)
  // Rows = Year then Region, columns = each settlement type + Grand Total, 2 decimals
  // Finishes follows Year + Region; Adhesives follows Year ONLY
  // ============================================================================
  const settlementTable = useMemo(() => {
    const typesSet = new Set<string>();
    const byYear = new Map<number, Map<string, Map<string, number>>>();

    for (const r of tableRows) {
      if (r.createdYear === null) continue;
      if (r.settlementType === '' && r.settlementEur === 0) continue;

      const sType = displayOrBlank(r.settlementType);
      const reg = displayOrBlank(r.region);
      typesSet.add(sType);

      let regionMap = byYear.get(r.createdYear);
      if (!regionMap) {
        regionMap = new Map();
        byYear.set(r.createdYear, regionMap);
      }
      let typeMap = regionMap.get(reg);
      if (!typeMap) {
        typeMap = new Map();
        regionMap.set(reg, typeMap);
      }
      typeMap.set(sType, (typeMap.get(sType) ?? 0) + r.settlementEur);
    }

    const types = sortSettlementTypes(Array.from(typesSet));
    const years = Array.from(byYear.keys()).sort((a, b) => a - b);

    const grandByType: Record<string, number> = {};
    for (const t of types) grandByType[t] = 0;
    let grandTotal = 0;

    const yearGroups = years.map((year) => {
      const regionMap = byYear.get(year)!;
      const regions = sortRegions(Array.from(regionMap.keys()));

      const yearByType: Record<string, number> = {};
      for (const t of types) yearByType[t] = 0;
      let yearTotal = 0;

      const regionRows = regions.map((region) => {
        const typeMap = regionMap.get(region)!;
        const values: Record<string, number> = {};
        let rowTotal = 0;
        for (const t of types) {
          const v = typeMap.get(t) ?? 0;
          values[t] = v;
          rowTotal += v;
          yearByType[t] += v;
          grandByType[t] += v;
        }
        yearTotal += rowTotal;
        grandTotal += rowTotal;
        return { region, values, total: rowTotal };
      });

      return { year, yearByType, yearTotal, regionRows };
    });

    return { types, yearGroups, grandByType, grandTotal };
  }, [tableRows]);

  const chart2HasData = isFinishes
    ? Boolean(
        chart2FinishesExcel &&
          chart2FinishesExcel.data.length > 0 &&
          chart2FinishesExcel.types.length > 0
      )
    : Boolean(
        chart2AdhesivesExcel &&
          chart2AdhesivesExcel.data.length > 0 &&
          chart2AdhesivesExcel.seriesList.length > 0
      );

  const chart2FullWidth =
    isMultiYear ||
    (isFinishes
      ? (chart2FinishesExcel?.data.length ?? 0) > 10
      : (chart2AdhesivesExcel?.data.length ?? 0) > 10);

  return (
    <div className="space-y-6">
      <ExportPptxButton
        segmentKey={segmentKey}
        updatedAt={updatedAt}
        slicers={slicers}
        useWoodMasterCharts={useWoodMasterCharts}
        chart1={chart1}
        chart2FinishesExcel={chart2FinishesExcel}
        chart2AdhesivesExcel={chart2AdhesivesExcel}
        chart2WoodStyle={isFinishes ? null : chart2WoodStyle}
        chart2AdhesivesLegacy={chart2AdhesivesLegacy}
        chart3={chart3}
        settlementTable={settlementTable}
        regionColorMap={regionColorMap}
        countryColorMap={countryColorMap}
        settlementTypeColorMap={
          isFinishes && chart2FinishesExcel
            ? chart2FinishesExcel.colorMap
            : settlementTypeColorMap
        }
        charts12Rows={charts12Rows}
        chart3Rows={chart3Rows}
        availableYears={slicerOptions.years}
        externalWarning={
          chart2FinishesResult.warning ?? chart2AdhesivesResult.warning
        }
      />

      {/* Slicers Area */}
      <section className="glass-panel p-5 space-y-3">
        <SlicerChipRow
          label={UI_TEXT.slicers.year}
          options={slicerOptions.yearChips}
          selected={slicers.years}
          onToggle={(val) => toggleChip('years', val)}
          onClear={() => clearSlicer('years')}
        />
        <SlicerChipRow
          label={UI_TEXT.slicers.month}
          options={slicerOptions.monthChips}
          selected={slicers.months}
          onToggle={(val) => toggleChip('months', val)}
          onClear={() => clearSlicer('months')}
        />
        {isFinishes && (
          <SlicerChipRow
            label={UI_TEXT.slicers.region}
            options={slicerOptions.regionChips}
            selected={slicers.regions}
            onToggle={(val) => toggleChip('regions', val)}
            onClear={() => clearSlicer('regions')}
          />
        )}
        <SlicerChipRow
          label={UI_TEXT.slicers.agingDate}
          options={slicerOptions.agingChips}
          selected={slicers.agingBuckets}
          onToggle={(val) => toggleChip('agingBuckets', val)}
          onClear={() => clearSlicer('agingBuckets')}
        />
      </section>

      {/* Charts Grid */}
      <div className="grid grid-cols-1 xl:grid-cols-12 gap-6">
        {/* Chart 1: Complaint in CRM YTD */}
        <section className="xl:col-span-12 glass-panel p-6">
          <div className="mb-5 flex flex-wrap items-baseline justify-between gap-2">
            <h2 className="text-[15px] font-semibold text-[#1d1d1f] tracking-[-0.01em]">
              {UI_TEXT.charts.complaintsYtdTitle}
            </h2>
            <span className="text-[12px] text-[#86868b]">
              {UI_TEXT.charts.complaintsYtdUnit}
            </span>
          </div>

          {chart1.data.length === 0 || chart1.seriesList.length === 0 ? (
            <div className="glass-inset flex h-[320px] items-center justify-center text-[14px] text-[#86868b]">
              {UI_TEXT.app.noDataForFilter}
            </div>
          ) : (
            <div className={`${SHARED_CHART_STYLE.chart1.heightClass} w-full`}>
              <ResponsiveContainer width="100%" height="100%">
                <BarChart
                  data={chart1.data}
                  margin={{
                    top: 24,
                    right: 16,
                    left: 4,
                    bottom: isMultiYear ? 24 : 8,
                  }}
                  barCategoryGap={SHARED_CHART_STYLE.chart1.barCategoryGap}
                  barGap={SHARED_CHART_STYLE.chart1.barGap}
                >
                  <CartesianGrid
                    strokeDasharray={SHARED_CHART_STYLE.gridDasharray}
                    vertical={false}
                    stroke={SHARED_CHART_STYLE.gridStroke}
                  />
                  <XAxis
                    dataKey="label"
                    tick={{
                      fill: SHARED_CHART_STYLE.tickFill,
                      fontSize: SHARED_CHART_STYLE.tickFontSize,
                    }}
                    axisLine={{ stroke: SHARED_CHART_STYLE.axisLineStroke }}
                    tickLine={false}
                    angle={isMultiYear && chart1.data.length > 10 ? -35 : 0}
                    textAnchor={
                      isMultiYear && chart1.data.length > 10 ? 'end' : 'middle'
                    }
                    height={isMultiYear && chart1.data.length > 10 ? 52 : 30}
                  />
                  <YAxis
                    allowDecimals={false}
                    tick={{
                      fill: SHARED_CHART_STYLE.tickFill,
                      fontSize: SHARED_CHART_STYLE.tickFontSizeCompact,
                      fontFamily: SHARED_CHART_STYLE.monoFontFamily,
                    }}
                    axisLine={false}
                    tickLine={false}
                    tickFormatter={(v: number) => formatInteger(v)}
                  />
                  <Tooltip
                    cursor={{ fill: SHARED_CHART_STYLE.cursorFill }}
                    content={
                      <ChartTooltip
                        mode={isAdhesivesChart1Stacked ? 'countStacked' : 'count'}
                      />
                    }
                  />
                  <Legend
                    wrapperStyle={SHARED_CHART_STYLE.legendWrapperStyle}
                    iconType={SHARED_CHART_STYLE.legendIconType}
                    iconSize={SHARED_CHART_STYLE.legendIconSize}
                  />
                  {chart1.seriesList.map((series, idx) => {
                    const barColor = isFinishes
                      ? regionColorMap.get(series) ?? getChartPaletteColor(idx)
                      : countryColorMap.get(series) ?? getChartPaletteColor(idx);

                    if (isAdhesivesChart1Stacked) {
                      return (
                        <Bar
                          key={series}
                          dataKey={series}
                          name={series}
                          stackId="adhesivesCases"
                          fill={barColor}
                          maxBarSize={SHARED_CHART_STYLE.chart1.maxBarSize}
                          shape={(props: unknown) => {
                            const p = props as {
                              x?: number;
                              y?: number;
                              width?: number;
                              height?: number;
                              fill?: string;
                              index?: number;
                            };
                            return (
                              <StackedBarSegmentShape
                                x={p.x}
                                y={p.y}
                                width={p.width}
                                height={p.height}
                                fill={p.fill}
                                index={p.index}
                                seriesKey={series}
                                topSeriesByIndex={chart1.topSeriesByIndex}
                              />
                            );
                          }}
                        >
                          <LabelList
                            dataKey={series}
                            content={(props) => (
                              <InsideSegmentLabel
                                x={props.x}
                                y={props.y}
                                width={props.width}
                                height={props.height}
                                value={props.value}
                                formatter={(v) => formatInteger(v)}
                              />
                            )}
                          />
                          <LabelList
                            dataKey={series}
                            content={(props) => {
                              const i = typeof props.index === 'number' ? props.index : -1;
                              if (i < 0 || chart1.topSeriesByIndex[i] !== series) {
                                return null;
                              }
                              return (
                                <StackedTopTotalLabel
                                  x={props.x}
                                  y={props.y}
                                  width={props.width}
                                  index={i}
                                  totals={chart1.totals}
                                  formatter={(v) => formatInteger(v)}
                                />
                              );
                            }}
                          />
                        </Bar>
                      );
                    }

                    return (
                      <Bar
                        key={series}
                        dataKey={series}
                        name={series}
                        fill={barColor}
                        radius={SHARED_CHART_STYLE.barRadiusTop}
                        maxBarSize={SHARED_CHART_STYLE.chart1.maxBarSize}
                      >
                        <LabelList
                          dataKey={series}
                          position="top"
                          formatter={(val: unknown) => {
                            const n = Number(val);
                            return n > 0 ? formatInteger(n) : '';
                          }}
                          style={SHARED_CHART_STYLE.topLabelStyle}
                        />
                      </Bar>
                    );
                  })}
                </BarChart>
              </ResponsiveContainer>
            </div>
          )}
        </section>

        {/* Chart 2: Settled Claim */}
        <section
          className={`${
            chart2FullWidth ? 'xl:col-span-12' : 'xl:col-span-7'
          } glass-panel p-6`}
        >
          <div className="mb-5 flex flex-wrap items-baseline justify-between gap-2">
            <h2 className="text-[15px] font-semibold text-[#1d1d1f] tracking-[-0.01em] inline-flex items-center gap-1.5">
              <span>{UI_TEXT.charts.settledClaimFinishesTitle}</span>
              <SettlementAllTypesInfoMark showColorSquares={true} />
            </h2>
          </div>

          {!chart2HasData ? (
            <div className="glass-inset flex h-[320px] items-center justify-center text-[14px] text-[#86868b]">
              {UI_TEXT.app.noDataForFilter}
            </div>
          ) : isFinishes && chart2FinishesExcel ? (
            <SettledClaimExcelChart
              data={chart2FinishesExcel.data}
              columnKeys={chart2FinishesExcel.entries.map(
                (entry) =>
                  `${entry.year}-${entry.month}-${entry.groupName}`
              )}
              regionLabels={chart2FinishesExcel.entries.map(
                (entry) => entry.groupName
              )}
              monthGroups={chart2FinishesExcel.monthGroups}
              yearGroups={chart2FinishesExcel.yearGroups}
              monthBoundaryKeys={chart2FinishesExcel.monthBoundaryKeys}
              monthStartFlags={chart2FinishesExcel.monthStartFlags}
              stackSeries={chart2FinishesExcel.types}
              tableSeries={chart2FinishesExcel.tableTypes}
              getSeriesColor={(sType) => FINISHES_CHART2_COLORS[sType]}
              getCellValue={(sType, idx) =>
                chart2FinishesExcel.entries[idx]?.byType.get(sType) ?? 0
              }
              topSeriesByIndex={chart2FinishesExcel.topSeriesByIndex}
              stackId="finishesSettlement"
              yAxisWidth={FINISHES_CHART2_Y_AXIS_WIDTH}
              minColWidth={FINISHES_CHART2_MIN_COL_WIDTH}
            />
          ) : !isFinishes && chart2AdhesivesExcel ? (
            <SettledClaimExcelChart
              data={chart2AdhesivesExcel.data}
              columnKeys={chart2AdhesivesExcel.entries.map(
                (entry) => `${entry.year}-${entry.month}`
              )}
              monthGroups={chart2AdhesivesExcel.monthGroups}
              yearGroups={chart2AdhesivesExcel.yearGroups}
              monthBoundaryKeys={chart2AdhesivesExcel.monthBoundaryKeys}
              monthStartFlags={chart2AdhesivesExcel.monthStartFlags}
              stackSeries={chart2AdhesivesExcel.seriesList}
              tableSeries={chart2AdhesivesExcel.tableSeries}
              getSeriesColor={(series) =>
                chart2AdhesivesExcel.colorMap.get(series) ??
                CHART_SERIES_PALETTE[0]
              }
              getCellValue={(series, idx) =>
                chart2AdhesivesExcel.entries[idx]?.bySeries.get(series) ?? 0
              }
              topSeriesByIndex={chart2AdhesivesExcel.topSeriesByIndex}
              stackId="adhesivesSettlement"
              yAxisWidth={ADHESIVES_CHART2_Y_AXIS_WIDTH}
              minColWidth={ADHESIVES_CHART2_MIN_COL_WIDTH}
            />
          ) : useWoodMasterCharts && chart2WoodStyle ? (
            <div className={`${SHARED_CHART_STYLE.chart2.heightClass} w-full`}>
              <ResponsiveContainer width="100%" height="100%">
                <BarChart
                  data={chart2WoodStyle.data}
                  margin={{ top: 28, right: 16, left: 12, bottom: 44 }}
                  barCategoryGap={SHARED_CHART_STYLE.chart2.barCategoryGap}
                >
                  <CartesianGrid
                    strokeDasharray={SHARED_CHART_STYLE.gridDasharray}
                    vertical={false}
                    stroke={SHARED_CHART_STYLE.gridStroke}
                  />
                  <XAxis
                    dataKey="label"
                    tick={{
                      fill: SHARED_CHART_STYLE.tickFill,
                      fontSize: SHARED_CHART_STYLE.tickFontSizeCompact,
                    }}
                    axisLine={{ stroke: SHARED_CHART_STYLE.axisLineStroke }}
                    tickLine={false}
                    angle={-30}
                    textAnchor="end"
                    interval={0}
                    height={64}
                  />
                  <YAxis
                    tick={{
                      fill: SHARED_CHART_STYLE.tickFill,
                      fontSize: SHARED_CHART_STYLE.tickFontSizeCompact,
                      fontFamily: SHARED_CHART_STYLE.monoFontFamily,
                    }}
                    axisLine={false}
                    tickLine={false}
                    width={72}
                    tickFormatter={(v: number) => formatInteger(v)}
                  />
                  <Tooltip
                    cursor={{ fill: SHARED_CHART_STYLE.cursorFill }}
                    content={<ChartTooltip mode="eur" />}
                  />
                  <Legend
                    wrapperStyle={SHARED_CHART_STYLE.legendCompactWrapperStyle}
                    iconType={SHARED_CHART_STYLE.legendIconType}
                    iconSize={SHARED_CHART_STYLE.legendIconSize}
                  />
                  {chart2WoodStyle.types.map((sType, idx) => {
                    const isTop = idx === chart2WoodStyle.types.length - 1;
                    return (
                      <Bar
                        key={sType}
                        dataKey={sType}
                        name={sType}
                        stackId="settlement"
                        fill={
                          settlementTypeColorMap.get(sType) ??
                          getChartPaletteColor(idx)
                        }
                        radius={
                          isTop
                            ? SHARED_CHART_STYLE.barRadiusTop
                            : SHARED_CHART_STYLE.barRadiusFlat
                        }
                        maxBarSize={SHARED_CHART_STYLE.chart2.maxBarSize}
                      >
                        <LabelList
                          dataKey={sType}
                          content={(props) => (
                            <InsideSegmentLabel
                              x={props.x}
                              y={props.y}
                              width={props.width}
                              height={props.height}
                              value={props.value}
                              formatter={(v) => formatInteger(v)}
                            />
                          )}
                        />
                        {isTop && (
                          <LabelList
                            dataKey={sType}
                            content={(props) => (
                              <StackedTopTotalLabel
                                x={props.x}
                                y={props.y}
                                width={props.width}
                                index={props.index}
                                totals={chart2WoodStyle.totals}
                                formatter={(v) => formatInteger(v)}
                              />
                            )}
                          />
                        )}
                      </Bar>
                    );
                  })}
                </BarChart>
              </ResponsiveContainer>
            </div>
          ) : chart2AdhesivesLegacy ? (
            <div className={`${SHARED_CHART_STYLE.chart2.heightClass} w-full`}>
              <ResponsiveContainer width="100%" height="100%">
                <BarChart
                  data={chart2AdhesivesLegacy.data}
                  margin={{
                    top: 28,
                    right: 16,
                    left: 12,
                    bottom: isMultiYear ? 24 : 8,
                  }}
                  barCategoryGap={SHARED_CHART_STYLE.chart2.barCategoryGap}
                >
                  <CartesianGrid
                    strokeDasharray={SHARED_CHART_STYLE.gridDasharray}
                    vertical={false}
                    stroke={SHARED_CHART_STYLE.gridStroke}
                  />
                  <XAxis
                    dataKey="label"
                    tick={{
                      fill: SHARED_CHART_STYLE.tickFill,
                      fontSize: SHARED_CHART_STYLE.tickFontSize,
                    }}
                    axisLine={{ stroke: SHARED_CHART_STYLE.axisLineStroke }}
                    tickLine={false}
                    angle={
                      isMultiYear && chart2AdhesivesLegacy.data.length > 10 ? -35 : 0
                    }
                    textAnchor={
                      isMultiYear && chart2AdhesivesLegacy.data.length > 10
                        ? 'end'
                        : 'middle'
                    }
                    height={
                      isMultiYear && chart2AdhesivesLegacy.data.length > 10 ? 52 : 30
                    }
                  />
                  <YAxis
                    tick={{
                      fill: SHARED_CHART_STYLE.tickFill,
                      fontSize: SHARED_CHART_STYLE.tickFontSizeCompact,
                      fontFamily: SHARED_CHART_STYLE.monoFontFamily,
                    }}
                    axisLine={false}
                    tickLine={false}
                    width={72}
                    tickFormatter={(v: number) => formatInteger(v)}
                  />
                  <Tooltip
                    cursor={{ fill: SHARED_CHART_STYLE.cursorFill }}
                    content={<ChartTooltip mode="eur" />}
                  />
                  <Legend
                    wrapperStyle={SHARED_CHART_STYLE.legendWrapperStyle}
                    iconType={SHARED_CHART_STYLE.legendIconType}
                    iconSize={SHARED_CHART_STYLE.legendIconSize}
                  />
                  {chart2AdhesivesLegacy.segments.map((seg, idx) => {
                    const isTop = idx === chart2AdhesivesLegacy.segments.length - 1;
                    return (
                      <Bar
                        key={seg.key}
                        dataKey={seg.key}
                        name={seg.key}
                        stackId="adhesivesSettlement"
                        fill={seg.color}
                        stroke="rgba(255,255,255,0.8)"
                        strokeWidth={1}
                        radius={
                          isTop
                            ? SHARED_CHART_STYLE.barRadiusTop
                            : SHARED_CHART_STYLE.barRadiusFlat
                        }
                        maxBarSize={SHARED_CHART_STYLE.chart2.maxBarSize}
                      >
                        <LabelList
                          dataKey={seg.key}
                          content={(props) => (
                            <InsideSegmentLabel
                              x={props.x}
                              y={props.y}
                              width={props.width}
                              height={props.height}
                              value={props.value}
                              formatter={(v) => formatInteger(v)}
                            />
                          )}
                        />
                        {isTop && (
                          <LabelList
                            dataKey={seg.key}
                            content={(props) => (
                              <StackedTopTotalLabel
                                x={props.x}
                                y={props.y}
                                width={props.width}
                                index={props.index}
                                totals={chart2AdhesivesLegacy.totals}
                                formatter={(v) => formatInteger(v)}
                              />
                            )}
                          />
                        )}
                      </Bar>
                    );
                  })}
                </BarChart>
              </ResponsiveContainer>
            </div>
          ) : null}
        </section>

        {/* Chart 3: Ages of Open Case in Days */}
        <section
          className={`${
            chart2FullWidth ? 'xl:col-span-12' : 'xl:col-span-5'
          } glass-panel p-6`}
        >
          <div className="mb-5 flex flex-wrap items-baseline justify-between gap-2">
            <h2 className="text-[15px] font-semibold text-[#1d1d1f] tracking-[-0.01em]">
              {UI_TEXT.charts.agingOpenCasesTitle}
            </h2>
            <span className="text-[12px] text-[#86868b]">
              {useWoodMasterCharts
                ? UI_TEXT.charts.agingFinishesUnit
                : UI_TEXT.charts.agingAdhesivesUnit}
            </span>
          </div>

          {chart3.grandTotalOpen === 0 || chart3.seriesList.length === 0 ? (
            <div className="glass-inset flex h-[320px] items-center justify-center text-[14px] text-[#86868b]">
              {UI_TEXT.app.noDataForFilter}
            </div>
          ) : (
            <div className={`${SHARED_CHART_STYLE.chart3.heightClass} w-full`}>
              <ResponsiveContainer width="100%" height="100%">
                <BarChart
                  data={chart3.data}
                  margin={{ top: 24, right: 16, left: 4, bottom: 8 }}
                  barCategoryGap={SHARED_CHART_STYLE.chart3.barCategoryGap}
                >
                  <CartesianGrid
                    strokeDasharray={SHARED_CHART_STYLE.gridDasharray}
                    vertical={false}
                    stroke={SHARED_CHART_STYLE.gridStroke}
                  />
                  <XAxis
                    dataKey="label"
                    tick={{
                      fill: SHARED_CHART_STYLE.tickFill,
                      fontSize: SHARED_CHART_STYLE.tickFontSize,
                      fontFamily: SHARED_CHART_STYLE.monoFontFamily,
                    }}
                    axisLine={{ stroke: SHARED_CHART_STYLE.axisLineStroke }}
                    tickLine={false}
                  />
                  <YAxis
                    domain={useWoodMasterCharts ? [0, 100] : [0, 'auto']}
                    allowDecimals={false}
                    tick={{
                      fill: SHARED_CHART_STYLE.tickFill,
                      fontSize: SHARED_CHART_STYLE.tickFontSizeCompact,
                      fontFamily: SHARED_CHART_STYLE.monoFontFamily,
                    }}
                    axisLine={false}
                    tickLine={false}
                    tickFormatter={(v: number) =>
                      useWoodMasterCharts ? `${Math.round(v)}%` : formatInteger(v)
                    }
                  />
                  <Tooltip
                    cursor={{ fill: SHARED_CHART_STYLE.cursorFill }}
                    content={
                      <ChartTooltip
                        mode={useWoodMasterCharts ? 'aging100' : 'agingCount'}
                      />
                    }
                  />
                  <Legend
                    wrapperStyle={SHARED_CHART_STYLE.legendWrapperStyle}
                    iconType={SHARED_CHART_STYLE.legendIconType}
                    iconSize={SHARED_CHART_STYLE.legendIconSize}
                  />
                  {chart3.seriesList.map((series, idx) => {
                    const isTop = idx === chart3.seriesList.length - 1;
                    return (
                      <Bar
                        key={series}
                        dataKey={series}
                        name={series}
                        stackId="aging"
                        fill={
                          isFinishes
                            ? regionColorMap.get(series) ?? getChartPaletteColor(idx)
                            : countryColorMap.get(series) ?? getChartPaletteColor(idx)
                        }
                        radius={
                          isTop
                            ? SHARED_CHART_STYLE.barRadiusTop
                            : SHARED_CHART_STYLE.barRadiusFlat
                        }
                        maxBarSize={SHARED_CHART_STYLE.chart3.maxBarSize}
                      >
                        <LabelList
                          dataKey={series}
                          content={(props) => (
                            <InsideSegmentLabel
                              x={props.x}
                              y={props.y}
                              width={props.width}
                              height={props.height}
                              value={props.value}
                              index={props.index}
                              overrideCounts={chart3.countArraysBySeries[series]}
                              formatter={(v) => formatInteger(v)}
                            />
                          )}
                        />
                        {!useWoodMasterCharts && isTop && (
                          <LabelList
                            dataKey={series}
                            content={(props) => (
                              <StackedTopTotalLabel
                                x={props.x}
                                y={props.y}
                                width={props.width}
                                index={props.index}
                                totals={chart3.totalsCount}
                                formatter={(v) => formatInteger(v)}
                              />
                            )}
                          />
                        )}
                      </Bar>
                    );
                  })}
                </BarChart>
              </ResponsiveContainer>
            </div>
          )}
        </section>
      </div>

      {/* Table: Settlement by type */}
      <section className="glass-panel p-6">
        <h2 className="mb-4 text-[15px] font-semibold text-[#1d1d1f] tracking-[-0.01em] inline-flex items-center gap-1.5">
          <span>{UI_TEXT.settlementTable.title}</span>
          <SettlementAllTypesInfoMark showColorSquares={false} />
        </h2>

        {settlementTable.yearGroups.length === 0 ||
        settlementTable.types.length === 0 ? (
          <div className="glass-inset flex h-36 items-center justify-center text-[14px] text-[#86868b]">
            {UI_TEXT.app.noDataForFilter}
          </div>
        ) : (
          <div className="glass-table-wrap overflow-x-auto">
            <table className="w-full min-w-[540px] border-collapse text-[13px]">
              <thead>
                <tr className="bg-white/45 border-b border-black/[0.07]">
                  <th className="px-4 py-3 text-left text-[11px] font-medium uppercase tracking-[0.04em] text-[#86868b]">
                    {UI_TEXT.settlementTable.yearRegionHeader}
                  </th>
                  {settlementTable.types.map((sType) => (
                    <th
                      key={sType}
                      className="px-4 py-3 text-right text-[11px] font-medium uppercase tracking-[0.04em] text-[#86868b] whitespace-nowrap"
                    >
                      <SettlementCodeTrigger code={sType} />
                    </th>
                  ))}
                  <th className="px-4 py-3 text-right text-[11px] font-semibold uppercase tracking-[0.04em] text-[#1d1d1f] whitespace-nowrap">
                    {UI_TEXT.settlementTable.grandTotal}
                  </th>
                </tr>
              </thead>
              <tbody className="divide-y divide-black/[0.06]">
                {settlementTable.yearGroups.map((group) => (
                  <YearGroupRows
                    key={group.year}
                    group={group}
                    types={settlementTable.types}
                  />
                ))}
              </tbody>
              <tfoot>
                <tr className="bg-white/55 border-t border-black/[0.09] font-semibold text-[#1d1d1f]">
                  <td className="px-4 py-3 text-left">
                    {UI_TEXT.settlementTable.grandTotal}
                  </td>
                  {settlementTable.types.map((sType) => (
                    <td
                      key={sType}
                      className="px-4 py-3 text-right font-mono-num whitespace-nowrap"
                    >
                      {formatEur(settlementTable.grandByType[sType] ?? 0, 2)}
                    </td>
                  ))}
                  <td className="px-4 py-3 text-right font-mono-num whitespace-nowrap">
                    {formatEur(settlementTable.grandTotal, 2)}
                  </td>
                </tr>
              </tfoot>
            </table>
          </div>
        )}
      </section>
    </div>
  );
}

interface YearGroupRowsProps {
  group: {
    year: number;
    yearByType: Record<string, number>;
    yearTotal: number;
    regionRows: {
      region: string;
      values: Record<string, number>;
      total: number;
    }[];
  };
  types: string[];
}

function YearGroupRows({ group, types }: YearGroupRowsProps) {
  return (
    <>
      <tr className="bg-white/35 font-semibold text-[#1d1d1f]">
        <td className="px-4 py-2.5 text-left font-mono-num">{group.year}</td>
        {types.map((sType) => (
          <td
            key={sType}
            className="px-4 py-2.5 text-right font-mono-num whitespace-nowrap"
          >
            {formatEur(group.yearByType[sType] ?? 0, 2)}
          </td>
        ))}
        <td className="px-4 py-2.5 text-right font-mono-num whitespace-nowrap">
          {formatEur(group.yearTotal, 2)}
        </td>
      </tr>
      {group.regionRows.map((regRow) => (
        <tr
          key={`${group.year}-${regRow.region}`}
          className="hover:bg-white/45 transition-colors"
        >
          <td className="pl-8 pr-4 py-2.5 text-left text-[#1d1d1f]">
            {regRow.region}
          </td>
          {types.map((sType) => (
            <td
              key={sType}
              className="px-4 py-2.5 text-right font-mono-num text-[#1d1d1f] whitespace-nowrap"
            >
              {formatEur(regRow.values[sType] ?? 0, 2)}
            </td>
          ))}
          <td className="px-4 py-2.5 text-right font-mono-num font-medium text-[#1d1d1f] whitespace-nowrap">
            {formatEur(regRow.total, 2)}
          </td>
        </tr>
      ))}
    </>
  );
}
