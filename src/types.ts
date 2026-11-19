export interface ManualEntry {
  case: string;
  category: string;
  product: string;
  segment: string;
}

export interface ApiDataResponse {
  status: 'success' | 'error' | string;
  message?: string;
  crm?: {
    headers: string[];
    rows: string[][];
  };
  manual?: ManualEntry[];
  updatedAt?: string;
}

export interface ApiPostResponse {
  status: 'success' | 'error' | string;
  message?: string;
  code?: string;
  email?: string;
  session?: string;
  translated?: number;
  remaining?: number;
  failed?: number;
}

export interface TranslationItem {
  o: string;
  e: string;
}

export interface ApiTranslationsResponse {
  status: 'success' | 'error' | string;
  message?: string;
  items?: TranslationItem[];
}

export type DisplayLanguage = 'original' | 'english';

export type TranslationLoadStatus = 'idle' | 'loading' | 'ready' | 'empty' | 'unavailable';

export interface TranslationsState {
  status: TranslationLoadStatus;
  map: ReadonlyMap<string, string>;
}

export interface AdminAuth {
  email: string;
  session: string;
}

export type AgingBucket = '1~10' | '11~20' | '21~30' | '31~60' | '60+' | '';

export interface ProcessedRow {
  rowIndex: number;
  raw: Record<string, string>;
  caseNo: string;
  region: string;
  country: string;
  ocfMarketSegment: string;
  caseType: string;
  internalStatus: string;
  isClosed: boolean;
  createdAtRaw: string;
  createdAtDate: Date | null;
  createdYear: number | null;
  createdMonth: number | null; // 1..12
  hasValidCreatedAt: boolean;
  agingDays: number | null;
  agingBucket: AgingBucket;
  settlementType: string;
  settlementEur: number;
  settlementRaw: string;
  categoryOfComplaint: string;
  product: string;
  customerSegment: string;
}

export interface AdminCaseRecord {
  caseNo: string;
  region: string;
  country: string;
  caseType: string;
  createdAtRaw: string;
  createdYear: number | null;
  summary: string;
  categoryOfComplaint: string;
  product: string;
  customerSegment: string;
}

export interface ProcessedDataset {
  updatedAt: string;
  headers: string[];
  rawRowCount: number;
  rows: ProcessedRow[];
  cases: AdminCaseRecord[];
  distinctCaseCount: number;
  skippedInvalidDateRows: number;
  manual: ManualEntry[];
  existingCategories: string[];
  existingCustomerSegments: string[];
  allYears: number[];
  latestYear: number | null;
}

export interface DashboardSlicerState {
  years: string[]; // empty = All
  months: string[]; // '1'..'12', empty = All
  regions: string[]; // empty = All (Finishes only)
  agingBuckets: string[]; // empty = All
}

export interface CsvUploadDiff {
  fileName: string;
  headers: string[];
  rows: string[][];
  fileRowCount: number;
  currentRowCount: number;
  fileDistinctCases: number;
  currentDistinctCases: number;
  newCasesCount: number;
  missingFromFileCount: number;
  fileColumnCount: number;
  currentColumnCount: number;
}

export type TabKey = 'finishes' | 'adhesives' | 'viewCase' | 'insights' | 'admin';
