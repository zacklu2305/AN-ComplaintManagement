// ============================================================================
// SETTINGS
// ============================================================================
export const SETTINGS: {
  readonly APPS_SCRIPT_URL: string;
  readonly ADMIN_ENABLED: boolean;
  readonly ADMIN_LOGIN_ENABLED: boolean;
  readonly COUNTRIES_FINISHES: readonly string[];
  readonly COUNTRIES_EXCLUDED_ADHESIVES: readonly string[];
  readonly TRANSLATION_SWITCH_ENABLED: boolean;
  readonly ADHESIVES_MATCH_WOOD_STYLE: boolean;
  readonly ADHESIVES_CHART1_STACKED: boolean;
  readonly INSIGHTS_SEGMENT_FILTER: 'Finishes' | 'Adhesives' | null;
} = {
  APPS_SCRIPT_URL:
    'https://script.google.com/macros/s/AKfycbxjGOADt5nRjzxklkyFdWso5SSvJxrQiolAmEaxiwD4XFXk4q-WPqPXGUH0B1WXu2_E/exec',
  ADMIN_ENABLED: true,
  ADMIN_LOGIN_ENABLED: true,
  COUNTRIES_FINISHES: [
    'China',
    'India',
    'Vietnam',
    'Malaysia',
    'Indonesia',
    'Philippines',
  ],
  COUNTRIES_EXCLUDED_ADHESIVES: ['Cameroon', 'Australia', 'New Zealand'],
  TRANSLATION_SWITCH_ENABLED: true,
  ADHESIVES_MATCH_WOOD_STYLE: true,
  ADHESIVES_CHART1_STACKED: true,
  INSIGHTS_SEGMENT_FILTER: null,
};

// ============================================================================
// SHARED CHART STYLING CONFIG (used by both Wood Finishes & Wood Adhesives)
// ============================================================================
export const SHARED_CHART_STYLE = {
  gridStroke: 'rgba(0,0,0,0.08)',
  gridDasharray: '3 3',
  axisLineStroke: 'rgba(0,0,0,0.12)',
  tickFill: '#1d1d1f',
  tickFontSize: 12,
  tickFontSizeCompact: 11,
  monoFontFamily: 'var(--font-mono)',
  cursorFill: 'rgba(0,34,122,0.05)',
  legendWrapperStyle: { fontSize: 12, paddingTop: 10, color: '#1d1d1f' },
  legendCompactWrapperStyle: { fontSize: 12, paddingTop: 6, color: '#1d1d1f' },
  legendIconType: 'circle' as const,
  legendIconSize: 8,
  barRadiusTop: [5, 5, 0, 0] as [number, number, number, number],
  barRadiusFlat: [0, 0, 0, 0] as [number, number, number, number],
  topLabelStyle: {
    fill: '#1d1d1f',
    fontSize: 11,
    fontFamily: 'var(--font-mono)',
    fontWeight: 600,
  },
  chart1: {
    heightClass: 'h-[340px]',
    barCategoryGap: '20%',
    barGap: 3,
    maxBarSize: 38,
  },
  chart2: {
    heightClass: 'h-[360px]',
    barCategoryGap: '24%',
    maxBarSize: 48,
  },
  chart3: {
    heightClass: 'h-[360px]',
    barCategoryGap: '24%',
    maxBarSize: 48,
  },
} as const;

// ============================================================================
// UI TEXT DICTIONARY (English — structured for easy localization)
// ============================================================================
export const UI_TEXT = {
  app: {
    title: 'Complaint Management Dashboard',
    organization: 'AkzoNobel Wood Coatings Asia',
    refresh: 'Refresh',
    refreshing: 'Refreshing…',
    retry: 'Retry',
    loadingTitle: 'Loading complaint data…',
    loadingSubtitle: 'Fetching latest records from Google Sheets.',
    errorTitle: 'Unable to load data',
    refreshErrorPrefix: 'Refresh failed (showing last loaded data):',
    noDataForFilter: 'No data for this filter',
    noRecordFound: 'No record found',
    blankValue: '(blank)',
  },
  tabs: {
    finishes: 'Wood Finishes',
    adhesives: 'Wood Adhesives',
    viewCase: 'View Case',
    insights: 'Insights',
    admin: 'Admin',
  },
  slicers: {
    year: 'Year',
    month: 'Month',
    region: 'Region',
    agingDate: 'Aging Date',
    clear: 'Clear',
  },
  charts: {
    complaintsYtdTitle: 'Complaint in CRM YTD',
    complaintsYtdUnit: 'Distinct cases',
    settledClaimYtdTitle: 'YTD Settled Claim',
    settledClaimFinishesTitle: 'Settled Claim in CRM YTD (EUR)',
    settledClaimYtdUnit: 'EUR',
    agingOpenCasesTitle: 'Ages of Open Case in Days',
    agingFinishesUnit: '% share (count inside bars)',
    agingAdhesivesUnit: 'Open cases (distinct)',
    totalLabel: 'Total',
  },
  settlementTable: {
    title: 'Settlement by type',
    yearRegionHeader: 'Year / Region',
    grandTotal: 'Grand Total',
  },
  translationSwitch: {
    translateToEnglish: 'Translate into English',
    showOriginal: 'Show original',
    autoTranslatedCaption:
      'English text translated automatically, may not be perfect.',
    unavailableNote: 'English translations are not available right now',
  },
  adminTranslations: {
    runningInitial: 'Translating new texts...',
    runningRemaining: 'Translating new texts... {remaining} left',
    finished: 'Translation finished',
    retryButton: 'Retry translation',
    fallbackError: 'Translation failed.',
  },
  viewCase: {
    title: 'View Case',
    inputLabel: 'Case No.',
    inputPlaceholder: 'Search or select Case No…',
    loadingCases: 'Loading cases...',
    noMatchingCase: 'No matching case',
    clearCaseLabel: 'Clear selected case',
    emptyPrompt: 'Enter a Case No. above to inspect its CRM record.',
    fields: {
      region: 'Region',
      country: 'Country',
      status: 'Status',
      createdAt: 'Created at',
      closingDate: 'Closing date',
      owner: 'Owner',
      accountName: 'Account Name',
      settlementType: 'Settlement Type',
      settlementValueEur: 'Settlement Value (EUR)',
      category: 'Category of complaint',
      product: 'Product',
      segment: 'Segment',
      description: 'Description',
      searchComments: 'Research Comments',
      agreedSolutions: 'Agreed Solutions',
      resolutionActions: 'Resolution Actions',
    },
  },
  insights: {
    title: 'Insights',
    controls: {
      category: 'Category of complaint',
      region: 'Region',
      caseStatus: 'Case Status',
    },
    regions: {
      northAsia: 'North Asia',
      southAsia: 'South Asia',
      entireAsia: 'Entire Asia',
    },
    statuses: {
      open: 'Open',
      closed: 'Closed',
      both: 'Both',
    },
    matchingRows: '{count} matching rows',
    columns: {
      caseNo: 'Case',
      region: 'Region',
      country: 'Country',
      status: 'Status',
      createAt: 'Create at',
      closeAt: 'Close at',
      owner: 'Owner',
      accountName: 'Account Name',
      settlementType: 'Settlement type',
      settlementValueEur: 'Settlement Value (EUR)',
      productionSite: 'Production/dispatching site',
      product: 'Product',
      segment: 'Segment',
    },
  },
  admin: {
    uploadSectionTitle: 'Upload CRM CSV',
    uploadHelp:
      'Select a semicolon-delimited CRM export (.csv). Delimiter is auto-detected, BOM is stripped, and multiline quoted fields are preserved.',
    chooseCsvButton: 'Choose CSV file',
    parsingFile: 'Parsing CSV file…',
    missingColumnsTitle: 'Missing required columns',
    missingColumnsSubtitle:
      'Upload stopped. The selected CSV is missing the following required header(s):',
    parseErrorTitle: 'Could not read CSV file',
    summaryTitle: 'Replacement Summary',
    summaryMetrics: {
      rowsInFileVsCurrent: 'Rows (File vs Current)',
      distinctCasesVsCurrent: 'Distinct Cases (File vs Current)',
      newCasesInFile: 'Cases New in File',
      missingFromFile: 'Current Cases Missing from File',
      columnsVsCurrent: 'Columns (File vs Current)',
    },
    replaceDataButton: 'Replace data',
    cancelButton: 'Cancel',
    uploadingButton: 'Uploading…',
    replaceConfirmTitle: 'Confirm CRM Data Replacement',
    replaceConfirmMessage:
      'This will replace the CRM sheet data with the uploaded CSV. Please verify the comparison below before continuing.',
    replaceConfirmAction: 'Confirm Replace',
    restoreSectionTitle: 'Version Recovery',
    restoreHelp:
      'Revert the CRM dataset in Google Sheets back to the previously saved version.',
    restoreButton: 'Restore previous version',
    restoringButton: 'Restoring…',
    restoreConfirmTitle: 'Restore Previous Version',
    restoreConfirmMessage:
      'Are you sure you want to restore the previous CRM dataset version? Current CRM rows will be overwritten by the backup.',
    restoreConfirmAction: 'Confirm Restore',
    classificationSectionTitle: 'Case Classification',
    classificationDefaultNote:
      'Default view: Complaints in {year} that are not classified yet.',
    classificationAllNote:
      'Showing all cases so existing classifications can be edited.',
    allCasesSwitch: 'All cases',
    searchCaseInput: 'Filter by Case No…',
    saveChangesButton: 'Save changes',
    savingChangesButton: 'Saving…',
    editedBadge: '{count} modified',
    noCasesToClassify: 'No cases match the current classification view.',
    showingClassificationCount: 'Showing {shown} of {total} cases',
    tableColumns: {
      caseNo: 'Case',
      region: 'Region',
      country: 'Country',
      createdAt: 'Created at',
      summary: 'Summary',
      category: 'Category of Complaint',
      product: 'Product',
      segment: 'Segment',
    },
    placeholders: {
      category: 'Pick or type category…',
      product: 'Enter product…',
      segment: 'Pick or type segment…',
    },
  },
  adminLogin: {
    title: 'Admin Login',
    emailLabel: 'Email',
    emailPlaceholder: 'name@akzonobel.com',
    sendCodeButton: 'Send code',
    sendingCodeButton: 'Sending…',
    codeValidityHint: 'The code is valid for 5 minutes.',
    codeLabel: '6-digit code',
    codePlaceholder: '000000',
    loginButton: 'Log in',
    loggingInButton: 'Logging in…',
    resendCodeButton: 'Send a new code',
    resendCodeCountdown: 'Send a new code ({seconds}s)',
    differentEmailButton: 'Use a different email',
    serverUnreachable: 'Could not reach the server. Please try again.',
    sessionEnded: 'Your login has ended. Please log in again.',
    storageUnavailableNote: 'Login will not be remembered in this browser.',
    signedInAs: 'Signed in as {email}',
    logoutButton: 'Log out',
    loggingOutButton: 'Logging out…',
  },
  adminManual: {
    title: 'Case classification',
    recordCount: '{count} records',
    searchPlaceholder: 'Search case',
    addRecordButton: 'Add record',
    undoLastChangeButton: 'Undo last change',
    undoingButton: 'Undoing…',
    emptyState: 'No records yet.',
    noSearchMatch: 'No matching records.',
    columns: {
      caseNo: 'Case',
      category: 'Category of Complaint',
      product: 'Product',
      segment: 'Segment',
      actions: 'Actions',
    },
    actions: {
      edit: 'Edit',
      delete: 'Delete',
      save: 'Save',
      saving: 'Saving…',
      cancel: 'Cancel',
      add: 'Add',
      adding: 'Adding…',
      deleting: 'Deleting…',
    },
    addPanelTitle: 'Add record',
    caseInputPlaceholder: 'Type or choose a CRM Case…',
    alreadyInListTag: 'already in list',
    caseNotFoundError: 'This case number was not found in the CRM data.',
    caseAlreadyInListError: 'This case is already in the list.',
    noMatchingCrmCase: 'No matching CRM case',
    showingFirstCrmMatches: 'Showing first 50 matches — keep typing to narrow',
    deleteConfirmTitle: 'Delete Classification',
    deleteConfirmMessage:
      'Delete the classification of {caseNo}? You can undo this with Undo last change.',
    deleteConfirmAction: 'Yes, delete',
    undoConfirmTitle: 'Undo Last Change',
    undoConfirmMessage: 'Undo the last add, edit or delete?',
    undoConfirmAction: 'Yes, undo',
  },
  footer: {
    developedBy: 'Developed by Zack Lu',
    dataUpdated: 'Data updated:',
    rows: 'rows',
    distinctCases: 'distinct cases',
    skippedRows: '{count} rows skipped (unreadable Created at)',
  },
} as const;

export const MONTH_LABELS = [
  'Jan',
  'Feb',
  'Mar',
  'Apr',
  'May',
  'Jun',
  'Jul',
  'Aug',
  'Sep',
  'Oct',
  'Nov',
  'Dec',
] as const;

export const AGING_BUCKETS = ['1~10', '11~20', '21~30', '31~60', '60+'] as const;

// Fixed bottom-to-top country stack order for Wood Adhesives Chart 1
export const ADHESIVES_CHART1_COUNTRY_ORDER = [
  'China',
  'India',
  'Indonesia',
  'Malaysia',
  'Vietnam',
] as const;

export const REQUIRED_CRM_COLUMNS = [
  'Case',
  'account - Region',
  'address - Country',
  'account - OCF Market Segment level 1',
  'Case Type',
  'Internal Status',
  'Created at',
  'settlements - Type',
  'settlements - value_eur',
] as const;

// Master chart series palette (used in exact order across all charts on Wood Finishes & Wood Adhesives)
// Series 7+ reuse the same six colors in the same order at 60% opacity.
export const CHART_SERIES_PALETTE = [
  '#005192',
  '#E0457A',
  '#542C97',
  '#008BC5',
  '#A8269A',
  '#000394',
] as const;

export function getChartPaletteColor(index: number): string {
  const safeIndex = Math.max(0, Math.floor(index));
  const hex = CHART_SERIES_PALETTE[safeIndex % CHART_SERIES_PALETTE.length];
  if (safeIndex < CHART_SERIES_PALETTE.length) {
    return hex;
  }
  const r = parseInt(hex.slice(1, 3), 16);
  const g = parseInt(hex.slice(3, 5), 16);
  const b = parseInt(hex.slice(5, 7), 16);
  return `rgba(${r}, ${g}, ${b}, 0.6)`;
}
