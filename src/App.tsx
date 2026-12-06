// Author: Zack Lu
import { useCallback, useEffect, useRef, useState } from 'react';
import { AlertCircle, RefreshCw } from 'lucide-react';
import { SETTINGS, UI_TEXT } from './config';
import type {
  AdminAuth,
  DisplayLanguage,
  ProcessedDataset,
  TabKey,
  TranslationsState,
} from './types';
import {
  fetchDashboardData,
  fetchTranslations,
  postAdminAction,
} from './utils/dataProcessing';
import { DashboardTab } from './components/DashboardTab';
import { ViewCaseTab } from './components/ViewCaseTab';
import { InsightsTab } from './components/InsightsTab';
import { AdminTab } from './components/AdminTab';
import {
  AdminLogin,
  clearStoredAdminAuth,
  readStoredAdminAuth,
  writeStoredAdminAuth,
} from './components/AdminLogin';

function checkAdminHash(): boolean {
  if (!SETTINGS.ADMIN_ENABLED) return false;
  return (
    window.location.hash === '#admin' ||
    window.location.href.endsWith('#admin')
  );
}

export default function App() {
  const [dataset, setDataset] = useState<ProcessedDataset | null>(null);
  const [loading, setLoading] = useState(true);
  const [refreshing, setRefreshing] = useState(false);
  const [errorMessage, setErrorMessage] = useState<string | null>(null);
  const [activeTab, setActiveTab] = useState<TabKey>('finishes');
  const [selectedViewCaseNo, setSelectedViewCaseNo] = useState<string>('');
  const [isAdminRoute, setIsAdminRoute] = useState<boolean>(() =>
    checkAdminHash()
  );
  const [logoFailed, setLogoFailed] = useState(false);

  // Admin login state (active only when ADMIN_LOGIN_ENABLED === true)
  const [initialStored] = useState(() =>
    SETTINGS.ADMIN_LOGIN_ENABLED
      ? readStoredAdminAuth()
      : { auth: null, storageAvailable: true }
  );

  const [adminAuth, setAdminAuth] = useState<AdminAuth | null>(
    initialStored.auth
  );
  const [storageUnavailable, setStorageUnavailable] = useState<boolean>(
    !initialStored.storageAvailable
  );
  const [authEndedMessage, setAuthEndedMessage] = useState<string | null>(null);
  const adminAuthRef = useRef<AdminAuth | null>(adminAuth);
  adminAuthRef.current = adminAuth;

  // Sheet-backed translations (loaded in background after main data; memory only)
  const [translationsState, setTranslationsState] = useState<TranslationsState>({
    status: 'idle',
    map: new Map(),
  });
  // Independent per-tab Original / English switches (kept in memory only while app is open)
  const [viewCaseLanguage, setViewCaseLanguage] =
    useState<DisplayLanguage>('original');
  const [insightsLanguage, setInsightsLanguage] =
    useState<DisplayLanguage>('original');

  const loadTranslationsInBackground = useCallback(async () => {
    if (!SETTINGS.TRANSLATION_SWITCH_ENABLED) return;
    setTranslationsState((prev) =>
      prev.status === 'idle' ? { ...prev, status: 'loading' } : prev
    );
    const next = await fetchTranslations();
    setTranslationsState(next);
  }, []);

  const handleOpenCaseFromInsights = useCallback((caseNo: string) => {
    setSelectedViewCaseNo(caseNo);
    setActiveTab('viewCase');
  }, []);

  const handleSessionExpired = useCallback(() => {
    clearStoredAdminAuth();
    setAdminAuth(null);
    setAuthEndedMessage(UI_TEXT.adminLogin.sessionEnded);
  }, []);

  const handleLoginSuccess = useCallback((nextAuth: AdminAuth) => {
    const saved = writeStoredAdminAuth(nextAuth);
    setStorageUnavailable(!saved);
    setAuthEndedMessage(null);
    setAdminAuth(nextAuth);
  }, []);

  const handleLogout = useCallback(async () => {
    const current = adminAuthRef.current;
    if (current) {
      try {
        await postAdminAction({
          action: 'logout',
          email: current.email,
          session: current.session,
        });
      } catch {
        // Always clear local login state even if logout network call fails
      }
    }
    clearStoredAdminAuth();
    setAdminAuth(null);
    setAuthEndedMessage(null);
  }, []);

  const verifySessionInBackground = useCallback(async () => {
    if (!SETTINGS.ADMIN_ENABLED || !SETTINGS.ADMIN_LOGIN_ENABLED) return;
    const current = adminAuthRef.current;
    if (!current) return;

    try {
      const res = await postAdminAction({
        action: 'checkSession',
        email: current.email,
        session: current.session,
      });
      if (res.code === 'AUTH') {
        handleSessionExpired();
      }
    } catch {
      // Network failure must NOT log the user out
    }
  }, [handleSessionExpired]);

  // Background checkSession on app start if woodAdminAuth exists
  useEffect(() => {
    if (!SETTINGS.ADMIN_ENABLED || !SETTINGS.ADMIN_LOGIN_ENABLED) return;
    if (adminAuthRef.current) {
      void verifySessionInBackground();
    }
  }, [verifySessionInBackground]);

  // Background checkSession whenever Admin tab is opened while logged in
  useEffect(() => {
    if (!SETTINGS.ADMIN_ENABLED || !SETTINGS.ADMIN_LOGIN_ENABLED) return;
    if (activeTab === 'admin' && adminAuthRef.current) {
      void verifySessionInBackground();
    }
  }, [activeTab, verifySessionInBackground]);

  // Track #admin hash only when ADMIN_ENABLED is true and ADMIN_LOGIN_ENABLED is false
  useEffect(() => {
    if (!SETTINGS.ADMIN_ENABLED || SETTINGS.ADMIN_LOGIN_ENABLED) return;
    const onHashChange = () => {
      const adminVisible = checkAdminHash();
      setIsAdminRoute(adminVisible);
      if (!adminVisible) {
        setActiveTab((prev) => (prev === 'admin' ? 'finishes' : prev));
      }
    };
    window.addEventListener('hashchange', onHashChange);
    return () => window.removeEventListener('hashchange', onHashChange);
  }, []);

  const loadData = useCallback(
    async (isInitial = false) => {
      if (isInitial) {
        setLoading(true);
      } else {
        setRefreshing(true);
      }
      setErrorMessage(null);

      try {
        const nextDataset = await fetchDashboardData();
        setDataset(nextDataset);
        // Load/reload translations in the background after main data loads (never blocks UI)
        void loadTranslationsInBackground();
      } catch (err) {
        // Preserve last good dataset on screen if a refresh fails
        setErrorMessage(
          err instanceof Error ? err.message : UI_TEXT.app.errorTitle
        );
      } finally {
        setLoading(false);
        setRefreshing(false);
      }
    },
    [loadTranslationsInBackground]
  );

  useEffect(() => {
    void loadData(true);
  }, [loadData]);

  const showAdminTab =
    SETTINGS.ADMIN_ENABLED &&
    (SETTINGS.ADMIN_LOGIN_ENABLED ? true : isAdminRoute);

  const visibleTabs: { key: TabKey; label: string }[] = [
    { key: 'finishes', label: UI_TEXT.tabs.finishes },
    { key: 'adhesives', label: UI_TEXT.tabs.adhesives },
    { key: 'viewCase', label: UI_TEXT.tabs.viewCase },
    { key: 'insights', label: UI_TEXT.tabs.insights },
  ];
  if (showAdminTab) {
    visibleTabs.push({ key: 'admin', label: UI_TEXT.tabs.admin });
  }

  const isAdminLoggedOut =
    showAdminTab &&
    activeTab === 'admin' &&
    SETTINGS.ADMIN_LOGIN_ENABLED &&
    !adminAuth;

  return (
    <div className="relative min-h-screen flex flex-col text-[#1d1d1f] overflow-x-clip">
      {/* Fixed ambient color blobs behind Liquid Glass surfaces (static, no animation) */}
      <div className="liquid-bg-canvas" aria-hidden="true">
        <div className="liquid-blob-navy" />
        <div className="liquid-blob-cobalt" />
        <div className="liquid-blob-sky" />
      </div>

      {/* Foreground shell */}
      <div className="relative z-10 flex min-h-screen flex-col">
        {/* Top Sticky Liquid Glass Nav */}
        <header className="glass-nav mx-auto w-[calc(100%-2rem)] sm:w-[calc(100%-3rem)] lg:w-[calc(100%-4rem)] max-w-[1376px] mt-3 px-4 sm:px-6 py-3">
          <div className="flex flex-wrap items-center justify-between gap-3">
            {/* Brand Logo & Title */}
            <div className="flex items-center gap-3 min-w-0">
              {!logoFailed && (
                <img
                  src="https://res.cloudinary.com/dorqvdstv/image/upload/v1785116299/AN_Logo_Color_xzz9l2.png"
                  alt="AkzoNobel"
                  onError={() => setLogoFailed(true)}
                  className="h-[22px] min-[769px]:h-[28px] w-auto object-contain shrink-0"
                />
              )}
              <div className="flex items-baseline gap-2.5 min-w-0">
                <h1 className="text-[16px] sm:text-[17px] font-semibold text-[#1d1d1f] tracking-[-0.01em] whitespace-nowrap">
                  {UI_TEXT.app.title}
                </h1>
                <span className="hidden lg:inline text-[12px] text-[#525257] whitespace-nowrap">
                  {UI_TEXT.app.organization}
                </span>
              </div>
            </div>

            {/* Primary Tab Pills */}
            <nav
              aria-label="Dashboard sections"
              className="flex items-center gap-1.5 overflow-x-auto max-w-full py-0.5"
            >
              {visibleTabs.map((tab) => {
                const isActive = activeTab === tab.key;
                return (
                  <button
                    key={tab.key}
                    type="button"
                    onClick={() => setActiveTab(tab.key)}
                    className={`${
                      isActive ? 'glass-pill-active' : 'glass-pill'
                    } px-4 py-1.5 text-[13px] font-medium whitespace-nowrap shrink-0`}
                  >
                    {tab.label}
                  </button>
                );
              })}
            </nav>

            {/* Refresh Action */}
            <button
              type="button"
              disabled={loading || refreshing}
              onClick={() => void loadData(false)}
              className="glass-pill inline-flex items-center gap-1.5 px-4 py-1.5 text-[13px] font-medium disabled:opacity-50 whitespace-nowrap shrink-0"
            >
              <RefreshCw
                className={`h-3.5 w-3.5 text-[#525257] ${
                  refreshing ? 'animate-spin text-[#00227A]' : ''
                }`}
              />
              {refreshing ? UI_TEXT.app.refreshing : UI_TEXT.app.refresh}
            </button>
          </div>
        </header>

        {/* Main Content (top padding keeps first content clear of sticky glass nav) */}
        <main className="mx-auto w-full max-w-[1440px] flex-1 px-4 sm:px-6 lg:px-8 pt-6 pb-8">
          {/* Non-blocking error banner when refresh fails while keeping last good data */}
          {errorMessage && dataset && !isAdminLoggedOut && (
            <div
              role="alert"
              className="glass-panel mb-6 flex flex-wrap items-center justify-between gap-3 px-4 py-3 text-[13px] text-[#1d1d1f]"
            >
              <div className="flex items-center gap-2.5 min-w-0">
                <AlertCircle className="h-4 w-4 shrink-0 text-[#ff3b30]" />
                <span className="truncate">
                  <strong className="font-semibold">
                    {UI_TEXT.app.refreshErrorPrefix}
                  </strong>{' '}
                  {errorMessage}
                </span>
              </div>
              <button
                type="button"
                onClick={() => void loadData(false)}
                className="glass-btn-primary px-4 py-1.5 text-[12px] font-medium whitespace-nowrap shrink-0"
              >
                {UI_TEXT.app.retry}
              </button>
            </div>
          )}

          {/* Logged-out Admin tab renders ONLY the login screen (no admin content rendered or fetched) */}
          {isAdminLoggedOut ? (
            <AdminLogin
              externalError={authEndedMessage}
              onClearExternalError={() => setAuthEndedMessage(null)}
              onLoginSuccess={handleLoginSuccess}
            />
          ) : loading && !dataset ? (
            activeTab === 'viewCase' ? (
              <ViewCaseTab
                rows={[]}
                selectedCaseNo={selectedViewCaseNo}
                onSelectCaseNo={setSelectedViewCaseNo}
                isLoadingData={true}
                displayLanguage={viewCaseLanguage}
                onDisplayLanguageChange={setViewCaseLanguage}
                translationsState={translationsState}
              />
            ) : (
              <div className="glass-panel flex min-h-[420px] flex-col items-center justify-center p-10">
                <div className="h-8 w-8 animate-spin rounded-full border-2 border-[#00227A]/25 border-t-[#00227A]" />
                <p className="mt-4 text-[15px] font-semibold text-[#1d1d1f]">
                  {UI_TEXT.app.loadingTitle}
                </p>
                <p className="mt-1 text-[13px] text-[#86868b]">
                  {UI_TEXT.app.loadingSubtitle}
                </p>
              </div>
            )
          ) : errorMessage && !dataset ? (
            /* Initial Error State */
            <div className="glass-panel flex min-h-[420px] flex-col items-center justify-center p-10 text-center">
              <div className="flex h-12 w-12 items-center justify-center rounded-full bg-[#ff3b30]/10 text-[#ff3b30]">
                <AlertCircle className="h-6 w-6" />
              </div>
              <h2 className="mt-4 text-[16px] font-semibold text-[#1d1d1f]">
                {UI_TEXT.app.errorTitle}
              </h2>
              <p className="mt-1.5 max-w-md text-[13px] leading-relaxed text-[#86868b]">
                {errorMessage}
              </p>
              <button
                type="button"
                onClick={() => void loadData(true)}
                className="glass-btn-primary mt-6 px-6 py-2.5 text-[13px] font-medium whitespace-nowrap"
              >
                {UI_TEXT.app.retry}
              </button>
            </div>
          ) : dataset ? (
            <>
              {activeTab === 'finishes' && (
                <DashboardTab
                  key="finishes"
                  segmentKey="Finishes"
                  allRows={dataset.rows}
                  datasetLatestYear={dataset.latestYear}
                  updatedAt={dataset.updatedAt}
                />
              )}

              {activeTab === 'adhesives' && (
                <DashboardTab
                  key="adhesives"
                  segmentKey="Adhesives"
                  allRows={dataset.rows}
                  datasetLatestYear={dataset.latestYear}
                  updatedAt={dataset.updatedAt}
                />
              )}

              {activeTab === 'viewCase' && (
                <ViewCaseTab
                  rows={dataset.rows}
                  selectedCaseNo={selectedViewCaseNo}
                  onSelectCaseNo={setSelectedViewCaseNo}
                  isLoadingData={false}
                  displayLanguage={viewCaseLanguage}
                  onDisplayLanguageChange={setViewCaseLanguage}
                  translationsState={translationsState}
                />
              )}

              {activeTab === 'insights' && (
                <InsightsTab
                  rows={dataset.rows}
                  categories={dataset.existingCategories}
                  onOpenCase={handleOpenCaseFromInsights}
                  displayLanguage={insightsLanguage}
                  onDisplayLanguageChange={setInsightsLanguage}
                  translationsState={translationsState}
                />
              )}

              {showAdminTab && activeTab === 'admin' && (
                <AdminTab
                  dataset={dataset}
                  onReloadData={() => loadData(false)}
                  onReloadTranslations={loadTranslationsInBackground}
                  adminAuth={adminAuth}
                  storageUnavailable={storageUnavailable}
                  onLogout={handleLogout}
                  onSessionExpired={handleSessionExpired}
                />
              )}
            </>
          ) : null}
        </main>

        {/* Footer on every tab */}
        <footer className="mt-auto px-4 sm:px-6 lg:px-8 py-4 text-center text-[12px] text-[#86868b]">
          <div className="mx-auto max-w-[1440px]">
            <div>{UI_TEXT.footer.developedBy}</div>
          </div>
        </footer>
      </div>
    </div>
  );
}
