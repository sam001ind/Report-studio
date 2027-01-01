import { useEffect, lazy, Suspense } from 'react';
import { HashRouter as Router, Routes, Route, Navigate, Link, useLocation } from 'react-router-dom';
import { ShieldAlert, ArrowLeft, LogOut } from 'lucide-react';
import LandingPage from './pages/LandingPage';
import ErrorBoundary from './components/ErrorBoundary';
import { FeedbackHost } from './components/ui/feedback';
import ThemeToggle from './components/ThemeToggle';
import { AuthProvider, useAuth } from './context/AuthContext';
import { ThemeProvider } from './context/ThemeContext';
import { ToolCatalogProvider } from './context/ToolCatalogContext';
import { startSupabaseKeepAlive } from './utils/supabaseKeepAlive';
import { enforceFrameProtection } from './utils/securityGuard';
import ToolSwitcher from './components/ToolSwitcher';
import { TOOL_CATALOG, isToolAllowedForUser } from './data/toolCatalog';
import { TOOL_PAGE_LOADERS } from './utils/toolPages';
import { installFileDrop } from './utils/fileDrop';
import { installPageShortcuts } from './utils/pageShortcuts';
import { rememberRecentTool } from './utils/toolNav';
import { installActivityCapture, logActivity, setCurrentTool } from './utils/activityLog';

// Each tool page is a separate download; see utils/toolPages.js
const StudioLayout = lazy(TOOL_PAGE_LOADERS.studio);
const SchedulerPage = lazy(TOOL_PAGE_LOADERS.scheduler);
const RevaluationPage = lazy(TOOL_PAGE_LOADERS.revaluation);
const SplitterPage = lazy(TOOL_PAGE_LOADERS.splitter);
const MergerPage = lazy(TOOL_PAGE_LOADERS.merger);
const SllNominalPage = lazy(TOOL_PAGE_LOADERS['sll-nominal']);
const QpStatementPage = lazy(TOOL_PAGE_LOADERS['qp-statement']);
const QpLabelPage = lazy(TOOL_PAGE_LOADERS['qp-label']);
const DataComparisonPage = lazy(TOOL_PAGE_LOADERS.compare);
const UrlShortenerPage = lazy(TOOL_PAGE_LOADERS.shortener);
const ImageToolsPage = lazy(TOOL_PAGE_LOADERS['image-tools']);
const PdfToolsPage = lazy(TOOL_PAGE_LOADERS['pdf-tools']);
const AdmissionImportPage = lazy(TOOL_PAGE_LOADERS['admission-import']);
const AdmissionRowWisePage = lazy(TOOL_PAGE_LOADERS['admission-row-wise']);
const CourseMasterImportPage = lazy(TOOL_PAGE_LOADERS['course-master-import']);
const AffiliatedProgrammePage = lazy(TOOL_PAGE_LOADERS['affiliated-programs']);
const AdesResultCalculatorPage = lazy(TOOL_PAGE_LOADERS['ades-result-calculator']);
const AdesSupplementaryCalculatorPage = lazy(TOOL_PAGE_LOADERS['ades-supplementary-calculator']);
const AdesPassSimulationPage = lazy(TOOL_PAGE_LOADERS['ades-pass-simulation']);
const PaymentReconciliationPage = lazy(TOOL_PAGE_LOADERS['payment-reconciler']);
const CourseWiseVenueDatePage = lazy(TOOL_PAGE_LOADERS['course-wise-venue-date']);
const MasterLookupDefinitionPage = lazy(TOOL_PAGE_LOADERS['master-definitions']);
const ConfisectionExamReportPage = lazy(TOOL_PAGE_LOADERS['confisection-exam-report']);
const StudentCourseAggregatorPage = lazy(TOOL_PAGE_LOADERS['student-course-aggregator']);
const SeatNumberGeneratorPage = lazy(TOOL_PAGE_LOADERS['seat-number-generator']);
const DatabaseDumpExtractorPage = lazy(TOOL_PAGE_LOADERS['dump-extractor']);
const VenueDateCourseEmailPage = lazy(() => import('./pages/VenueDateCourseEmailPage'));
const UrlRedirectHandler = lazy(() => import('./pages/UrlRedirectHandler'));
const AuthPage = lazy(() => import('./pages/AuthPage'));
const AdminDashboard = lazy(() => import('./pages/AdminDashboard'));

const LoadingFallback = () => (
  <div style={{
    minHeight: '100vh',
    width: '100%',
    display: 'flex',
    flexDirection: 'column',
    alignItems: 'center',
    justifyContent: 'center',
    background: 'var(--bg)',
    color: 'var(--muted)',
    fontFamily: 'var(--font-family)',
    gap: '14px'
  }}>
    <div style={{ position: 'relative', width: '44px', height: '44px', display: 'flex', alignItems: 'center', justifyContent: 'center' }}>
      <div
        className="spin"
        style={{
          position: 'absolute',
          inset: 0,
          border: '2.5px solid var(--line)',
          borderTopColor: 'var(--accent)',
          borderRadius: '50%'
        }}
      />
      <div
        className="og-brand-mark"
        style={{
          width: '26px',
          height: '26px',
          borderRadius: '7px',
          display: 'flex',
          alignItems: 'center',
          justifyContent: 'center',
          fontSize: '10px',
          fontWeight: 800
        }}
      >
        OG
      </div>
    </div>
    <span style={{ fontSize: '12.5px', fontWeight: 600, letterSpacing: '0.01em' }}>Loading Module...</span>
  </div>
);

// Records one "opened tool" (or "access denied") entry per visit and tags later
// uploads/exports with the tool they happened in.
const lastToolEvent = { key: '', at: 0 };
const ToolActivityTracker = ({ toolKey, denied }) => {
  const location = useLocation();
  const { profile, permissions } = useAuth();
  const accessKnown = Boolean(profile && permissions);
  useEffect(() => {
    if (!toolKey) return undefined;
    // Wait until access is known so a brief loading state is not logged as "denied"
    if (denied && !accessKnown) return undefined;
    // React StrictMode and quick re-renders can mount twice; record one event
    const eventKey = `${denied ? 'denied' : 'open'}:${toolKey}`;
    const now = Date.now();
    const duplicate = lastToolEvent.key === eventKey && now - lastToolEvent.at < 2000;
    lastToolEvent.key = eventKey;
    lastToolEvent.at = now;
    if (denied) {
      if (duplicate) return undefined;
      logActivity('access_denied', {
        category: 'navigation',
        severity: 'warning',
        toolKey,
        target: location.pathname
      });
      return undefined;
    }
    setCurrentTool(toolKey);
    const tool = TOOL_CATALOG.find((t) => t.key === toolKey);
    if (tool) rememberRecentTool(tool.key);
    document.title = tool ? `${tool.title} · OpsGrid` : 'Admin · OpsGrid';
    if (!duplicate) logActivity('tool_open', { category: 'navigation', toolKey, target: location.pathname });
    return () => {
      setCurrentTool(null);
      document.title = 'OpsGrid Workbench';
    };
    // Only once per tool visit, not on every query-string change
    // eslint-disable-next-line react-hooks/exhaustive-deps
  }, [toolKey, denied, accessKnown]);
  return null;
};

const ProtectedRoute = ({ children, requiredPermission, toolKey, trackAs }) => {
  const { user, profile, permissions, loading, signOut } = useAuth();
  const location = useLocation();

  if (loading) return <LoadingFallback />;
  if (!user) return <Navigate to="/auth" replace state={{ from: location }} />;
  // Access details arrive a moment after the session; avoid flashing "Access Denied"
  if (toolKey && !permissions) return <LoadingFallback />;

  const toolPermitted = toolKey
    ? isToolAllowedForUser(toolKey, profile, permissions)
    : true;
  const legacyPermitted =
    !requiredPermission ||
    profile?.is_admin ||
    Array.isArray(permissions?.allowed_tools) ||
    permissions?.[requiredPermission] !== false;

  if ((toolKey && !toolPermitted) || (!toolKey && !legacyPermitted)) {
    return (
      <>
      <ToolActivityTracker toolKey={toolKey} denied />
      <div
        className="og-auth-mesh"
        style={{
          minHeight: '100vh',
          display: 'flex',
          flexDirection: 'column',
          alignItems: 'center',
          justifyContent: 'center',
          color: 'var(--ink)',
          padding: '68px 20px 28px',
          position: 'relative'
        }}
      >
        <div style={{ position: 'absolute', top: '16px', right: '20px', zIndex: 5 }}>
          <ThemeToggle />
        </div>
        <div
          className="card"
          style={{
            maxWidth: '460px',
            width: '100%',
            textAlign: 'center',
            padding: '32px 28px',
            borderRadius: '18px',
            boxShadow: 'var(--shadow)'
          }}
        >
          <div
            style={{
              width: '52px',
              height: '52px',
              borderRadius: '14px',
              background: 'var(--danger-soft)',
              color: 'var(--danger-ink)',
              border: '1px solid var(--danger)',
              display: 'inline-flex',
              alignItems: 'center',
              justifyContent: 'center',
              marginBottom: '14px'
            }}
          >
            <ShieldAlert size={24} />
          </div>
          <h2 style={{ margin: '0 0 8px 0', color: 'var(--ink)' }}>Access Denied</h2>
          <p style={{ margin: '0 0 20px 0', color: 'var(--muted)', fontSize: '13.5px', lineHeight: 1.55 }}>
            Your account (<strong style={{ color: 'var(--ink)' }}>{user.email}</strong>) does not have permission to access this module.
          </p>
          <div style={{ display: 'flex', gap: '10px', justifyContent: 'center', flexWrap: 'wrap' }}>
            <Link to="/" className="button" style={{ padding: '9px 18px' }}>
              <ArrowLeft size={14} /> Back to Portal
            </Link>
            <button
              type="button"
              className="secondary"
              onClick={() => signOut()}
              style={{ display: 'inline-flex', alignItems: 'center', gap: '6px', padding: '9px 18px' }}
            >
              <LogOut size={14} /> Sign Out
            </button>
          </div>
        </div>
      </div>
      </>
    );
  }

  return (
    <>
      <ToolActivityTracker toolKey={toolKey || trackAs} />
      {children}
    </>
  );
};

const IdleWarningBanner = () => {
  const { user, idleWarningSeconds, resetIdleTimer, signOut } = useAuth() || {};
  if (!user || idleWarningSeconds === null) return null;
  return (
    <div style={{
      position: 'fixed',
      bottom: '20px',
      right: '20px',
      zIndex: 99999,
      background: 'var(--panel)',
      border: '1px solid #f59e0b',
      borderRadius: '12px',
      padding: '14px 16px',
      boxShadow: '0 12px 32px rgba(0,0,0,0.28)',
      display: 'flex',
      alignItems: 'center',
      gap: '12px',
      maxWidth: '380px',
      color: 'var(--ink)',
      fontSize: '12.5px'
    }}>
      <div style={{ flex: 1 }}>
        <strong style={{ color: 'var(--warning-ink)', display: 'block', marginBottom: '2px' }}>
          Inactivity Auto-Lock ({idleWarningSeconds}s)
        </strong>
        Session will lock and wipe encrypted local caches soon.
      </div>
      <button
        type="button"
        onClick={resetIdleTimer}
        style={{
          padding: '6px 10px',
          borderRadius: '7px',
          border: 'none',
          background: 'var(--accent)',
          color: 'white',
          fontWeight: 700,
          fontSize: '11.5px',
          cursor: 'pointer'
        }}
      >
        Keep Active
      </button>
      <button
        type="button"
        onClick={() => signOut()}
        style={{
          padding: '6px 10px',
          borderRadius: '7px',
          border: '1px solid var(--line)',
          background: 'var(--bg)',
          color: 'var(--ink)',
          fontWeight: 600,
          fontSize: '11.5px',
          cursor: 'pointer'
        }}
      >
        Lock
      </button>
    </div>
  );
};

function App() {
  useEffect(() => {
    enforceFrameProtection();
    installActivityCapture();
    installFileDrop();
    installPageShortcuts();
    const isElectron = !!(window.electronAPI?.isDesktop || /Electron/i.test(navigator.userAgent));
    const isMac = (window.electronAPI?.platform === 'darwin') || /Mac/i.test(navigator.userAgent) || /Mac/i.test(navigator.platform);
    if (isElectron && isMac) {
      document.body.classList.add('is-electron-mac');
      document.documentElement.classList.add('is-electron-mac');
    }
    const stopKeepAlive = startSupabaseKeepAlive(5 * 60 * 1000); // Heartbeat ping every 5 minutes
    return () => stopKeepAlive();
  }, []);

  return (
    <ErrorBoundary>
      <ThemeProvider>
      <AuthProvider>
      <ToolCatalogProvider>
        <IdleWarningBanner />
        <FeedbackHost />
        <Router>
          <ToolSwitcher />
          <Suspense fallback={<LoadingFallback />}>
            <Routes>
              <Route path="/" element={
                <ProtectedRoute>
                  <LandingPage />
                </ProtectedRoute>
              } />
              <Route path="/auth" element={<AuthPage />} />
              <Route path="/admin" element={
                <ProtectedRoute trackAs="admin">
                  <AdminDashboard />
                </ProtectedRoute>
              } />
              <Route path="/studio" element={
                <ProtectedRoute requiredPermission="can_access_studio" toolKey="studio">
                  <StudioLayout />
                </ProtectedRoute>
              } />
              <Route path="/revaluation" element={
                <ProtectedRoute requiredPermission="can_access_studio" toolKey="revaluation">
                  <RevaluationPage />
                </ProtectedRoute>
              } />
              <Route path="/splitter" element={
                <ProtectedRoute requiredPermission="can_access_studio" toolKey="splitter">
                  <SplitterPage />
                </ProtectedRoute>
              } />
              <Route path="/excel-splitter" element={
                <ProtectedRoute requiredPermission="can_access_studio" toolKey="splitter">
                  <SplitterPage />
                </ProtectedRoute>
              } />
              <Route path="/merger" element={
                <ProtectedRoute requiredPermission="can_access_studio" toolKey="merger">
                  <MergerPage />
                </ProtectedRoute>
              } />
              <Route path="/excel-merger" element={
                <ProtectedRoute requiredPermission="can_access_studio" toolKey="merger">
                  <MergerPage />
                </ProtectedRoute>
              } />
              <Route path="/sll-nominal" element={
                <ProtectedRoute requiredPermission="can_access_studio" toolKey="sll-nominal">
                  <SllNominalPage />
                </ProtectedRoute>
              } />
              <Route path="/qp-statement" element={
                <ProtectedRoute requiredPermission="can_access_studio" toolKey="qp-statement">
                  <QpStatementPage />
                </ProtectedRoute>
              } />
              <Route path="/qp-label" element={
                <ProtectedRoute requiredPermission="can_access_studio" toolKey="qp-label">
                  <QpLabelPage />
                </ProtectedRoute>
              } />
              <Route path="/course-wise-venue-date" element={
                <ProtectedRoute requiredPermission="can_access_studio" toolKey="course-wise-venue-date">
                  <CourseWiseVenueDatePage />
                </ProtectedRoute>
              } />
              <Route path="/course-venue-date-report" element={
                <ProtectedRoute requiredPermission="can_access_studio" toolKey="course-wise-venue-date">
                  <CourseWiseVenueDatePage />
                </ProtectedRoute>
              } />
              <Route path="/dump-extractor" element={
                <ProtectedRoute requiredPermission="can_access_studio" toolKey="dump-extractor">
                  <DatabaseDumpExtractorPage />
                </ProtectedRoute>
              } />
              <Route path="/db-dump-extractor" element={
                <ProtectedRoute requiredPermission="can_access_studio" toolKey="dump-extractor">
                  <DatabaseDumpExtractorPage />
                </ProtectedRoute>
              } />
              <Route path="/compare" element={
                <ProtectedRoute requiredPermission="can_access_studio" toolKey="compare">
                  <DataComparisonPage />
                </ProtectedRoute>
              } />
              <Route path="/shortener" element={
                <ProtectedRoute requiredPermission="can_access_studio" toolKey="shortener">
                  <UrlShortenerPage />
                </ProtectedRoute>
              } />
              <Route path="/image-tools" element={
                <ProtectedRoute requiredPermission="can_access_studio" toolKey="image-tools">
                  <ImageToolsPage />
                </ProtectedRoute>
              } />
              <Route path="/images" element={
                <ProtectedRoute requiredPermission="can_access_studio" toolKey="image-tools">
                  <ImageToolsPage />
                </ProtectedRoute>
              } />
              <Route path="/pdf-tools" element={
                <ProtectedRoute requiredPermission="can_access_studio" toolKey="pdf-tools">
                  <PdfToolsPage />
                </ProtectedRoute>
              } />
              <Route path="/pdf" element={
                <ProtectedRoute requiredPermission="can_access_studio" toolKey="pdf-tools">
                  <PdfToolsPage />
                </ProtectedRoute>
              } />
              <Route path="/admission-import" element={
                <ProtectedRoute requiredPermission="can_access_studio" toolKey="admission-import">
                  <AdmissionImportPage />
                </ProtectedRoute>
              } />
              <Route path="/admission" element={
                <ProtectedRoute requiredPermission="can_access_studio" toolKey="admission-import">
                  <AdmissionImportPage />
                </ProtectedRoute>
              } />
              <Route path="/admission-row-wise" element={
                <ProtectedRoute requiredPermission="can_access_studio" toolKey="admission-row-wise">
                  <AdmissionRowWisePage />
                </ProtectedRoute>
              } />
              <Route path="/admission-report-maker-row-wise" element={
                <ProtectedRoute requiredPermission="can_access_studio" toolKey="admission-row-wise">
                  <AdmissionRowWisePage />
                </ProtectedRoute>
              } />
              <Route path="/course-master-import" element={
                <ProtectedRoute requiredPermission="can_access_studio" toolKey="course-master-import">
                  <CourseMasterImportPage />
                </ProtectedRoute>
              } />
              <Route path="/course-master" element={
                <ProtectedRoute requiredPermission="can_access_studio" toolKey="course-master-import">
                  <CourseMasterImportPage />
                </ProtectedRoute>
              } />
              <Route path="/affiliated-programs" element={
                <ProtectedRoute requiredPermission="can_access_studio" toolKey="affiliated-programs">
                  <AffiliatedProgrammePage />
                </ProtectedRoute>
              } />
              <Route path="/affiliated-programmes" element={
                <ProtectedRoute requiredPermission="can_access_studio" toolKey="affiliated-programs">
                  <AffiliatedProgrammePage />
                </ProtectedRoute>
              } />
              <Route path="/affiliated" element={
                <ProtectedRoute requiredPermission="can_access_studio" toolKey="affiliated-programs">
                  <AffiliatedProgrammePage />
                </ProtectedRoute>
              } />
              <Route path="/ades-result-calculator" element={
                <ProtectedRoute requiredPermission="can_access_studio" toolKey="ades-result-calculator">
                  <AdesResultCalculatorPage />
                </ProtectedRoute>
              } />
              <Route path="/ades-calculator" element={
                <ProtectedRoute requiredPermission="can_access_studio" toolKey="ades-result-calculator">
                  <AdesResultCalculatorPage />
                </ProtectedRoute>
              } />
              <Route path="/ades" element={
                <ProtectedRoute requiredPermission="can_access_studio" toolKey="ades-result-calculator">
                  <AdesResultCalculatorPage />
                </ProtectedRoute>
              } />
              <Route path="/ades-supplementary-calculator" element={
                <ProtectedRoute requiredPermission="can_access_studio" toolKey="ades-supplementary-calculator">
                  <AdesSupplementaryCalculatorPage />
                </ProtectedRoute>
              } />
              <Route path="/ades-supplementary" element={
                <ProtectedRoute requiredPermission="can_access_studio" toolKey="ades-supplementary-calculator">
                  <AdesSupplementaryCalculatorPage />
                </ProtectedRoute>
              } />
              <Route path="/supplementary-calculator" element={
                <ProtectedRoute requiredPermission="can_access_studio" toolKey="ades-supplementary-calculator">
                  <AdesSupplementaryCalculatorPage />
                </ProtectedRoute>
              } />
              <Route path="/ades-pass-simulation" element={
                <ProtectedRoute requiredPermission="can_access_studio" toolKey="ades-pass-simulation">
                  <AdesPassSimulationPage />
                </ProtectedRoute>
              } />
              <Route path="/pass-simulation" element={
                <ProtectedRoute requiredPermission="can_access_studio" toolKey="ades-pass-simulation">
                  <AdesPassSimulationPage />
                </ProtectedRoute>
              } />
              <Route path="/ades-student-simulation" element={<Navigate to="/ades-pass-simulation?tab=student" replace />} />
              <Route path="/student-pass-simulation" element={<Navigate to="/ades-pass-simulation?tab=student" replace />} />
              <Route path="/payment-reconciler" element={
                <ProtectedRoute requiredPermission="can_access_studio" toolKey="payment-reconciler">
                  <PaymentReconciliationPage />
                </ProtectedRoute>
              } />
              <Route path="/payment-reconciliation" element={
                <ProtectedRoute requiredPermission="can_access_studio" toolKey="payment-reconciler">
                  <PaymentReconciliationPage />
                </ProtectedRoute>
              } />
              <Route path="/fee-reconciliation" element={
                <ProtectedRoute requiredPermission="can_access_studio" toolKey="payment-reconciler">
                  <PaymentReconciliationPage />
                </ProtectedRoute>
              } />
              <Route path="/ups-reconciler" element={
                <ProtectedRoute requiredPermission="can_access_studio" toolKey="payment-reconciler">
                  <PaymentReconciliationPage />
                </ProtectedRoute>
              } />
              <Route path="/venue-date-course-email" element={
                <ProtectedRoute requiredPermission="can_access_studio" toolKey="confisection-exam-report">
                  <VenueDateCourseEmailPage />
                </ProtectedRoute>
              } />
              <Route path="/venue-date-course-college-email" element={
                <ProtectedRoute requiredPermission="can_access_studio" toolKey="confisection-exam-report">
                  <VenueDateCourseEmailPage />
                </ProtectedRoute>
              } />
              <Route path="/master-definitions" element={
                <ProtectedRoute requiredPermission="can_access_studio" toolKey="master-definitions">
                  <MasterLookupDefinitionPage />
                </ProtectedRoute>
              } />
              <Route path="/programme-college-definition" element={
                <ProtectedRoute requiredPermission="can_access_studio" toolKey="master-definitions">
                  <MasterLookupDefinitionPage />
                </ProtectedRoute>
              } />
              <Route path="/master-lookups" element={
                <ProtectedRoute requiredPermission="can_access_studio" toolKey="master-definitions">
                  <MasterLookupDefinitionPage />
                </ProtectedRoute>
              } />
              <Route path="/lookup-manager" element={
                <ProtectedRoute requiredPermission="can_access_studio" toolKey="master-definitions">
                  <MasterLookupDefinitionPage />
                </ProtectedRoute>
              } />
              <Route path="/confisection-exam-report" element={
                <ProtectedRoute requiredPermission="can_access_studio" toolKey="confisection-exam-report">
                  <ConfisectionExamReportPage />
                </ProtectedRoute>
              } />
              <Route path="/confisection-report" element={
                <ProtectedRoute requiredPermission="can_access_studio" toolKey="confisection-exam-report">
                  <ConfisectionExamReportPage />
                </ProtectedRoute>
              } />
              <Route path="/confi-exam-report" element={
                <ProtectedRoute requiredPermission="can_access_studio" toolKey="confisection-exam-report">
                  <ConfisectionExamReportPage />
                </ProtectedRoute>
              } />
              <Route path="/student-course-aggregator" element={
                <ProtectedRoute requiredPermission="can_access_studio" toolKey="student-course-aggregator">
                  <StudentCourseAggregatorPage />
                </ProtectedRoute>
              } />
              <Route path="/seat-number-generator" element={
                <ProtectedRoute requiredPermission="can_access_studio" toolKey="seat-number-generator">
                  <SeatNumberGeneratorPage />
                </ProtectedRoute>
              } />
              <Route path="/s/:code" element={
                <ProtectedRoute requiredPermission="can_access_studio" toolKey="shortener">
                  <UrlRedirectHandler />
                </ProtectedRoute>
              } />
              <Route path="/scheduler" element={
                <ProtectedRoute requiredPermission="can_access_scheduler" toolKey="scheduler">
                  <SchedulerPage />
                </ProtectedRoute>
              } />
              <Route path="*" element={<Navigate to="/" replace />} />
            </Routes>
          </Suspense>
        </Router>
      </ToolCatalogProvider>
      </AuthProvider>
      </ThemeProvider>
    </ErrorBoundary>
  );
}

export default App;
