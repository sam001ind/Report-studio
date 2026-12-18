import { useEffect, lazy, Suspense } from 'react';
import { HashRouter as Router, Routes, Route, Navigate, useLocation } from 'react-router-dom';
import LandingPage from './pages/LandingPage';
import ErrorBoundary from './components/ErrorBoundary';
import { AuthProvider, useAuth } from './context/AuthContext';
import { ThemeProvider } from './context/ThemeContext';
import { startSupabaseKeepAlive } from './utils/supabaseKeepAlive';
import { enforceFrameProtection } from './utils/securityGuard';

// Code-split heavy tool pages on demand to keep initial load lightweight and buttery smooth
const StudioLayout = lazy(() => import('./pages/StudioLayout'));
const SchedulerPage = lazy(() => import('./pages/SchedulerPage'));
const RevaluationPage = lazy(() => import('./pages/RevaluationPage'));
const SplitterPage = lazy(() => import('./pages/SplitterPage'));
const MergerPage = lazy(() => import('./pages/MergerPage'));
const SllNominalPage = lazy(() => import('./pages/SllNominalPage'));
const QpStatementPage = lazy(() => import('./pages/QpStatementPage'));
const QpLabelPage = lazy(() => import('./pages/QpLabelPage'));
const DataComparisonPage = lazy(() => import('./pages/DataComparisonPage'));
const UrlShortenerPage = lazy(() => import('./pages/UrlShortenerPage'));
const ImageToolsPage = lazy(() => import('./pages/ImageToolsPage'));
const PdfToolsPage = lazy(() => import('./pages/PdfToolsPage'));
const AdmissionImportPage = lazy(() => import('./pages/AdmissionImportPage'));
const AdmissionRowWisePage = lazy(() => import('./pages/AdmissionRowWisePage'));
const CourseMasterImportPage = lazy(() => import('./pages/CourseMasterImportPage'));
const AffiliatedProgrammePage = lazy(() => import('./pages/AffiliatedProgrammePage'));
const AdesResultCalculatorPage = lazy(() => import('./pages/AdesResultCalculatorPage'));
const AdesSupplementaryCalculatorPage = lazy(() => import('./pages/AdesSupplementaryCalculatorPage'));
const AdesPassSimulationPage = lazy(() => import('./pages/AdesPassSimulationPage'));
const PaymentReconciliationPage = lazy(() => import('./pages/PaymentReconciliationPage'));
const CourseWiseVenueDatePage = lazy(() => import('./pages/CourseWiseVenueDatePage'));
const VenueDateCourseEmailPage = lazy(() => import('./pages/VenueDateCourseEmailPage'));
const MasterLookupDefinitionPage = lazy(() => import('./pages/MasterLookupDefinitionPage'));
const ConfisectionExamReportPage = lazy(() => import('./pages/ConfisectionExamReportPage'));
const DatabaseDumpExtractorPage = lazy(() => import('./pages/DatabaseDumpExtractorPage'));
const UrlRedirectHandler = lazy(() => import('./pages/UrlRedirectHandler'));
const AuthPage = lazy(() => import('./pages/AuthPage'));
const AdminDashboard = lazy(() => import('./pages/AdminDashboard'));

const LoadingFallback = () => (
  <div style={{
    minHeight: '100vh',
    width: '100vw',
    display: 'flex',
    flexDirection: 'column',
    alignItems: 'center',
    justifyContent: 'center',
    background: 'var(--bg)',
    color: 'var(--muted)',
    fontFamily: 'var(--font-family)',
    gap: '12px'
  }}>
    <div style={{
      width: '28px',
      height: '28px',
      border: '2.5px solid var(--line)',
      borderTopColor: 'var(--accent)',
      borderRadius: '50%',
      animation: 'rsSpin 0.7s linear infinite'
    }} />
    <style>{`
      @keyframes rsSpin {
        to { transform: rotate(360deg); }
      }
    `}</style>
    <span style={{ fontSize: '12px', fontWeight: 600 }}>Loading Module...</span>
  </div>
);

const ProtectedRoute = ({ children, requiredPermission }) => {
  const { user, profile, permissions, loading, signOut } = useAuth();
  const location = useLocation();

  if (loading) return <LoadingFallback />;
  if (!user) return <Navigate to="/auth" replace state={{ from: location }} />;

  if (requiredPermission && profile && !profile.is_admin && permissions && permissions[requiredPermission] === false) {
    return (
      <div style={{
        minHeight: '100vh',
        display: 'flex',
        flexDirection: 'column',
        alignItems: 'center',
        justifyContent: 'center',
        background: 'var(--bg)',
        color: 'var(--ink)',
        padding: '24px',
        textAlign: 'center',
        gap: '12px'
      }}>
        <h2 style={{ margin: 0 }}>Access Denied</h2>
        <p style={{ margin: 0, color: 'var(--muted)' }}>
          Your account ({user.email}) does not have permission to access this module.
        </p>
        <div style={{ display: 'flex', gap: '10px', marginTop: '8px' }}>
          <button
            type="button"
            onClick={() => signOut()}
            style={{
              padding: '9px 18px',
              borderRadius: '8px',
              border: '1px solid var(--line)',
              background: 'var(--panel)',
              color: 'var(--ink)',
              cursor: 'pointer',
              fontWeight: 600
            }}
          >
            Sign Out
          </button>
        </div>
      </div>
    );
  }

  return children;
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
        <strong style={{ color: '#d97706', display: 'block', marginBottom: '2px' }}>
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
        <IdleWarningBanner />
        <Router>
          <Suspense fallback={<LoadingFallback />}>
            <Routes>
              <Route path="/" element={
                <ProtectedRoute>
                  <LandingPage />
                </ProtectedRoute>
              } />
              <Route path="/auth" element={<AuthPage />} />
              <Route path="/admin" element={
                <ProtectedRoute>
                  <AdminDashboard />
                </ProtectedRoute>
              } />
              <Route path="/studio" element={
                <ProtectedRoute requiredPermission="can_access_studio">
                  <StudioLayout />
                </ProtectedRoute>
              } />
              <Route path="/revaluation" element={
                <ProtectedRoute requiredPermission="can_access_studio">
                  <RevaluationPage />
                </ProtectedRoute>
              } />
              <Route path="/splitter" element={
                <ProtectedRoute requiredPermission="can_access_studio">
                  <SplitterPage />
                </ProtectedRoute>
              } />
              <Route path="/excel-splitter" element={
                <ProtectedRoute requiredPermission="can_access_studio">
                  <SplitterPage />
                </ProtectedRoute>
              } />
              <Route path="/merger" element={
                <ProtectedRoute requiredPermission="can_access_studio">
                  <MergerPage />
                </ProtectedRoute>
              } />
              <Route path="/excel-merger" element={
                <ProtectedRoute requiredPermission="can_access_studio">
                  <MergerPage />
                </ProtectedRoute>
              } />
              <Route path="/sll-nominal" element={
                <ProtectedRoute requiredPermission="can_access_studio">
                  <SllNominalPage />
                </ProtectedRoute>
              } />
              <Route path="/qp-statement" element={
                <ProtectedRoute requiredPermission="can_access_studio">
                  <QpStatementPage />
                </ProtectedRoute>
              } />
              <Route path="/qp-label" element={
                <ProtectedRoute requiredPermission="can_access_studio">
                  <QpLabelPage />
                </ProtectedRoute>
              } />
              <Route path="/course-wise-venue-date" element={
                <ProtectedRoute requiredPermission="can_access_studio">
                  <CourseWiseVenueDatePage />
                </ProtectedRoute>
              } />
              <Route path="/course-venue-date-report" element={
                <ProtectedRoute requiredPermission="can_access_studio">
                  <CourseWiseVenueDatePage />
                </ProtectedRoute>
              } />
              <Route path="/dump-extractor" element={
                <ProtectedRoute requiredPermission="can_access_studio">
                  <DatabaseDumpExtractorPage />
                </ProtectedRoute>
              } />
              <Route path="/db-dump-extractor" element={
                <ProtectedRoute requiredPermission="can_access_studio">
                  <DatabaseDumpExtractorPage />
                </ProtectedRoute>
              } />
              <Route path="/compare" element={
                <ProtectedRoute requiredPermission="can_access_studio">
                  <DataComparisonPage />
                </ProtectedRoute>
              } />
              <Route path="/shortener" element={
                <ProtectedRoute requiredPermission="can_access_studio">
                  <UrlShortenerPage />
                </ProtectedRoute>
              } />
              <Route path="/image-tools" element={
                <ProtectedRoute requiredPermission="can_access_studio">
                  <ImageToolsPage />
                </ProtectedRoute>
              } />
              <Route path="/images" element={
                <ProtectedRoute requiredPermission="can_access_studio">
                  <ImageToolsPage />
                </ProtectedRoute>
              } />
              <Route path="/pdf-tools" element={
                <ProtectedRoute requiredPermission="can_access_studio">
                  <PdfToolsPage />
                </ProtectedRoute>
              } />
              <Route path="/pdf" element={
                <ProtectedRoute requiredPermission="can_access_studio">
                  <PdfToolsPage />
                </ProtectedRoute>
              } />
              <Route path="/admission-import" element={
                <ProtectedRoute requiredPermission="can_access_studio">
                  <AdmissionImportPage />
                </ProtectedRoute>
              } />
              <Route path="/admission" element={
                <ProtectedRoute requiredPermission="can_access_studio">
                  <AdmissionImportPage />
                </ProtectedRoute>
              } />
              <Route path="/admission-row-wise" element={
                <ProtectedRoute requiredPermission="can_access_studio">
                  <AdmissionRowWisePage />
                </ProtectedRoute>
              } />
              <Route path="/admission-report-maker-row-wise" element={
                <ProtectedRoute requiredPermission="can_access_studio">
                  <AdmissionRowWisePage />
                </ProtectedRoute>
              } />
              <Route path="/course-master-import" element={
                <ProtectedRoute requiredPermission="can_access_studio">
                  <CourseMasterImportPage />
                </ProtectedRoute>
              } />
              <Route path="/course-master" element={
                <ProtectedRoute requiredPermission="can_access_studio">
                  <CourseMasterImportPage />
                </ProtectedRoute>
              } />
              <Route path="/affiliated-programs" element={
                <ProtectedRoute requiredPermission="can_access_studio">
                  <AffiliatedProgrammePage />
                </ProtectedRoute>
              } />
              <Route path="/affiliated-programmes" element={
                <ProtectedRoute requiredPermission="can_access_studio">
                  <AffiliatedProgrammePage />
                </ProtectedRoute>
              } />
              <Route path="/affiliated" element={
                <ProtectedRoute requiredPermission="can_access_studio">
                  <AffiliatedProgrammePage />
                </ProtectedRoute>
              } />
              <Route path="/ades-result-calculator" element={
                <ProtectedRoute requiredPermission="can_access_studio">
                  <AdesResultCalculatorPage />
                </ProtectedRoute>
              } />
              <Route path="/ades-calculator" element={
                <ProtectedRoute requiredPermission="can_access_studio">
                  <AdesResultCalculatorPage />
                </ProtectedRoute>
              } />
              <Route path="/ades" element={
                <ProtectedRoute requiredPermission="can_access_studio">
                  <AdesResultCalculatorPage />
                </ProtectedRoute>
              } />
              <Route path="/ades-supplementary-calculator" element={
                <ProtectedRoute requiredPermission="can_access_studio">
                  <AdesSupplementaryCalculatorPage />
                </ProtectedRoute>
              } />
              <Route path="/ades-supplementary" element={
                <ProtectedRoute requiredPermission="can_access_studio">
                  <AdesSupplementaryCalculatorPage />
                </ProtectedRoute>
              } />
              <Route path="/supplementary-calculator" element={
                <ProtectedRoute requiredPermission="can_access_studio">
                  <AdesSupplementaryCalculatorPage />
                </ProtectedRoute>
              } />
              <Route path="/ades-pass-simulation" element={
                <ProtectedRoute requiredPermission="can_access_studio">
                  <AdesPassSimulationPage />
                </ProtectedRoute>
              } />
              <Route path="/pass-simulation" element={
                <ProtectedRoute requiredPermission="can_access_studio">
                  <AdesPassSimulationPage />
                </ProtectedRoute>
              } />
              <Route path="/ades-student-simulation" element={<Navigate to="/ades-pass-simulation?tab=student" replace />} />
              <Route path="/student-pass-simulation" element={<Navigate to="/ades-pass-simulation?tab=student" replace />} />
              <Route path="/payment-reconciler" element={
                <ProtectedRoute requiredPermission="can_access_studio">
                  <PaymentReconciliationPage />
                </ProtectedRoute>
              } />
              <Route path="/payment-reconciliation" element={
                <ProtectedRoute requiredPermission="can_access_studio">
                  <PaymentReconciliationPage />
                </ProtectedRoute>
              } />
              <Route path="/fee-reconciliation" element={
                <ProtectedRoute requiredPermission="can_access_studio">
                  <PaymentReconciliationPage />
                </ProtectedRoute>
              } />
              <Route path="/ups-reconciler" element={
                <ProtectedRoute requiredPermission="can_access_studio">
                  <PaymentReconciliationPage />
                </ProtectedRoute>
              } />
              <Route path="/venue-date-course-email" element={
                <ProtectedRoute requiredPermission="can_access_studio">
                  <VenueDateCourseEmailPage />
                </ProtectedRoute>
              } />
              <Route path="/venue-date-course-college-email" element={
                <ProtectedRoute requiredPermission="can_access_studio">
                  <VenueDateCourseEmailPage />
                </ProtectedRoute>
              } />
              <Route path="/master-definitions" element={
                <ProtectedRoute requiredPermission="can_access_studio">
                  <MasterLookupDefinitionPage />
                </ProtectedRoute>
              } />
              <Route path="/programme-college-definition" element={
                <ProtectedRoute requiredPermission="can_access_studio">
                  <MasterLookupDefinitionPage />
                </ProtectedRoute>
              } />
              <Route path="/master-lookups" element={
                <ProtectedRoute requiredPermission="can_access_studio">
                  <MasterLookupDefinitionPage />
                </ProtectedRoute>
              } />
              <Route path="/lookup-manager" element={
                <ProtectedRoute requiredPermission="can_access_studio">
                  <MasterLookupDefinitionPage />
                </ProtectedRoute>
              } />
              <Route path="/confisection-exam-report" element={
                <ProtectedRoute requiredPermission="can_access_studio">
                  <ConfisectionExamReportPage />
                </ProtectedRoute>
              } />
              <Route path="/confisection-report" element={
                <ProtectedRoute requiredPermission="can_access_studio">
                  <ConfisectionExamReportPage />
                </ProtectedRoute>
              } />
              <Route path="/confi-exam-report" element={
                <ProtectedRoute requiredPermission="can_access_studio">
                  <ConfisectionExamReportPage />
                </ProtectedRoute>
              } />
              <Route path="/s/:code" element={
                <ProtectedRoute requiredPermission="can_access_studio">
                  <UrlRedirectHandler />
                </ProtectedRoute>
              } />
              <Route path="/scheduler" element={
                <ProtectedRoute requiredPermission="can_access_scheduler">
                  <SchedulerPage />
                </ProtectedRoute>
              } />
              <Route path="*" element={<Navigate to="/" replace />} />
            </Routes>
          </Suspense>
        </Router>
        </AuthProvider>
      </ThemeProvider>
    </ErrorBoundary>
  );
}

export default App;
