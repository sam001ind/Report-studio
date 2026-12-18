import { useState, useMemo, useRef, useEffect } from 'react';
import { useNavigate } from 'react-router-dom';
import {
  FileDown,
  FileStack,
  LayoutTemplate,
  TableProperties,
  CalendarDays,
  FileText,
  CalendarRange,
  GitCompare,
  Link as LinkIcon,
  Sparkles,
  Database,
  BookOpen,
  Building2,
  Calculator,
  CreditCard,
  HelpCircle,
  X,
  ArrowRight,
  Mail,
  SlidersHorizontal,
  ShieldCheck,
  TrendingUp,
  LogOut,
  Shield,
  Search,
  Lock
} from 'lucide-react';
import { useAuth } from '../context/AuthContext';
import ThemeToggle from '../components/ThemeToggle';
import { TOOL_GUIDES } from '../data/toolGuides';

const CATEGORIES = [
  { id: 'all', label: 'All Modules' },
  { id: 'exams', label: 'Exams & Results' },
  { id: 'admissions', label: 'Admissions & Masters' },
  { id: 'finance', label: 'Finance & Data Ops' },
  { id: 'utilities', label: 'Document & Link Utilities' }
];

const CATEGORY_META = {
  exams: { label: 'Exams & Results', accent: '#6366f1', tint: 'rgba(99, 102, 241, 0.12)' },
  admissions: { label: 'Admissions & Masters', accent: '#0284c7', tint: 'rgba(2, 132, 199, 0.12)' },
  finance: { label: 'Finance & Data Ops', accent: '#059669', tint: 'rgba(5, 150, 105, 0.12)' },
  utilities: { label: 'Utilities & Docs', accent: '#d97706', tint: 'rgba(217, 119, 6, 0.12)' }
};

const TOOL_CATALOG = [
  {
    key: 'studio',
    route: '/studio',
    category: 'utilities',
    title: 'Custom Template Builder',
    description: 'Build custom data-driven templates and generate hundreds of printable reports in seconds.',
    icon: LayoutTemplate,
    guideKey: 'studio',
    keywords: 'template pdf print custom generator studio'
  },
  {
    key: 'revaluation',
    route: '/revaluation',
    category: 'exams',
    title: 'Revaluation',
    description: 'Merge multiple application reports with result sheets or even-sem camp reports, ADES Register numbers, and B_Faculty directories.',
    icon: TableProperties,
    guideKey: 'revaluation',
    keywords: 'odd even camp revaluation ades register faculty'
  },
  {
    key: 'splitter',
    route: '/splitter',
    category: 'finance',
    title: 'Excel Lot Splitter',
    description: 'Split a large Excel worksheet into smaller lots/chunks and download them bundled in a ZIP archive.',
    icon: FileDown,
    guideKey: 'splitter',
    keywords: 'split batch chunks zip excel'
  },
  {
    key: 'merger',
    route: '/merger',
    category: 'finance',
    title: 'Excel Sheet Merger',
    description: 'Combine multiple Excel sheets into a single document with file origin tracking and custom headers.',
    icon: FileStack,
    guideKey: 'merger',
    keywords: 'merge combine append excel csv'
  },
  {
    key: 'sll-nominal',
    route: '/sll-nominal',
    category: 'exams',
    title: 'Venue-Wise Nominal Roll',
    description: 'Generate venue-wise nominal roll sheets and PDFs with merged student registration cells.',
    icon: FileText,
    guideKey: 'sll-nominal',
    keywords: 'nominal roll attendance hall ticket venue'
  },
  {
    key: 'qp-statement',
    route: '/qp-statement',
    category: 'exams',
    title: 'QP Statement Report',
    description: 'Compile daily printing lists and venue packing slips for examination question papers.',
    icon: CalendarRange,
    guideKey: 'qp-statement',
    keywords: 'question paper packet buffer print slip'
  },
  {
    key: 'qp-label',
    route: '/qp-label',
    category: 'exams',
    title: 'QP Label Generator',
    description: 'Generate packet covers and Question Paper envelope labels sorted by center and subject.',
    icon: TableProperties,
    guideKey: 'qp-label',
    keywords: 'envelope sticker label center venue'
  },
  {
    key: 'course-wise-venue-date',
    route: '/course-wise-venue-date',
    category: 'exams',
    title: 'Course Wise Venue Wise Datewise Report',
    description: 'Merge student pre-exam registration rosters with timetables into structured course allocations with candidate counts and verification keys.',
    icon: CalendarDays,
    guideKey: 'course-wise-venue-date',
    keywords: 'timetable pre-exam allocation count date'
  },
  {
    key: 'dump-extractor',
    route: '/dump-extractor',
    category: 'finance',
    title: 'Database Dump & Backup Extractor',
    description: 'Convert PostgreSQL COPY dumps, MySQL INSERT INTO, and SQL backup files (.dump, .sql, .bak) into structured Excel (.xlsx) workbooks with formats intact.',
    icon: Database,
    guideKey: 'dump-extractor',
    keywords: 'postgres sql mysql dump backup xlsx'
  },
  {
    key: 'compare',
    route: '/compare',
    category: 'finance',
    title: 'Data Comparison & Reconciliation',
    description: 'Fuzzy match & compare Excel datasets, identify partial matches, detect discrepancies, and export audit reports.',
    icon: GitCompare,
    guideKey: 'compare',
    keywords: 'diff audit exact match partial compare'
  },
  {
    key: 'shortener',
    route: '/shortener',
    category: 'utilities',
    title: 'URL Shortener & QR Studio',
    description: 'Create short links, custom aliases, high-res QR codes, and batch-shorten entire Excel roster columns.',
    icon: LinkIcon,
    guideKey: 'shortener',
    keywords: 'qr code short link alias url'
  },
  {
    key: 'image-tools',
    route: '/image-tools',
    category: 'utilities',
    title: 'Image Tools & Signature Studio',
    description: 'Clean signatures from paper, compress, resize, crop, upscale, watermark, blur sensitive data, and convert formats locally.',
    icon: Sparkles,
    guideKey: 'image-tools',
    keywords: 'signature resize compress crop png jpg'
  },
  {
    key: 'pdf-tools',
    route: '/pdf-tools',
    category: 'utilities',
    title: 'PDF Tool Studio',
    description: 'Merge, split, compress, watermark, rotate, stamp signatures, add page numbers, and convert images to PDF.',
    icon: FileText,
    guideKey: 'pdf-tools',
    keywords: 'pdf merge split compress watermark stamp'
  },
  {
    key: 'admission-import',
    route: '/admission-import',
    category: 'admissions',
    title: 'Admission Import',
    description: 'Automate ingestion, sequence-agnostic schema normalization, lookup enrichment, and export to 40-column master XLSX.',
    icon: Database,
    guideKey: 'admission-import',
    keywords: 'admission dob yy-mm-dd workflowid collegeid'
  },
  {
    key: 'admission-row-wise',
    route: '/admission-row-wise',
    category: 'admissions',
    title: 'Admission report maker - Row Wise',
    description: 'Reshape wide admission spreadsheets with repeated course columns (CourseCode1..N) into normalized row-by-row course allocations.',
    icon: Database,
    guideKey: 'admission-row-wise',
    keywords: 'row wise pivot parentgroup coursecode'
  },
  {
    key: 'course-master-import',
    route: '/course-master-import',
    category: 'admissions',
    title: 'Course Master Import',
    description: 'Process course syllabus matrices into 37 standardized master columns with optional DSC 1 / 2 duplication and multi-subject exports.',
    icon: BookOpen,
    guideKey: 'course-master-import',
    keywords: 'course master syllabus groupmax dsc fyugp'
  },
  {
    key: 'affiliated-programs',
    route: '/affiliated-programs',
    category: 'admissions',
    title: 'Affiliated programme details',
    description: 'Split and explode comma-separated course details, extract course codes, names, programme year, and semester term.',
    icon: Building2,
    guideKey: 'affiliated-programs',
    keywords: 'affiliated programme course term semester'
  },
  {
    key: 'ades-result-calculator',
    route: '/ades-result-calculator',
    category: 'exams',
    title: 'ADES Result Calculator (Regular)',
    description: 'Aggregate regular student-course assessments with ESE (30% rule), CE, and 35% aggregate pass logic across 30 master columns.',
    icon: Calculator,
    guideKey: 'ades-result-calculator',
    keywords: 'ades regular result ese ce moderation'
  },
  {
    key: 'ades-supplementary-calculator',
    route: '/ades-supplementary-calculator',
    category: 'exams',
    title: 'ADES Supplementary / Improvement',
    description: 'Aggregate supplementary and improvement exams with multi-event historical carry-forward for CE and ESE components.',
    icon: Calculator,
    guideKey: 'ades-supplementary-calculator',
    accentOverride: '#6366f1',
    keywords: 'ades supplementary improvement historical'
  },
  {
    key: 'ades-pass-simulation',
    route: '/ades-pass-simulation',
    category: 'exams',
    title: 'ADES Pass Simulation (+0 to +10)',
    description: 'Course-wise & student-wise pass simulation across +0 to +10 moderation marks with exception sheets, comparison views, and official PDF statistics.',
    icon: TrendingUp,
    guideKey: 'ades-pass-simulation',
    accentOverride: '#10b981',
    keywords: 'simulation +0 +10 grace pdf statistics rescued'
  },
  {
    key: 'scheduler',
    route: '/scheduler',
    category: 'exams',
    title: 'Timetable Scheduler',
    description: 'A dedicated tool to isolate structural blocks, map execution dates, and generate sorted venue logs from multi-ZIP rosters.',
    icon: CalendarDays,
    guideKey: 'scheduler',
    keywords: 'timetable schedule zip mdc aec pool clash'
  },
  {
    key: 'payment-reconciler',
    route: '/payment-reconciler',
    category: 'finance',
    title: 'Payment Reconciliation Engine',
    description: 'Cross-reference Payment System (UPS) records against ATOM & SBI ePay gateways to audit fee debits and generate ACTION NEEDED ticket formats.',
    icon: CreditCard,
    guideKey: 'payment-reconciler',
    accentOverride: '#059669',
    keywords: 'ups atom sbi epay payment ticket rs rns'
  },
  {
    key: 'master-definitions',
    route: '/programme-college-definition',
    category: 'admissions',
    title: 'Programme & College Master Definitions',
    description: 'Define, map, import & manage reference codes for Programmes, Colleges, Castes, Categories, and encrypted User Details directories.',
    icon: SlidersHorizontal,
    guideKey: 'master-definitions',
    accentOverride: '#0284c7',
    keywords: 'lookup master programme college user details faculty'
  },
  {
    key: 'confisection-exam-report',
    route: '/confisection-exam-report',
    category: 'exams',
    title: 'Confisection Exam & Venue College Dispatch Report',
    description: 'Unified confidential examination suite: cross-programme student aggregates, QP packet calculations (20s/10s/5s), daily press print orders, venue packing slips, and college dispatch circulars.',
    icon: ShieldCheck,
    secondIcon: Mail,
    guideKey: 'confisection-exam-report',
    accentOverride: '#e11d48',
    keywords: 'confisection qp email college dispatch circular'
  }
];

const LandingPage = () => {
  const navigate = useNavigate();
  const { user, profile, vaultReady, signOut } = useAuth();
  const [activeGuideKey, setActiveGuideKey] = useState(null);
  const [searchQuery, setSearchQuery] = useState('');
  const [activeCategory, setActiveCategory] = useState('all');
  const searchInputRef = useRef(null);

  const selectedGuide = activeGuideKey ? TOOL_GUIDES[activeGuideKey] : null;

  useEffect(() => {
    const onKeyDown = (e) => {
      if (e.key === '/' && !['INPUT', 'TEXTAREA', 'SELECT'].includes(document.activeElement?.tagName)) {
        e.preventDefault();
        searchInputRef.current?.focus();
      } else if (e.key === 'Escape' && document.activeElement === searchInputRef.current) {
        setSearchQuery('');
        searchInputRef.current?.blur();
      }
    };
    window.addEventListener('keydown', onKeyDown);
    return () => window.removeEventListener('keydown', onKeyDown);
  }, []);

  const categoryCounts = useMemo(() => {
    const counts = { all: TOOL_CATALOG.length, exams: 0, admissions: 0, finance: 0, utilities: 0 };
    for (const tool of TOOL_CATALOG) {
      counts[tool.category] = (counts[tool.category] || 0) + 1;
    }
    return counts;
  }, []);

  const filteredTools = useMemo(() => {
    const q = searchQuery.trim().toLowerCase();
    return TOOL_CATALOG.filter((tool) => {
      if (activeCategory !== 'all' && tool.category !== activeCategory) return false;
      if (!q) return true;
      return (
        tool.title.toLowerCase().includes(q) ||
        tool.description.toLowerCase().includes(q) ||
        tool.keywords.toLowerCase().includes(q) ||
        (CATEGORY_META[tool.category]?.label || '').toLowerCase().includes(q)
      );
    });
  }, [searchQuery, activeCategory]);

  return (
    <div style={styles.container}>
      {/* Ambient background glow (zero heavy filter paint) */}
      <div style={{
        position: 'fixed',
        top: '-18%',
        left: '-12%',
        width: '50vw',
        height: '50vw',
        borderRadius: '50%',
        background: 'radial-gradient(circle, rgba(13, 110, 138, 0.09) 0%, transparent 70%)',
        pointerEvents: 'none',
        zIndex: 0
      }} />
      <div style={{
        position: 'fixed',
        bottom: '-18%',
        right: '-12%',
        width: '50vw',
        height: '50vw',
        borderRadius: '50%',
        background: 'radial-gradient(circle, rgba(37, 99, 235, 0.08) 0%, transparent 70%)',
        pointerEvents: 'none',
        zIndex: 0
      }} />

      <nav style={styles.navbar} className="og-glass-nav">
        <div style={styles.logo}>
          <div style={styles.logoMark} className="og-brand-mark">OG</div>
          <div>
            <div style={styles.logoText}>OpsGrid Workbench</div>
            <div style={styles.logoSub}>
              24 Operational Modules &bull; Encrypted Session
            </div>
          </div>
        </div>

        <div style={{ display: 'flex', gap: '8px', alignItems: 'center', flexWrap: 'wrap' }}>
          {vaultReady && (
            <span style={styles.vaultPill} title="AES-256-GCM Session Vault Active">
              <Lock size={11} /> AES-256 Vault
            </span>
          )}
          {user?.email && (
            <span style={styles.userPill}>
              {user.email}
            </span>
          )}
          {profile?.is_admin && (
            <button
              type="button"
              onClick={() => navigate('/admin')}
              className="secondary"
              style={styles.navBtn}
            >
              <Shield size={13} color="var(--accent-glow, var(--accent))" /> Admin
            </button>
          )}
          <ThemeToggle />
          {user && (
            <button
              type="button"
              onClick={() => signOut()}
              className="secondary"
              style={styles.navBtn}
            >
              <LogOut size={13} /> Sign Out
            </button>
          )}
        </div>
      </nav>

      <main style={styles.main}>
        {/* Compact Command Hero & Filter Bar */}
        <section style={styles.heroBanner}>
          <div style={styles.heroTop}>
            <div>
              <span style={styles.heroEyebrow}>Unified Operations Suite</span>
              <h1 style={styles.heroTitle}>Command Center</h1>
              <p style={styles.heroSub}>
                Launch evaluation calculators, timetable schedulers, fee reconcilers, encrypted directories, and document utilities.
              </p>
            </div>
            <div style={styles.searchWrap}>
              <Search size={15} style={styles.searchIcon} />
              <input
                ref={searchInputRef}
                type="text"
                value={searchQuery}
                onChange={(e) => setSearchQuery(e.target.value)}
                placeholder="Quick search tools... (press /)"
                style={styles.searchInput}
                aria-label="Search modules"
              />
              {searchQuery && (
                <button
                  type="button"
                  onClick={() => setSearchQuery('')}
                  style={styles.searchClearBtn}
                  aria-label="Clear search"
                >
                  <X size={14} />
                </button>
              )}
            </div>
          </div>

          <div style={styles.categoryRow}>
            {CATEGORIES.map((cat) => {
              const active = activeCategory === cat.id;
              return (
                <button
                  key={cat.id}
                  type="button"
                  onClick={() => setActiveCategory(cat.id)}
                  style={{
                    ...styles.catChip,
                    background: active ? 'var(--accent)' : 'var(--surface-subtle)',
                    color: active ? '#ffffff' : 'var(--muted)',
                    borderColor: active ? 'var(--accent)' : 'var(--line)',
                    boxShadow: active ? '0 4px 12px -2px rgba(13, 110, 138, 0.38)' : 'none'
                  }}
                >
                  <span>{cat.label}</span>
                  <span style={{
                    ...styles.catCount,
                    background: active ? 'rgba(255,255,255,0.2)' : 'var(--panel)',
                    color: active ? '#ffffff' : 'var(--muted)'
                  }}>
                    {categoryCounts[cat.id]}
                  </span>
                </button>
              );
            })}
          </div>
        </section>

        {/* Modules Grid */}
        {filteredTools.length === 0 ? (
          <div style={styles.emptyBox}>
            <Search size={28} color="var(--muted)" style={{ marginBottom: '10px' }} />
            <h3 style={{ margin: '0 0 6px 0', color: 'var(--ink)' }}>No matching modules</h3>
            <p style={{ margin: '0 0 14px 0', fontSize: '13px', color: 'var(--muted)' }}>
              No tools matched "{searchQuery}". Clear the filter to view all {TOOL_CATALOG.length} modules.
            </p>
            <button
              type="button"
              onClick={() => { setSearchQuery(''); setActiveCategory('all'); }}
            >
              Show All Modules
            </button>
          </div>
        ) : (
          <section style={styles.features}>
            {filteredTools.map((tool) => {
              const cat = CATEGORY_META[tool.category];
              const accentColor = tool.accentOverride || cat.accent;
              const tintBg = tool.accentOverride ? `${tool.accentOverride}1a` : cat.tint;
              const IconComp = tool.icon;
              const SecondIconComp = tool.secondIcon;

              return (
                <div
                  key={tool.key}
                  className="og-tool-card"
                  style={{ '--card-accent': accentColor }}
                  onClick={() => navigate(tool.route)}
                >
                  {/* Top accent bar */}
                  <div style={{
                    position: 'absolute',
                    top: 0,
                    left: 0,
                    right: 0,
                    height: '3px',
                    background: accentColor,
                    opacity: 0.85
                  }} />

                  <div>
                    <div style={{ display: 'flex', justifyContent: 'space-between', alignItems: 'flex-start', marginBottom: '14px' }}>
                      <div style={{ display: 'flex', gap: '8px', alignItems: 'center' }}>
                        <div style={{ ...styles.featureIcon, backgroundColor: tintBg }}>
                          <IconComp size={21} color={accentColor} />
                        </div>
                        {SecondIconComp && (
                          <div style={{ ...styles.featureIcon, backgroundColor: 'var(--accent-soft)' }}>
                            <SecondIconComp size={20} color="var(--accent-glow, var(--accent))" />
                          </div>
                        )}
                      </div>
                      <span style={{
                        fontSize: '10.5px',
                        fontWeight: 700,
                        padding: '3px 9px',
                        borderRadius: '999px',
                        backgroundColor: tintBg,
                        color: accentColor,
                        letterSpacing: '0.2px'
                      }}>
                        {cat.label}
                      </span>
                    </div>

                    <h3 style={styles.featureTitle}>{tool.title}</h3>
                    <p style={styles.featureText}>{tool.description}</p>
                  </div>

                  <div style={styles.cardFooter}>
                    <button
                      type="button"
                      style={styles.guideBtn}
                      onClick={(e) => {
                        e.stopPropagation();
                        setActiveGuideKey(tool.guideKey);
                      }}
                    >
                      <HelpCircle size={13} /> Logic &amp; Guide
                    </button>
                    <span className="og-card-arrow" style={{
                      display: 'inline-flex',
                      alignItems: 'center',
                      gap: '4px',
                      fontSize: '12px',
                      fontWeight: 700,
                      color: accentColor
                    }}>
                      Open <ArrowRight size={13} />
                    </span>
                  </div>
                </div>
              );
            })}
          </section>
        )}
      </main>

      {/* Global Extraction Logic & Guide Modal */}
      {selectedGuide && (
        <div style={{
          position: 'fixed',
          top: 0,
          left: 0,
          right: 0,
          bottom: 0,
          background: 'rgba(7, 12, 20, 0.65)',
          backdropFilter: 'blur(4px)',
          zIndex: 2000,
          display: 'flex',
          alignItems: 'center',
          justifyContent: 'center',
          padding: '20px'
        }} onClick={() => setActiveGuideKey(null)}>
          <div style={{
            background: 'var(--panel)',
            border: '1px solid var(--line)',
            borderRadius: '16px',
            width: '640px',
            maxWidth: '92vw',
            maxHeight: '85vh',
            display: 'flex',
            flexDirection: 'column',
            boxShadow: 'var(--shadow)',
            overflow: 'hidden'
          }} onClick={(e) => e.stopPropagation()}>
            <div style={{ padding: '16px 20px', borderBottom: '1px solid var(--line)', display: 'flex', justifyContent: 'space-between', alignItems: 'center', background: 'var(--surface-subtle)' }}>
              <div style={{ display: 'flex', alignItems: 'center', gap: '10px' }}>
                <div style={{ padding: '7px', background: 'var(--accent-soft)', borderRadius: '8px', color: 'var(--accent-glow, var(--accent))' }}>
                  <HelpCircle size={18} />
                </div>
                <div>
                  <h3 style={{ margin: 0, fontSize: '15px', fontWeight: 700, color: 'var(--ink)' }}>{selectedGuide.title}</h3>
                  <span style={{ fontSize: '11.5px', color: 'var(--muted)' }}>{selectedGuide.description}</span>
                </div>
              </div>
              <button
                type="button"
                onClick={() => setActiveGuideKey(null)}
                style={{ background: 'none', border: 'none', color: 'var(--muted)', cursor: 'pointer', padding: '4px', boxShadow: 'none' }}
              >
                <X size={18} />
              </button>
            </div>

            <div style={{ padding: '20px', overflowY: 'auto', display: 'flex', flexDirection: 'column', gap: '14px' }}>
              {selectedGuide.sections.map((sec, idx) => (
                <div key={idx} style={{ background: 'var(--bg)', padding: '14px 16px', borderRadius: '10px', border: '1px solid var(--line)' }}>
                  <h4 style={{ margin: '0 0 6px 0', fontSize: '13.5px', fontWeight: 700, color: 'var(--accent-glow, var(--accent))' }}>{sec.heading}</h4>
                  <p style={{ margin: 0, fontSize: '12.5px', color: 'var(--ink)', lineHeight: '1.6' }}>{sec.content}</p>
                </div>
              ))}
            </div>

            <div style={{ padding: '12px 20px', borderTop: '1px solid var(--line)', background: 'var(--surface-subtle)', display: 'flex', justifyContent: 'flex-end', gap: '8px' }}>
              <button
                type="button"
                className="secondary"
                onClick={() => setActiveGuideKey(null)}
                style={{ padding: '6px 14px', fontSize: '12px' }}
              >
                Close
              </button>
              <button
                type="button"
                onClick={() => {
                  const key = activeGuideKey;
                  setActiveGuideKey(null);
                  const matchedTool = TOOL_CATALOG.find((t) => t.guideKey === key);
                  if (matchedTool) navigate(matchedTool.route);
                }}
                style={{ display: 'inline-flex', alignItems: 'center', gap: '6px', padding: '6px 16px', fontSize: '12px' }}
              >
                Open Tool <ArrowRight size={13} />
              </button>
            </div>
          </div>
        </div>
      )}
    </div>
  );
};

const styles = {
  container: {
    minHeight: '100vh',
    width: '100%',
    backgroundColor: 'var(--bg)',
    fontFamily: 'var(--font-family)',
    position: 'relative',
    overflowX: 'hidden',
    display: 'flex',
    flexDirection: 'column'
  },
  navbar: {
    position: 'sticky',
    top: 0,
    zIndex: 40,
    display: 'flex',
    justifyContent: 'space-between',
    alignItems: 'center',
    padding: '12px 28px',
    borderBottom: '1px solid var(--line)',
    gap: '12px',
    flexWrap: 'wrap'
  },
  logo: {
    display: 'flex',
    alignItems: 'center',
    gap: '12px'
  },
  logoMark: {
    width: '36px',
    height: '36px',
    borderRadius: '10px',
    display: 'flex',
    alignItems: 'center',
    justifyContent: 'center',
    fontWeight: 800,
    fontSize: '14px',
    letterSpacing: '-0.3px'
  },
  logoText: {
    fontSize: '16px',
    fontWeight: 800,
    letterSpacing: '-0.3px',
    color: 'var(--ink)',
    lineHeight: 1.2
  },
  logoSub: {
    fontSize: '11px',
    fontWeight: 600,
    color: 'var(--muted)'
  },
  vaultPill: {
    display: 'inline-flex',
    alignItems: 'center',
    gap: '5px',
    fontSize: '11px',
    fontWeight: 700,
    color: '#10b981',
    background: 'rgba(16, 185, 129, 0.1)',
    border: '1px solid rgba(16, 185, 129, 0.25)',
    padding: '5px 10px',
    borderRadius: '999px'
  },
  userPill: {
    fontSize: '12px',
    fontWeight: 600,
    color: 'var(--muted)',
    padding: '6px 11px',
    borderRadius: '9px',
    border: '1px solid var(--line)',
    background: 'var(--panel)'
  },
  navBtn: {
    display: 'inline-flex',
    alignItems: 'center',
    gap: '6px',
    padding: '7px 12px',
    borderRadius: '9px',
    fontSize: '12px',
    fontWeight: 600
  },
  main: {
    flex: 1,
    display: 'flex',
    flexDirection: 'column',
    alignItems: 'center',
    padding: '24px 28px 56px',
    zIndex: 1,
    maxWidth: '1440px',
    width: '100%',
    margin: '0 auto'
  },
  heroBanner: {
    width: '100%',
    background: 'var(--panel)',
    border: '1px solid var(--line)',
    borderRadius: '18px',
    padding: '22px 24px 18px',
    marginBottom: '22px',
    boxShadow: 'var(--shadow-sm)'
  },
  heroTop: {
    display: 'flex',
    justifyContent: 'space-between',
    alignItems: 'flex-end',
    gap: '20px',
    flexWrap: 'wrap',
    marginBottom: '16px'
  },
  heroEyebrow: {
    display: 'inline-block',
    fontSize: '11px',
    fontWeight: 700,
    textTransform: 'uppercase',
    letterSpacing: '0.6px',
    color: 'var(--accent-glow, var(--accent))',
    marginBottom: '4px'
  },
  heroTitle: {
    margin: '0 0 4px 0',
    fontSize: '24px',
    fontWeight: 800,
    color: 'var(--ink)',
    letterSpacing: '-0.025em'
  },
  heroSub: {
    margin: 0,
    fontSize: '13px',
    color: 'var(--muted)',
    maxWidth: '640px',
    lineHeight: 1.5
  },
  searchWrap: {
    position: 'relative',
    minWidth: '280px',
    flex: '0 1 360px'
  },
  searchIcon: {
    position: 'absolute',
    left: '12px',
    top: '50%',
    transform: 'translateY(-50%)',
    color: 'var(--muted)',
    pointerEvents: 'none'
  },
  searchInput: {
    width: '100%',
    padding: '10px 34px 10px 36px',
    borderRadius: '10px',
    border: '1px solid var(--line)',
    background: 'var(--surface-subtle)',
    color: 'var(--ink)',
    fontSize: '13px'
  },
  searchClearBtn: {
    position: 'absolute',
    right: '8px',
    top: '50%',
    transform: 'translateY(-50%)',
    background: 'transparent',
    border: 'none',
    color: 'var(--muted)',
    padding: '4px',
    display: 'flex',
    alignItems: 'center',
    boxShadow: 'none'
  },
  categoryRow: {
    display: 'flex',
    gap: '8px',
    flexWrap: 'wrap',
    paddingTop: '12px',
    borderTop: '1px solid var(--line)'
  },
  catChip: {
    display: 'inline-flex',
    alignItems: 'center',
    gap: '7px',
    padding: '6px 12px',
    borderRadius: '999px',
    border: '1px solid var(--line)',
    fontSize: '12px',
    fontWeight: 600,
    cursor: 'pointer'
  },
  catCount: {
    fontSize: '11px',
    fontWeight: 700,
    padding: '1px 7px',
    borderRadius: '999px'
  },
  features: {
    display: 'grid',
    gridTemplateColumns: 'repeat(auto-fill, minmax(305px, 1fr))',
    gap: '16px',
    width: '100%'
  },
  featureIcon: {
    width: '42px',
    height: '42px',
    borderRadius: '11px',
    display: 'flex',
    alignItems: 'center',
    justifyContent: 'center'
  },
  featureTitle: {
    fontSize: '15.5px',
    fontWeight: 700,
    margin: '0 0 6px 0',
    color: 'var(--ink)',
    letterSpacing: '-0.15px',
    lineHeight: 1.3
  },
  featureText: {
    fontSize: '12.5px',
    color: 'var(--muted)',
    lineHeight: 1.55,
    margin: 0
  },
  cardFooter: {
    marginTop: '16px',
    paddingTop: '12px',
    borderTop: '1px solid var(--line)',
    display: 'flex',
    justifyContent: 'space-between',
    alignItems: 'center'
  },
  guideBtn: {
    background: 'var(--surface-subtle)',
    border: '1px solid var(--line)',
    color: 'var(--ink)',
    fontSize: '11.5px',
    fontWeight: 600,
    padding: '5px 11px',
    borderRadius: '7px',
    display: 'inline-flex',
    alignItems: 'center',
    gap: '5px',
    cursor: 'pointer',
    boxShadow: 'none'
  },
  emptyBox: {
    width: '100%',
    background: 'var(--panel)',
    border: '1px dashed var(--line)',
    borderRadius: '16px',
    padding: '48px 24px',
    textAlign: 'center'
  }
};

export default LandingPage;
