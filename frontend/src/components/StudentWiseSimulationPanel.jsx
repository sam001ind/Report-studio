import { useState, useMemo, useEffect, Fragment } from 'react';
import {
  GitCompare,
  Search,
  X,
  ChevronDown,
  ChevronRight
} from 'lucide-react';
import {
  computeStudentCourseSimulationData,
  computeStudentSummarySimulationData,
  computeStudentComparisonStats,
  computeMarkChangeStepCounts,
  filterStudentSimulationByMarkChange
} from '../utils/adesSimulationHelpers';

const PAGE_SIZE = 200;

const StudentWiseSimulationPanel = ({
  records,
  allowPrOnlyModeration,
  compareLevelA,
  setCompareLevelA,
  compareLevelB,
  setCompareLevelB,
  onFilteredDataChange
}) => {
  const [viewMode, setViewMode] = useState('comparison'); // 'comparison' | 'summary'
  const [searchQuery, setSearchQuery] = useState('');
  const [programFilter, setProgramFilter] = useState('ALL');
  const [courseFilter, setCourseFilter] = useState('ALL');
  const [outcomeFilter, setOutcomeFilter] = useState('ALL');
  const [markChangeStep, setMarkChangeStep] = useState('ALL'); // 'ALL' | 0..10
  const [markChangeMode, setMarkChangeMode] = useState('rescued_range'); // 'rescued_range' | 'exact' | 'any_paper_exact' | 'cumulative'
  const [expandedStudentKeys, setExpandedStudentKeys] = useState(() => new Set());
  const [currentPage, setCurrentPage] = useState(1);

  const allStudentCourseRows = useMemo(
    () => computeStudentCourseSimulationData(records, allowPrOnlyModeration),
    [records, allowPrOnlyModeration]
  );

  const distinctPrograms = useMemo(() => {
    const set = new Set();
    allStudentCourseRows.forEach((r) => {
      if (r.program) set.add(r.program);
    });
    return Array.from(set).sort();
  }, [allStudentCourseRows]);

  const distinctCourses = useMemo(() => {
    const map = new Map();
    allStudentCourseRows.forEach((r) => {
      if (r.courseCode && !map.has(r.courseCode)) {
        map.set(r.courseCode, r.courseName ? `${r.courseCode} — ${r.courseName}` : r.courseCode);
      }
    });
    return Array.from(map.entries()).sort((a, b) => a[0].localeCompare(b[0]));
  }, [allStudentCourseRows]);

  const scopedCourseRows = useMemo(() => {
    let list = allStudentCourseRows;
    if (programFilter !== 'ALL') {
      list = list.filter((r) => r.program === programFilter);
    }
    if (courseFilter !== 'ALL') {
      list = list.filter((r) => r.courseCode === courseFilter);
    }
    if (searchQuery.trim()) {
      const q = searchQuery.toLowerCase().trim();
      list = list.filter(
        (r) =>
          r.prn.toLowerCase().includes(q) ||
          r.seat.toLowerCase().includes(q) ||
          r.studentName.toLowerCase().includes(q) ||
          r.courseCode.toLowerCase().includes(q) ||
          r.courseName.toLowerCase().includes(q) ||
          r.program.toLowerCase().includes(q)
      );
    }
    return list;
  }, [allStudentCourseRows, programFilter, courseFilter, searchQuery]);

  const scopedSummaries = useMemo(
    () => computeStudentSummarySimulationData(scopedCourseRows, allowPrOnlyModeration),
    [scopedCourseRows, allowPrOnlyModeration]
  );

  const markStepCounts = useMemo(
    () => computeMarkChangeStepCounts(scopedCourseRows, scopedSummaries),
    [scopedCourseRows, scopedSummaries]
  );

  const { filteredStudentCourseRows, studentSummaries } = useMemo(() => {
    let courses = scopedCourseRows;
    let summaries = scopedSummaries;

    if (outcomeFilter === 'RESCUED_AB') {
      courses = courses.filter((r) => !r.passAtMod[compareLevelA] && r.passAtMod[compareLevelB]);
      summaries = summaries.filter((s) => !s.allPassedAtMod[compareLevelA] && s.allPassedAtMod[compareLevelB]);
    } else if (outcomeFilter === 'RESCUED_ANY') {
      courses = courses.filter((r) => !r.isExcluded && !r.passAtMod[0] && r.passAtMod[10]);
      summaries = summaries.filter((s) => !s.allPassedAtMod[0] && s.allPassedAtMod[10]);
    } else if (outcomeFilter === 'RAW_PASS') {
      courses = courses.filter((r) => r.passAtMod[0]);
      summaries = summaries.filter((s) => s.allPassedAtMod[0]);
    } else if (outcomeFilter === 'FAIL_AT_B') {
      courses = courses.filter((r) => !r.isExcluded && !r.passAtMod[compareLevelB]);
      summaries = summaries.filter((s) => s.excludedCourses === 0 && !s.allPassedAtMod[compareLevelB]);
    } else if (outcomeFilter === 'EXCEPTIONS') {
      courses = courses.filter((r) => r.isAbsent || r.isMalpractice || r.isHeldback || r.isHeld);
      summaries = summaries.filter((s) => s.excludedCourses > 0 || s.heldbackCourses > 0);
    }

    const { filteredCourses, filteredSummaries } = filterStudentSimulationByMarkChange({
      studentCourseRows: courses,
      studentSummaries: summaries,
      markChangeStep,
      markChangeMode
    });

    return {
      filteredStudentCourseRows: filteredCourses,
      studentSummaries: filteredSummaries
    };
  }, [scopedCourseRows, scopedSummaries, outcomeFilter, compareLevelA, compareLevelB, markChangeStep, markChangeMode]);

  const comparisonStats = useMemo(
    () => computeStudentComparisonStats(studentSummaries, filteredStudentCourseRows, compareLevelA, compareLevelB),
    [studentSummaries, filteredStudentCourseRows, compareLevelA, compareLevelB]
  );

  useEffect(() => {
    if (onFilteredDataChange) {
      onFilteredDataChange({ studentSummaries, filteredStudentCourseRows });
    }
  }, [onFilteredDataChange, studentSummaries, filteredStudentCourseRows]);

  const activeList = viewMode === 'comparison' ? filteredStudentCourseRows : studentSummaries;
  const totalPages = Math.max(1, Math.ceil(activeList.length / PAGE_SIZE));
  const safePage = Math.min(currentPage, totalPages);
  const pagedList = useMemo(() => {
    const start = (safePage - 1) * PAGE_SIZE;
    return activeList.slice(start, start + PAGE_SIZE);
  }, [activeList, safePage]);

  const toggleExpandStudent = (key) => {
    setExpandedStudentKeys((prev) => {
      const next = new Set(prev);
      if (next.has(key)) next.delete(key);
      else next.add(key);
      return next;
    });
  };

  return (
    <div style={{ display: 'flex', flexDirection: 'column', gap: '14px' }}>
      {/* Sub-view Switcher & Side-by-Side Comparison Controls */}
      <div style={{ background: 'var(--panel)', padding: '12px 14px', borderRadius: '8px', border: '1px solid var(--line)', display: 'flex', justifyContent: 'space-between', alignItems: 'center', flexWrap: 'wrap', gap: '12px' }}>
        <div data-tool-tabs style={{ display: 'inline-flex', background: 'var(--bg)', padding: '3px', borderRadius: '8px', border: '1px solid var(--line)' }}>
          <button
            type="button"
            aria-pressed={viewMode === 'comparison'} onClick={() => { setViewMode('comparison'); setCurrentPage(1); }}
            style={{
              padding: '6px 12px',
              borderRadius: '6px',
              border: 'none',
              fontSize: '12px',
              fontWeight: 700,
              cursor: 'pointer',
              background: viewMode === 'comparison' ? '#0ea5e9' : 'transparent',
              color: viewMode === 'comparison' ? 'white' : 'var(--muted)'
            }}
          >
            Student × Course Matrix ({filteredStudentCourseRows.length})
          </button>
          <button
            type="button"
            aria-pressed={viewMode === 'summary'} onClick={() => { setViewMode('summary'); setCurrentPage(1); }}
            style={{
              padding: '6px 12px',
              borderRadius: '6px',
              border: 'none',
              fontSize: '12px',
              fontWeight: 700,
              cursor: 'pointer',
              background: viewMode === 'summary' ? '#0ea5e9' : 'transparent',
              color: viewMode === 'summary' ? 'white' : 'var(--muted)'
            }}
          >
            Student Summary ({studentSummaries.length})
          </button>
        </div>

        <div style={{ display: 'flex', alignItems: 'center', gap: '8px', flexWrap: 'wrap', fontSize: '12px' }}>
          <GitCompare size={15} color="#0ea5e9" />
          <span style={{ fontWeight: 700, color: 'var(--ink)' }}>Compare:</span>
          <select
            aria-label="Compare Moderation Level A"
            value={compareLevelA}
            onChange={(e) => { setCompareLevelA(Number(e.target.value)); setCurrentPage(1); }}
            style={{ padding: '5px 8px', borderRadius: '6px', border: '1px solid var(--line)', background: 'var(--bg)', fontSize: '12px', fontWeight: 600 }}
          >
            {Array.from({ length: 11 }, (_, m) => (
              <option key={m} value={m}>+{m} Mod</option>
            ))}
          </select>
          <span style={{ color: 'var(--muted)', fontWeight: 700 }}>vs</span>
          <select
            aria-label="Compare Moderation Level B"
            value={compareLevelB}
            onChange={(e) => { setCompareLevelB(Number(e.target.value)); setCurrentPage(1); }}
            style={{ padding: '5px 8px', borderRadius: '6px', border: '1px solid var(--line)', background: 'var(--bg)', fontSize: '12px', fontWeight: 600 }}
          >
            {Array.from({ length: 11 }, (_, m) => (
              <option key={m} value={m}>+{m} Mod</option>
            ))}
          </select>
          <button
            type="button"
            onClick={() => { setCompareLevelA(0); setCompareLevelB(5); }}
            style={{ padding: '4px 8px', borderRadius: '5px', border: '1px solid var(--line)', background: 'var(--bg)', color: 'var(--ink)', fontSize: '11px', fontWeight: 600, cursor: 'pointer' }}
          >
            0 vs +5
          </button>
          <button
            type="button"
            onClick={() => { setCompareLevelA(0); setCompareLevelB(10); }}
            style={{ padding: '4px 8px', borderRadius: '5px', border: '1px solid var(--line)', background: 'var(--bg)', color: 'var(--ink)', fontSize: '11px', fontWeight: 600, cursor: 'pointer' }}
          >
            0 vs +10
          </button>
        </div>
      </div>

      {/* Filters */}
      <div style={{ background: 'var(--panel)', padding: '12px 14px', borderRadius: '8px', border: '1px solid var(--line)', display: 'flex', justifyContent: 'space-between', alignItems: 'center', flexWrap: 'wrap', gap: '10px' }}>
        <div style={{ display: 'flex', alignItems: 'center', gap: '8px', flexWrap: 'wrap' }}>
          <div style={{ position: 'relative', width: '240px' }}>
            <Search size={14} style={{ position: 'absolute', left: '9px', top: '50%', transform: 'translateY(-50%)', color: 'var(--muted)' }} />
            <input
              type="text"
              placeholder="Search PRN, Seat, Name, Course..."
              value={searchQuery}
              onChange={(e) => { setSearchQuery(e.target.value); setCurrentPage(1); }}
              style={{ width: '100%', padding: '6px 26px 6px 28px', fontSize: '12px', borderRadius: '6px', border: '1px solid var(--line)', background: 'var(--bg)' }}
            />
            {searchQuery && (
              <X
                size={13}
                onClick={() => { setSearchQuery(''); setCurrentPage(1); }}
                style={{ position: 'absolute', right: '8px', top: '50%', transform: 'translateY(-50%)', cursor: 'pointer', color: 'var(--muted)' }}
              />
            )}
          </div>

          {distinctPrograms.length > 1 && (
            <select
              value={programFilter}
              onChange={(e) => { setProgramFilter(e.target.value); setCurrentPage(1); }}
              style={{ padding: '6px 10px', fontSize: '12px', borderRadius: '6px', border: '1px solid var(--line)', background: 'var(--bg)', maxWidth: '240px' }}
            >
              <option value="ALL">All Programs ({distinctPrograms.length})</option>
              {distinctPrograms.map((p) => (
                <option key={p} value={p}>{p}</option>
              ))}
            </select>
          )}

          {distinctCourses.length > 1 && (
            <select
              value={courseFilter}
              onChange={(e) => { setCourseFilter(e.target.value); setCurrentPage(1); }}
              style={{ padding: '6px 10px', fontSize: '12px', borderRadius: '6px', border: '1px solid var(--line)', background: 'var(--bg)', maxWidth: '250px' }}
            >
              <option value="ALL">All Courses ({distinctCourses.length})</option>
              {distinctCourses.map(([code, label]) => (
                <option key={code} value={code}>{label}</option>
              ))}
            </select>
          )}

          <select
            aria-label="Filter by outcome"
            value={outcomeFilter}
            onChange={(e) => { setOutcomeFilter(e.target.value); setCurrentPage(1); }}
            style={{ padding: '6px 10px', fontSize: '12px', borderRadius: '6px', border: '1px solid var(--line)', background: 'var(--bg)' }}
          >
            <option value="ALL">All Outcomes</option>
            <option value="RESCUED_AB">Rescued between +{compareLevelA} &amp; +{compareLevelB}</option>
            <option value="RESCUED_ANY">Rescued by Moderation (+1 to +10)</option>
            <option value="RAW_PASS">Normal Pass (0 Mod)</option>
            <option value="FAIL_AT_B">Fails at +{compareLevelB}</option>
            <option value="EXCEPTIONS">Exceptions (Ab / MP / Heldback / Held)</option>
          </select>
        </div>

        <div style={{ fontSize: '11.5px', color: 'var(--muted)', fontWeight: 600 }}>
          {studentSummaries.length} students · {filteredStudentCourseRows.length} course attempts
        </div>
      </div>

      {/* Mark Change (+0 to +10) Step Filter Strip */}
      <div style={{ background: 'var(--panel)', padding: '10px 14px', borderRadius: '8px', border: '1px solid var(--line)', display: 'flex', flexDirection: 'column', gap: '8px' }}>
        <div style={{ display: 'flex', justifyContent: 'space-between', alignItems: 'center', flexWrap: 'wrap', gap: '8px' }}>
          <div style={{ fontSize: '12px', fontWeight: 700, color: 'var(--ink)' }}>
            Filter by Mark Change (+0 to +10):
            {markChangeStep !== 'ALL' && (
              <span style={{ marginLeft: '8px', fontWeight: 600, color: '#059669', fontSize: '11.5px' }}>
                {markChangeMode === 'rescued_range'
                  ? (markChangeStep === 0
                      ? '0 rescued without additional marks'
                      : `Showing ONLY students/papers rescued with +1 to +${markChangeStep} additional marks (excludes +0 Normal)`)
                  : markChangeMode === 'cumulative'
                    ? `Showing all passes at 0 to +${markChangeStep} mark(s)`
                    : markChangeMode === 'any_paper_exact'
                      ? `Showing students/papers gaining a pass at exact +${markChangeStep}`
                      : viewMode === 'summary'
                        ? `Showing students achieving Full Pass at exact +${markChangeStep}`
                        : `Showing papers newly passing at exact +${markChangeStep} mark(s)`}
              </span>
            )}
          </div>
          <div style={{ display: 'flex', alignItems: 'center', gap: '6px', flexWrap: 'wrap' }}>
            <select
              aria-label="Mark change filter mode"
              value={markChangeMode}
              onChange={(e) => {
                const nextMode = e.target.value;
                setMarkChangeMode(nextMode);
                if (nextMode === 'rescued_range' && markChangeStep === 0) {
                  setMarkChangeStep('ALL');
                }
                setCurrentPage(1);
              }}
              style={{ padding: '4px 8px', borderRadius: '6px', border: '1px solid var(--line)', background: 'var(--bg)', color: 'var(--ink)', fontSize: '11.5px', fontWeight: 600 }}
            >
              <option value="rescued_range">Rescued Only (+1 to +m, Excl. +0 Normal)</option>
              <option value="exact">Exact Mark Change (+m needed)</option>
              <option value="any_paper_exact">Student Has Any Paper Rescued at +m</option>
              <option value="cumulative">All Passing (0 to +m incl. Normal)</option>
            </select>
            {markChangeStep !== 'ALL' && (
              <button
                type="button"
                onClick={() => { setMarkChangeStep('ALL'); setCurrentPage(1); }}
                style={{ padding: '4px 8px', borderRadius: '6px', border: '1px solid var(--line)', background: 'transparent', color: '#dc2626', fontSize: '11.5px', fontWeight: 600, cursor: 'pointer' }}
              >
                Reset Step
              </button>
            )}
          </div>
        </div>

        <div style={{ display: 'flex', alignItems: 'center', gap: '6px', flexWrap: 'wrap' }}>
          <button
            type="button"
            onClick={() => { setMarkChangeStep('ALL'); setCurrentPage(1); }}
            style={{
              padding: '4px 10px',
              borderRadius: '14px',
              border: markChangeStep === 'ALL' ? '1.5px solid #0ea5e9' : '1px solid var(--line)',
              background: markChangeStep === 'ALL' ? '#0ea5e9' : 'var(--bg)',
              color: markChangeStep === 'ALL' ? 'white' : 'var(--ink)',
              fontSize: '11.5px',
              fontWeight: 700,
              cursor: 'pointer'
            }}
          >
            All ({viewMode === 'summary' ? scopedSummaries.length : scopedCourseRows.length})
          </button>

          {Array.from({ length: 11 }, (_, m) => {
            if (markChangeMode === 'rescued_range' && m === 0) return null;
            const count = viewMode === 'summary'
              ? (markChangeMode === 'rescued_range'
                  ? markStepCounts.rescuedRangeStudentFullPassCounts[m]
                  : markChangeMode === 'cumulative'
                    ? markStepCounts.cumulativeStudentFullPassCounts[m]
                    : markChangeMode === 'any_paper_exact'
                      ? markStepCounts.anyPaperRescuedStudentCounts[m]
                      : markStepCounts.exactStudentFullPassCounts[m])
              : (markChangeMode === 'rescued_range'
                  ? markStepCounts.rescuedRangePaperCounts[m]
                  : markChangeMode === 'cumulative'
                    ? markStepCounts.cumulativePaperCounts[m]
                    : markStepCounts.exactPaperCounts[m]);
            const isSelected = markChangeStep === m;
            return (
              <button
                key={m}
                type="button"
                onClick={() => { setMarkChangeStep(isSelected ? 'ALL' : m); setCurrentPage(1); }}
                style={{
                  display: 'inline-flex',
                  alignItems: 'center',
                  gap: '5px',
                  padding: '4px 9px',
                  borderRadius: '14px',
                  border: isSelected ? '1.5px solid #10b981' : '1px solid var(--line)',
                  background: isSelected ? '#10b981' : count > 0 ? 'rgba(16, 185, 129, 0.08)' : 'var(--bg)',
                  color: isSelected ? 'white' : count > 0 ? '#059669' : 'var(--muted)',
                  fontSize: '11.5px',
                  fontWeight: 700,
                  cursor: 'pointer'
                }}
              >
                <span>{m === 0 ? '+0 Normal' : markChangeMode === 'rescued_range' ? `+1..+${m}` : `+${m}`}</span>
                <span
                  style={{
                    fontSize: '10.5px',
                    padding: '0 5px',
                    borderRadius: '8px',
                    background: isSelected ? 'rgba(255,255,255,0.22)' : 'rgba(0,0,0,0.06)'
                  }}
                >
                  {count}
                </span>
              </button>
            );
          })}
        </div>
      </div>

      {/* Comparative KPI Cards */}
      <div style={{ display: 'grid', gridTemplateColumns: 'repeat(auto-fit, minmax(150px, 1fr))', gap: '10px' }}>
        <div style={{ background: 'var(--panel)', padding: '10px 12px', borderRadius: '8px', border: '1px solid var(--line)' }}>
          <div style={{ fontSize: '10.5px', color: 'var(--muted)', fontWeight: 600 }}>Students / Papers</div>
          <div style={{ fontSize: '17px', fontWeight: 700, color: 'var(--ink)', marginTop: '2px' }}>{comparisonStats.studentsTotal}</div>
          <div style={{ fontSize: '10.5px', color: 'var(--muted)' }}>{comparisonStats.attemptsTotal} paper attempts</div>
        </div>

        <div style={{ background: 'rgba(59, 130, 246, 0.08)', padding: '10px 12px', borderRadius: '8px', border: '1px solid rgba(59, 130, 246, 0.25)' }}>
          <div style={{ fontSize: '10.5px', color: '#3b82f6', fontWeight: 600 }}>Full Pass (+{compareLevelA})</div>
          <div style={{ fontSize: '17px', fontWeight: 700, color: '#3b82f6', marginTop: '2px' }}>{comparisonStats.fullPassAtA}</div>
          <div style={{ fontSize: '10.5px', color: '#3b82f6' }}>{comparisonStats.studentFullPassPct(compareLevelA)}% · {comparisonStats.attemptPassAtA} papers</div>
        </div>

        <div style={{ background: 'rgba(16, 185, 129, 0.1)', padding: '10px 12px', borderRadius: '8px', border: '1px solid rgba(16, 185, 129, 0.3)' }}>
          <div style={{ fontSize: '10.5px', color: '#10b981', fontWeight: 600 }}>Full Pass (+{compareLevelB})</div>
          <div style={{ fontSize: '17px', fontWeight: 700, color: '#10b981', marginTop: '2px' }}>{comparisonStats.fullPassAtB}</div>
          <div style={{ fontSize: '10.5px', color: '#10b981', fontWeight: 600 }}>
            {comparisonStats.studentFullPassPct(compareLevelB)}% ({comparisonStats.fullPassGain >= 0 ? `+${comparisonStats.fullPassGain}` : comparisonStats.fullPassGain} students)
          </div>
        </div>

        <div style={{ background: 'rgba(14, 165, 233, 0.1)', padding: '10px 12px', borderRadius: '8px', border: '1px solid rgba(14, 165, 233, 0.3)' }}>
          <div style={{ fontSize: '10.5px', color: '#0284c7', fontWeight: 600 }}>Rescued (+{compareLevelA} → +{compareLevelB})</div>
          <div style={{ fontSize: '17px', fontWeight: 700, color: '#0284c7', marginTop: '2px' }}>+{comparisonStats.newlyPassedAttempts}</div>
          <div style={{ fontSize: '10.5px', color: '#0284c7' }}>papers ({comparisonStats.newlyFullPassedStudents} full-pass students)</div>
        </div>

        <div style={{ background: 'rgba(239, 68, 68, 0.08)', padding: '10px 12px', borderRadius: '8px', border: '1px solid rgba(239, 68, 68, 0.25)' }}>
          <div style={{ fontSize: '10.5px', color: '#ef4444', fontWeight: 600 }}>Absent (Ab)</div>
          <div style={{ fontSize: '17px', fontWeight: 700, color: '#ef4444', marginTop: '2px' }}>{comparisonStats.absentCount}</div>
          <div style={{ fontSize: '10.5px', color: '#ef4444' }}>Excluded papers</div>
        </div>

        <div style={{ background: 'rgba(249, 115, 22, 0.08)', padding: '10px 12px', borderRadius: '8px', border: '1px solid rgba(249, 115, 22, 0.25)' }}>
          <div style={{ fontSize: '10.5px', color: '#f97316', fontWeight: 600 }}>Malpractice (MP)</div>
          <div style={{ fontSize: '17px', fontWeight: 700, color: '#f97316', marginTop: '2px' }}>{comparisonStats.malpracticeCount}</div>
          <div style={{ fontSize: '10.5px', color: '#f97316' }}>Excluded papers</div>
        </div>

        <div style={{ background: 'rgba(147, 51, 234, 0.08)', padding: '10px 12px', borderRadius: '8px', border: '1px solid rgba(147, 51, 234, 0.25)' }}>
          <div style={{ fontSize: '10.5px', color: '#9333ea', fontWeight: 600 }}>Heldback / Missing</div>
          <div style={{ fontSize: '17px', fontWeight: 700, color: '#9333ea', marginTop: '2px' }}>{comparisonStats.heldbackCount}</div>
          <div style={{ fontSize: '10.5px', color: '#9333ea' }}>{comparisonStats.heldMissingCount} missing comp.</div>
        </div>
      </div>

      {/* Main Data Table */}
      {viewMode === 'comparison' ? (
        <div style={{ overflow: 'auto', maxHeight: '62vh', border: '1px solid var(--line)', borderRadius: '8px', background: 'var(--panel)' }}>
          <table style={{ width: '100%', borderCollapse: 'collapse', fontSize: '11.5px' }}>
            <thead style={{ position: 'sticky', top: 0, background: 'var(--bg)', zIndex: 10, borderBottom: '2px solid var(--line)' }}>
              <tr>
                <th style={{ padding: '9px 10px', textAlign: 'left', color: 'var(--muted)' }}>PRN / Seat</th>
                <th style={{ padding: '9px 10px', textAlign: 'left', color: 'var(--muted)' }}>Student Name</th>
                <th style={{ padding: '9px 10px', textAlign: 'left', color: 'var(--muted)' }}>Course</th>
                <th style={{ padding: '9px 8px', textAlign: 'center', color: 'var(--muted)' }}>ESE (Min)</th>
                <th style={{ padding: '9px 8px', textAlign: 'center', color: 'var(--muted)' }}>CE</th>
                <th style={{ padding: '9px 8px', textAlign: 'center', color: 'var(--muted)' }}>Total (Min)</th>
                <th style={{ padding: '9px 8px', textAlign: 'center', color: 'var(--muted)' }}>Status / Need</th>
                {Array.from({ length: 11 }, (_, m) => {
                  const isA = m === compareLevelA;
                  const isB = m === compareLevelB;
                  return (
                    <th
                      key={m}
                      style={{
                        padding: '9px 5px',
                        textAlign: 'center',
                        width: '36px',
                        color: isB ? '#10b981' : isA ? '#3b82f6' : 'var(--muted)',
                        background: isB ? 'rgba(16, 185, 129, 0.1)' : isA ? 'rgba(59, 130, 246, 0.1)' : 'transparent',
                        fontWeight: isA || isB ? 700 : 600
                      }}
                    >
                      +{m}
                    </th>
                  );
                })}
                <th style={{ padding: '9px 10px', textAlign: 'center', color: '#0284c7', background: 'rgba(14, 165, 233, 0.08)' }}>
                  +{compareLevelA} → +{compareLevelB}
                </th>
              </tr>
            </thead>
            <tbody>
              {pagedList.length === 0 ? (
                <tr>
                  <td colSpan={19} style={{ padding: '32px', textAlign: 'center', color: 'var(--muted)' }}>
                    No student-course rows match the active filters.
                  </td>
                </tr>
              ) : (
                pagedList.map((r, idx) => {
                  const isRescuedAB = !r.passAtMod[compareLevelA] && r.passAtMod[compareLevelB];
                  return (
                    <tr
                      key={r.id}
                      style={{
                        borderBottom: '1px solid var(--line)',
                        background: isRescuedAB
                          ? 'rgba(16, 185, 129, 0.06)'
                          : idx % 2 === 0
                            ? 'transparent'
                            : 'rgba(255, 255, 255, 0.02)'
                      }}
                    >
                      <td style={{ padding: '7px 10px' }}>
                        <div style={{ fontWeight: 700, color: 'var(--ink)' }}>{r.prn || '-'}</div>
                        {r.seat && <div style={{ fontSize: '10px', color: 'var(--muted)' }}>{r.seat}</div>}
                      </td>
                      <td style={{ padding: '7px 10px', color: 'var(--ink)' }}>
                        {r.studentName || <span style={{ color: 'var(--muted)' }}>-</span>}
                      </td>
                      <td style={{ padding: '7px 10px' }}>
                        <div style={{ fontWeight: 600, color: 'var(--ink)' }}>{r.courseCode}</div>
                        <div style={{ fontSize: '10px', color: 'var(--muted)' }}>
                          {r.courseName} ({r.compType})
                        </div>
                      </td>
                      <td style={{ padding: '7px 8px', textAlign: 'center' }}>
                        {r.isExcluded ? (
                          <span style={{ fontWeight: 700, color: r.isAbsent ? '#ef4444' : r.isMalpractice ? '#f97316' : '#9333ea' }}>
                            {r.isAbsent ? 'Ab' : r.isMalpractice ? 'MP' : 'Held'}
                          </span>
                        ) : (
                          <span>
                            <strong>{r.eseObtained}</strong>/{r.eseMax}
                            <div style={{ fontSize: '10px', color: r.eseDeficit > 0 ? '#ef4444' : 'var(--muted)' }}>
                              Min {r.eseMin}{r.eseDeficit > 0 ? ` (-${r.eseDeficit})` : ''}
                            </div>
                          </span>
                        )}
                      </td>
                      <td style={{ padding: '7px 8px', textAlign: 'center', color: 'var(--muted)' }}>
                        {r.ceObtained}/{r.ceMax}
                      </td>
                      <td style={{ padding: '7px 8px', textAlign: 'center' }}>
                        {r.isExcluded ? (
                          '-'
                        ) : (
                          <span>
                            <strong>{r.courseOverall}</strong>/{r.overallMax}
                            <div style={{ fontSize: '10px', color: r.overallDeficit > 0 ? '#ef4444' : 'var(--muted)' }}>
                              Min {r.overallMin}{r.overallDeficit > 0 ? ` (-${r.overallDeficit})` : ''}
                            </div>
                          </span>
                        )}
                      </td>
                      <td style={{ padding: '7px 8px', textAlign: 'center' }}>
                        <div style={{ fontWeight: 700, color: r.rawCoursePass ? '#3b82f6' : r.isAbsent ? '#ef4444' : r.isMalpractice ? '#f97316' : r.isHeldback || r.isHeld ? '#9333ea' : '#d97706' }}>
                          {r.statusLabel}
                        </div>
                        <div style={{ fontSize: '10px', color: 'var(--muted)' }}>
                          {r.isExcluded
                            ? 'Excluded'
                            : r.requiredMod === 0
                              ? '0 needed'
                              : r.requiredMod !== null
                                ? `Needs +${r.requiredMod}`
                                : !r.isEligible
                                  ? 'PR-Only off'
                                  : `Deficit +${r.exactDeficit}`}
                        </div>
                      </td>
                      {Array.from({ length: 11 }, (_, m) => {
                        const tok = r.modCellToken(m);
                        const passed = r.passAtMod[m];
                        const isA = m === compareLevelA;
                        const isB = m === compareLevelB;
                        return (
                          <td
                            key={m}
                            style={{
                              padding: '6px 4px',
                              textAlign: 'center',
                              fontWeight: 700,
                              fontSize: '10.5px',
                              background: isB ? 'rgba(16, 185, 129, 0.08)' : isA ? 'rgba(59, 130, 246, 0.08)' : 'transparent',
                              color: r.isAbsent
                                ? '#ef4444'
                                : r.isMalpractice
                                  ? '#f97316'
                                  : r.isHeld
                                    ? '#9333ea'
                                    : passed
                                      ? '#10b981'
                                      : 'var(--muted)'
                            }}
                          >
                            {tok}
                          </td>
                        );
                      })}
                      <td style={{ padding: '7px 10px', textAlign: 'center', background: 'rgba(14, 165, 233, 0.04)' }}>
                        {isRescuedAB ? (
                          <span style={{ padding: '2px 7px', borderRadius: '10px', background: 'rgba(16, 185, 129, 0.16)', color: '#059669', fontWeight: 700, fontSize: '10.5px' }}>
                            Rescued (+{r.requiredMod})
                          </span>
                        ) : r.isExcluded ? (
                          <span style={{ color: 'var(--muted)', fontSize: '10.5px' }}>Excluded</span>
                        ) : r.passAtMod[compareLevelA] ? (
                          <span style={{ color: '#3b82f6', fontWeight: 600, fontSize: '10.5px' }}>Already Pass</span>
                        ) : (
                          <span style={{ color: 'var(--muted)', fontSize: '10.5px' }}>Remains Fail</span>
                        )}
                      </td>
                    </tr>
                  );
                })
              )}
            </tbody>
          </table>
        </div>
      ) : (
        <div style={{ overflow: 'auto', maxHeight: '62vh', border: '1px solid var(--line)', borderRadius: '8px', background: 'var(--panel)' }}>
          <table style={{ width: '100%', borderCollapse: 'collapse', fontSize: '11.5px' }}>
            <thead style={{ position: 'sticky', top: 0, background: 'var(--bg)', zIndex: 10, borderBottom: '2px solid var(--line)' }}>
              <tr>
                <th style={{ padding: '9px 10px', textAlign: 'left', color: 'var(--muted)' }}>Student (PRN / Seat)</th>
                <th style={{ padding: '9px 8px', textAlign: 'center', color: 'var(--muted)' }}>Courses</th>
                <th style={{ padding: '9px 8px', textAlign: 'center', color: '#ef4444' }}>Ab</th>
                <th style={{ padding: '9px 8px', textAlign: 'center', color: '#f97316' }}>MP</th>
                <th style={{ padding: '9px 8px', textAlign: 'center', color: '#9333ea' }}>HB</th>
                <th style={{ padding: '9px 8px', textAlign: 'center', color: '#3b82f6' }}>+0</th>
                {Array.from({ length: 10 }, (_, idx) => {
                  const m = idx + 1;
                  return (
                    <th
                      key={m}
                      style={{
                        padding: '9px 5px',
                        textAlign: 'center',
                        color: m === compareLevelB ? '#10b981' : m === compareLevelA ? '#3b82f6' : 'var(--muted)',
                        background: m === compareLevelB ? 'rgba(16, 185, 129, 0.1)' : m === compareLevelA ? 'rgba(59, 130, 246, 0.1)' : 'transparent'
                      }}
                    >
                      +{m}
                    </th>
                  );
                })}
                <th style={{ padding: '9px 10px', textAlign: 'center', color: 'var(--muted)' }}>Full Pass Mod</th>
                <th style={{ padding: '9px 10px', textAlign: 'center', color: '#0284c7' }}>+{compareLevelA} → +{compareLevelB}</th>
              </tr>
            </thead>
            <tbody>
              {pagedList.length === 0 ? (
                <tr>
                  <td colSpan={18} style={{ padding: '32px', textAlign: 'center', color: 'var(--muted)' }}>
                    No student summaries match the active filters.
                  </td>
                </tr>
              ) : (
                pagedList.map((stu) => {
                  const isExpanded = expandedStudentKeys.has(stu.studentKey);
                  const newlyFull = !stu.allPassedAtMod[compareLevelA] && stu.allPassedAtMod[compareLevelB];
                  return (
                    <Fragment key={stu.studentKey}>
                      <tr
                        onClick={() => toggleExpandStudent(stu.studentKey)}
                        style={{
                          borderBottom: '1px solid var(--line)',
                          cursor: 'pointer',
                          background: newlyFull ? 'rgba(16, 185, 129, 0.06)' : 'transparent'
                        }}
                      >
                        <td style={{ padding: '8px 10px' }}>
                          <div style={{ display: 'flex', alignItems: 'center', gap: '6px' }}>
                            {isExpanded ? <ChevronDown size={14} /> : <ChevronRight size={14} />}
                            <div>
                              <div style={{ fontWeight: 700, color: 'var(--ink)' }}>
                                {stu.prn || stu.seat} {stu.studentName ? `· ${stu.studentName}` : ''}
                              </div>
                              <div style={{ fontSize: '10px', color: 'var(--muted)' }}>
                                {stu.seat && stu.prn ? `${stu.seat} · ` : ''}{stu.program}
                              </div>
                            </div>
                          </div>
                        </td>
                        <td style={{ padding: '8px', textAlign: 'center', fontWeight: 700 }}>{stu.totalCourses}</td>
                        <td style={{ padding: '8px', textAlign: 'center', color: stu.absentCourses > 0 ? '#ef4444' : 'var(--muted)' }}>{stu.absentCourses}</td>
                        <td style={{ padding: '8px', textAlign: 'center', color: stu.malpracticeCourses > 0 ? '#f97316' : 'var(--muted)' }}>{stu.malpracticeCourses}</td>
                        <td style={{ padding: '8px', textAlign: 'center', color: stu.heldbackCourses > 0 ? '#9333ea' : 'var(--muted)' }}>{stu.heldbackCourses}</td>
                        {Array.from({ length: 11 }, (_, m) => (
                          <td
                            key={m}
                            style={{
                              padding: '8px 5px',
                              textAlign: 'center',
                              fontWeight: stu.allPassedAtMod[m] ? 700 : 500,
                              color: stu.allPassedAtMod[m] ? '#10b981' : 'var(--muted)',
                              background: m === compareLevelB ? 'rgba(16, 185, 129, 0.06)' : m === compareLevelA ? 'rgba(59, 130, 246, 0.06)' : 'transparent'
                            }}
                          >
                            {stu.passedCoursesAtMod[m]}/{stu.totalCourses}
                          </td>
                        ))}
                        <td style={{ padding: '8px 10px', textAlign: 'center', fontWeight: 700 }}>
                          {stu.excludedCourses > 0 ? (
                            <span style={{ color: '#ef4444' }}>Blocked</span>
                          ) : stu.minModForFullPass !== null ? (
                            <span style={{ color: '#10b981' }}>+{stu.minModForFullPass}</span>
                          ) : (
                            <span style={{ color: 'var(--muted)' }}>&gt; +10</span>
                          )}
                        </td>
                        <td style={{ padding: '8px 10px', textAlign: 'center' }}>
                          {newlyFull ? (
                            <span style={{ padding: '2px 7px', borderRadius: '10px', background: 'rgba(16, 185, 129, 0.16)', color: '#059669', fontWeight: 700, fontSize: '10.5px' }}>
                              Full Pass at +{compareLevelB}
                            </span>
                          ) : stu.allPassedAtMod[compareLevelA] ? (
                            <span style={{ color: '#3b82f6', fontWeight: 600, fontSize: '10.5px' }}>Already All Pass</span>
                          ) : (
                            <span style={{ color: 'var(--muted)', fontSize: '10.5px' }}>Partial / Blocked</span>
                          )}
                        </td>
                      </tr>
                      {isExpanded && (
                        <tr style={{ background: 'var(--bg)', borderBottom: '1px solid var(--line)' }}>
                          <td colSpan={18} style={{ padding: '8px 16px' }}>
                            <div style={{ fontSize: '11px', fontWeight: 700, marginBottom: '6px', color: 'var(--muted)' }}>
                              Course Breakdown for {stu.prn || stu.seat}
                            </div>
                            <div style={{ display: 'flex', flexDirection: 'column', gap: '4px' }}>
                              {stu.courses.map((c) => (
                                <div key={c.id} style={{ display: 'flex', justifyContent: 'space-between', flexWrap: 'wrap', gap: '8px', padding: '5px 8px', borderRadius: '5px', border: '1px solid var(--line)', background: 'var(--panel)' }}>
                                  <span>
                                    <strong>{c.courseCode}</strong> {c.courseName}
                                  </span>
                                  <span style={{ color: 'var(--muted)' }}>
                                    ESE: {c.isExcluded ? c.statusLabel : `${c.eseObtained}/${c.eseMax} (Min ${c.eseMin})`} | Overall: {c.isExcluded ? '-' : `${c.courseOverall}/${c.overallMax} (Min ${c.overallMin})`} | Status: <strong>{c.statusLabel}</strong>
                                  </span>
                                </div>
                              ))}
                            </div>
                          </td>
                        </tr>
                      )}
                    </Fragment>
                  );
                })
              )}
            </tbody>
          </table>
        </div>
      )}

      {totalPages > 1 && (
        <div style={{ display: 'flex', justifyContent: 'space-between', alignItems: 'center', fontSize: '12px', color: 'var(--muted)' }}>
          <span>
            Showing {(safePage - 1) * PAGE_SIZE + 1}–{Math.min(safePage * PAGE_SIZE, activeList.length)} of {activeList.length} rows
          </span>
          <div style={{ display: 'flex', gap: '6px' }}>
            <button
              type="button"
              disabled={safePage <= 1}
              onClick={() => setCurrentPage((p) => Math.max(1, p - 1))}
              style={{ padding: '4px 10px', borderRadius: '5px', border: '1px solid var(--line)', background: 'var(--panel)', color: 'var(--ink)', cursor: safePage <= 1 ? 'not-allowed' : 'pointer' }}
            >
              Prev
            </button>
            <span style={{ padding: '4px 8px', fontWeight: 700, color: 'var(--ink)' }}>
              Page {safePage} / {totalPages}
            </span>
            <button
              type="button"
              disabled={safePage >= totalPages}
              onClick={() => setCurrentPage((p) => Math.min(totalPages, p + 1))}
              style={{ padding: '4px 10px', borderRadius: '5px', border: '1px solid var(--line)', background: 'var(--panel)', color: 'var(--ink)', cursor: safePage >= totalPages ? 'not-allowed' : 'pointer' }}
            >
              Next
            </button>
          </div>
        </div>
      )}
    </div>
  );
};

export default StudentWiseSimulationPanel;
