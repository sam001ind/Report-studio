import { useState, useRef } from 'react';
import * as XLSX from 'xlsx';
import { CalendarDays } from 'lucide-react';
import ToolTopBar from '../components/ToolTopBar';
import { readSpreadsheetFile } from '../utils/excelParser';
import { downloadGuidedExcelTemplate, EXCEL_IMPORT_TEMPLATES } from '../utils/excelTemplateBuilder';
import {
  buildSchedulerExportData,
  checkGroupDayFeasibility,
  consolidateSchedulerRows,
  countSlotConflicts,
  findSampleRuleConflicts,
  matchesTwoTierRule,
  scheduleTimetableSlots
} from '../utils/schedulerHelpers';

const EMPTY_STATS = { rawRows: 0, students: 0, papers: 0 };

const SchedulerPage = () => {
  const [loading, setLoading] = useState(false);
  const [loadingText, setLoadingText] = useState("");
  const [isDragging, setIsDragging] = useState(false);
  const [uploadedPackages, setUploadedPackages] = useState([]);
  const [stats, setStats] = useState(EMPTY_STATS);
  const [rules, setRules] = useState([]);
  const [finalSlots, setFinalSlots] = useState([]);
  const [slotDetails, setSlotDetails] = useState([]);
  const [slotDates, setSlotDates] = useState({});
  const [rulesDirty, setRulesDirty] = useState(false);
  const [feasibilityByRule, setFeasibilityByRule] = useState({});
  const [paperMap, setPaperMap] = useState(new Map());
  const [enrollmentMapState, setEnrollmentMapState] = useState(new Map());
  const [hierarchicalMap, setHierarchicalMap] = useState(new Map());
  const [creatorMode, setCreatorMode] = useState('course'); // 'course' | 'group'

  // Refs for holding massive datasets without triggering unnecessary re-renders
  const packagesRef = useRef([]);
  const dataRef = useRef({
    masterDataset: [],
    uniquePrns: new Set(),
    uniquePapers: new Map(),
    enrollmentMap: new Map()
  });

  const applyConsolidation = (packages, mode) => {
    if (!packages || packages.length === 0) {
      dataRef.current = {
        masterDataset: [],
        uniquePrns: new Set(),
        uniquePapers: new Map(),
        enrollmentMap: new Map()
      };
      setPaperMap(new Map());
      setEnrollmentMapState(new Map());
      setHierarchicalMap(new Map());
      setStats(EMPTY_STATS);
      setFinalSlots([]);
      setSlotDetails([]);
      setSlotDates({});
      return;
    }

    setLoadingText(`Consolidating ${packages.length} package${packages.length > 1 ? 's' : ''} and deduplicating entries...`);
    const combinedRawRows = packages.flatMap(pkg => pkg.rows);
    const result = consolidateSchedulerRows(combinedRawRows, mode);

    dataRef.current = {
      masterDataset: result.masterDataset,
      uniquePrns: result.uniquePrns,
      uniquePapers: result.uniquePapers,
      enrollmentMap: result.enrollmentMap
    };

    setPaperMap(new Map(result.uniquePapers));
    setEnrollmentMapState(result.enrollmentMap);
    setHierarchicalMap(result.hierarchicalMap);
    setStats(result.stats);
    setFinalSlots([]);
    setSlotDetails([]);
    setSlotDates({});
    setRulesDirty(false);
    setFeasibilityByRule({});
  };

  const syncPackageMetadata = (packages) => {
    setUploadedPackages(packages.map(({ id, name, rowCount }) => ({ id, name, rowCount })));
  };

  const processSelectedFiles = async (fileList) => {
    const files = Array.from(fileList || []);
    if (files.length === 0) return;

    setLoading(true);
    const newlyParsed = [];
    const errors = [];

    try {
      for (let i = 0; i < files.length; i++) {
        const file = files[i];
        setLoadingText(`Scanning package ${i + 1} of ${files.length}: ${file.name}...`);
        try {
          const { rows } = await readSpreadsheetFile(file);
          newlyParsed.push({
            id: `${Date.now()}_${i}_${Math.random().toString(36).slice(2, 8)}`,
            name: file.name,
            rowCount: rows.length,
            rows
          });
        } catch (fileErr) {
          console.error(fileErr);
          errors.push(`${file.name}: ${fileErr.message}`);
        }
      }

      if (newlyParsed.length > 0) {
        const nextPackages = [...packagesRef.current, ...newlyParsed];
        packagesRef.current = nextPackages;
        syncPackageMetadata(nextPackages);
        applyConsolidation(nextPackages, creatorMode);
      }

      if (errors.length > 0) {
        alert(`Processing Exception:\n${errors.join('\n')}`);
      }
    } finally {
      setLoading(false);
    }
  };

  const handleFileUpload = async (e) => {
    const files = e.target.files;
    if (!files || files.length === 0) return;
    await processSelectedFiles(files);
    if (e.target) e.target.value = '';
  };

  const handleDrop = async (e) => {
    e.preventDefault();
    e.stopPropagation();
    setIsDragging(false);
    if (e.dataTransfer?.files?.length) {
      await processSelectedFiles(e.dataTransfer.files);
    }
  };

  const removePackage = (packageId) => {
    const nextPackages = packagesRef.current.filter(pkg => pkg.id !== packageId);
    packagesRef.current = nextPackages;
    syncPackageMetadata(nextPackages);
    applyConsolidation(nextPackages, creatorMode);
  };

  const clearAllPackages = () => {
    packagesRef.current = [];
    setUploadedPackages([]);
    applyConsolidation([], creatorMode);
  };

  const handleModeSwitch = (nextMode) => {
    if (nextMode === creatorMode) return;
    setCreatorMode(nextMode);
    applyConsolidation(packagesRef.current, nextMode);
  };

  const addRule = () => {
    setRules(prev => [
      ...prev,
      { id: `${Date.now()}_${Math.random().toString(36).slice(2, 7)}`, type: 'pool', mainGroup: '', subGroups: [], targetDays: 2 }
    ]);
    if (finalSlots.length > 0) setRulesDirty(true);
  };

  const runFeasibilityCheck = (rule, matchedPapers, targetDaysOverride) => {
    const days = Math.max(1, Math.floor(Number(targetDaysOverride ?? rule.targetDays ?? 2) || 2));
    const sig = `${stats.rawRows}_${rule.mainGroup}_${rule.subGroups.join(',')}_${days}`;
    const result = checkGroupDayFeasibility(matchedPapers, enrollmentMapState, days);
    setFeasibilityByRule(prev => ({ ...prev, [rule.id]: { sig, result } }));
  };

  const updateRule = (id, field, value, autoRebuild = true) => {
    const nextRules = rules.map(r => r.id === id ? { ...r, [field]: value } : r);
    setRules(nextRules);
    if (finalSlots.length > 0) {
      if (autoRebuild && stats.rawRows > 0) {
        buildTimetable(nextRules);
      } else {
        setRulesDirty(true);
      }
    }
  };

  const updateRuleFields = (id, patch) => {
    const nextRules = rules.map(r => r.id === id ? { ...r, ...patch } : r);
    setRules(nextRules);
    if (finalSlots.length > 0 && stats.rawRows > 0) {
      buildTimetable(nextRules);
    }
  };

  const removeRule = (id) => {
    const nextRules = rules.filter(r => r.id !== id);
    setRules(nextRules);
    if (finalSlots.length > 0 && stats.rawRows > 0) {
      buildTimetable(nextRules);
    }
  };

  const buildTimetable = (rulesOverride) => {
    const activeRules = Array.isArray(rulesOverride) ? rulesOverride : rules;
    setLoading(true);
    setLoadingText("Resolving non-overlapping graph matrices...");

    // Use timeout to allow UI to update loading state before heavy calculation
    setTimeout(() => {
      try {
        const uniquePapers = paperMap;
        const enrollmentMap = enrollmentMapState;
        const structuredSlots = scheduleTimetableSlots({ uniquePapers, enrollmentMap, rules: activeRules });
        const computedDetails = structuredSlots.map(slotPapers => {
          const matchedRule = activeRules.find(
            r => r.mainGroup && r.subGroups.length > 0 && slotPapers.some(c => matchesTwoTierRule(c, r))
          );
          const clashCount = countSlotConflicts(slotPapers, enrollmentMap);
          const slotLabel = matchedRule
            ? `${matchedRule.type === 'universal-group' ? 'Universal' : 'Parallel Pool'}: ${matchedRule.mainGroup}`
            : 'Auto-Scheduled Core';
          return { slotLabel, clashCount };
        });
        setFinalSlots(structuredSlots);
        setSlotDetails(computedDetails);
        setSlotDates({});
        setRulesDirty(false);
      } catch (e) {
        console.error(e);
        alert("Scheduling Error: " + e.message);
      } finally {
        setLoading(false);
      }
    }, 50);
  };

  const switchRuleTypeAndRebuild = (ruleId, nextType) => {
    const updatedRules = rules.map(r => r.id === ruleId ? { ...r, type: nextType } : r);
    setRules(updatedRules);
    if (stats.rawRows > 0) {
      buildTimetable(updatedRules);
    }
  };

  const handleExportExcel = () => {
    if (!finalSlots || finalSlots.length === 0) return;
    const { scheduleRows, summaryRows } = buildSchedulerExportData({
      finalSlots,
      slotDetails,
      slotDates,
      paperMap,
      enrollmentMap: enrollmentMapState,
      creatorMode
    });

    const wb = XLSX.utils.book_new();
    const wsSchedule = XLSX.utils.json_to_sheet(scheduleRows);
    wsSchedule['!cols'] = [
      { wch: 14 },
      { wch: 14 },
      { wch: 24 },
      { wch: 20 },
      { wch: 46 },
      { wch: 18 },
      { wch: 16 }
    ];
    XLSX.utils.book_append_sheet(wb, wsSchedule, 'Timetable Schedule');

    const wsSummary = XLSX.utils.json_to_sheet(summaryRows);
    wsSummary['!cols'] = [
      { wch: 14 },
      { wch: 14 },
      { wch: 24 },
      { wch: 14 },
      { wch: 18 },
      { wch: 14 },
      { wch: 60 }
    ];
    XLSX.utils.book_append_sheet(wb, wsSummary, 'Day Summary');

    const timestamp = new Date().toISOString().slice(0, 10);
    XLSX.writeFile(wb, `Master_Timetable_${creatorMode}_${timestamp}.xlsx`);
  };

  return (
    <div style={{ minHeight: '100vh', background: 'var(--bg)', color: 'var(--ink)' }}>
      <ToolTopBar
        title="Timetable Scheduler"
        subtitle="Build conflict-free examination schedules across courses or groups with automated feasibility checking."
        icon={CalendarDays}
        maxWidth="1400px"
      />
      <div className="og-page-wrap" style={{ maxWidth: '1400px' }}>

      {/* Mode Selector Toggle */}
      <div data-tool-tabs style={{ display: 'flex', gap: '12px', marginBottom: '24px' }}>
        <button
          aria-pressed={creatorMode === 'course'} onClick={() => handleModeSwitch('course')}
          style={{
            padding: '10px 20px',
            borderRadius: '8px',
            fontWeight: 600,
            border: '1px solid var(--line)',
            background: creatorMode === 'course' ? 'var(--accent)' : 'var(--panel)',
            color: creatorMode === 'course' ? 'white' : 'var(--ink)',
            cursor: 'pointer'
          }}
        >
          Course-Based Creator (PRN Conflicts)
        </button>
        <button
          aria-pressed={creatorMode === 'group'} onClick={() => handleModeSwitch('group')}
          style={{
            padding: '10px 20px',
            borderRadius: '8px',
            fontWeight: 600,
            border: '1px solid var(--line)',
            background: creatorMode === 'group' ? 'var(--accent)' : 'var(--panel)',
            color: creatorMode === 'group' ? 'white' : 'var(--ink)',
            cursor: 'pointer'
          }}
        >
          Group-Based Creator (Class/Div Conflicts)
        </button>
      </div>

      <p className="subtitle">Consolidate one or more ZIP/Excel datasets, isolate structural blocks, map calendar execution dates, and generate sorted venue logs.</p>

      <div style={{ display: 'grid', gridTemplateColumns: '2fr 1fr', gap: '32px', marginBottom: '32px' }}>

        {/* Step 1: Upload */}
        <div style={{ background: 'white', padding: '24px', borderRadius: '12px', border: '1px solid var(--line)', boxShadow: 'var(--shadow)' }}>
          <div style={{ display: 'flex', justifyContent: 'space-between', alignItems: 'center', gap: '12px', marginBottom: '8px' }}>
            <h3 style={{ margin: 0, display: 'flex', alignItems: 'center', gap: '8px' }}>
              <span>📁</span> Step 1: Drop &amp; Import Multiple ZIPs or {creatorMode === 'group' ? 'Group' : 'Student'} Excel Datasets
            </h3>
            <div style={{ display: 'flex', alignItems: 'center', gap: '8px' }}>
              <button
                type="button"
                onClick={() => downloadGuidedExcelTemplate(EXCEL_IMPORT_TEMPLATES.scheduler)}
                title="Download guided Timetable Scheduler enrollment template with 3 sample rows and Instructions_Guide"
                style={{ background: 'var(--bg)', border: '1px solid var(--line)', color: 'var(--ink)', borderRadius: '6px', padding: '4px 10px', fontSize: '12px', fontWeight: 600, cursor: 'pointer' }}
              >
                📄 Template (.xlsx)
              </button>
              {uploadedPackages.length > 0 && (
                <button
                  type="button"
                  onClick={clearAllPackages}
                  style={{
                    background: 'transparent',
                    border: '1px solid #fecaca',
                    color: '#dc2626',
                    borderRadius: '6px',
                    padding: '4px 10px',
                    fontSize: '12px',
                    fontWeight: 600,
                    cursor: 'pointer'
                  }}
                >
                  Clear All ({uploadedPackages.length})
                </button>
              )}
            </div>
          </div>
          <p style={{ color: 'var(--muted)', fontSize: '14px', marginBottom: '16px' }}>
            Select or drop one or more compressed archives (.zip) or workbooks (.xlsx, .xls, .csv) containing {creatorMode === 'group' ? 'group and paper details' : 'student PRN and paper details'}. You can upload additional ZIPs anytime to merge into the consolidated dataset.
          </p>

          <label
            onDragOver={(e) => { e.preventDefault(); e.stopPropagation(); setIsDragging(true); }}
            onDragLeave={(e) => { e.preventDefault(); e.stopPropagation(); setIsDragging(false); }}
            onDrop={handleDrop}
            style={{
              display: 'block',
              border: `2px dashed ${isDragging ? 'var(--accent)' : 'var(--line)'}`,
              borderRadius: '12px',
              padding: '32px 24px',
              textAlign: 'center',
              cursor: 'pointer',
              background: isDragging ? 'var(--accent-soft)' : 'var(--bg)',
              transition: 'all 0.2s'
            }}
          >
            <input type="file" multiple style={{ display: 'none' }} accept=".zip,.xlsx,.xls,.xlsm,.csv,.tsv" onChange={handleFileUpload} />
            <div style={{ fontSize: '32px', marginBottom: '8px' }}>📥</div>
            <div style={{ fontWeight: 600 }}>
              {uploadedPackages.length > 0
                ? 'Click to add more ZIP/Excel datasets or drag & drop here'
                : 'Click to browse or drop multiple ZIP/Excel datasets here'}
            </div>
            <div style={{ fontSize: '12px', color: 'var(--muted)', marginTop: '4px' }}>
              Supports multiple .zip archives and spreadsheets — merges and deduplicates automatically in browser
            </div>
          </label>

          {uploadedPackages.length > 0 && (
            <div style={{ marginTop: '16px' }}>
              <div style={{ fontSize: '12px', fontWeight: 600, color: 'var(--muted)', marginBottom: '8px' }}>
                Consolidated Source Packages ({uploadedPackages.length})
              </div>
              <div style={{ display: 'flex', flexWrap: 'wrap', gap: '8px' }}>
                {uploadedPackages.map(pkg => (
                  <div
                    key={pkg.id}
                    style={{
                      display: 'inline-flex',
                      alignItems: 'center',
                      gap: '8px',
                      padding: '6px 10px',
                      borderRadius: '8px',
                      border: '1px solid var(--line)',
                      background: 'var(--bg)',
                      fontSize: '12px'
                    }}
                  >
                    <span style={{ fontWeight: 600 }}>{pkg.name}</span>
                    <span style={{ color: 'var(--muted)', fontFamily: 'monospace' }}>
                      ({pkg.rowCount.toLocaleString()} rows)
                    </span>
                    <button
                      type="button"
                      onClick={() => removePackage(pkg.id)}
                      title={`Remove ${pkg.name}`}
                      style={{
                        background: 'transparent',
                        border: 'none',
                        color: '#ef4444',
                        cursor: 'pointer',
                        fontWeight: 700,
                        padding: '0 2px',
                        lineHeight: 1
                      }}
                    >
                      ✕
                    </button>
                  </div>
                ))}
              </div>
            </div>
          )}

          {loading && (
            <div style={{ marginTop: '16px', padding: '12px', background: 'var(--accent-soft)', color: 'var(--accent)', borderRadius: '8px', fontWeight: 500, display: 'flex', gap: '8px', alignItems: 'center' }}>
              <span>⚙️</span> {loadingText}
            </div>
          )}
        </div>

        {/* Overview Stats */}
        <div style={{ background: 'white', padding: '24px', borderRadius: '12px', border: '1px solid var(--line)', boxShadow: 'var(--shadow)', display: 'flex', flexDirection: 'column', justifyContent: 'space-between' }}>
          <div>
            <h3 style={{ marginTop: 0, display: 'flex', alignItems: 'center', gap: '8px' }}>
              <span>📊</span> Structural Overview
            </h3>
            <div style={{ display: 'flex', justifyContent: 'space-between', padding: '12px 0', borderBottom: '1px solid var(--line)' }}>
              <span style={{ color: 'var(--muted)' }}>Loaded Packages:</span>
              <strong style={{ fontFamily: 'monospace' }}>{uploadedPackages.length || '-'}</strong>
            </div>
            <div style={{ display: 'flex', justifyContent: 'space-between', padding: '12px 0', borderBottom: '1px solid var(--line)' }}>
              <span style={{ color: 'var(--muted)' }}>Total Valid Records:</span>
              <strong style={{ fontFamily: 'monospace' }}>{stats.rawRows || '-'}</strong>
            </div>
            <div style={{ display: 'flex', justifyContent: 'space-between', padding: '12px 0', borderBottom: '1px solid var(--line)' }}>
              <span style={{ color: 'var(--muted)' }}>{creatorMode === 'group' ? 'Unique Active Groups:' : 'Unique Active Students:'}</span>
              <strong style={{ fontFamily: 'monospace' }}>{stats.students || '-'}</strong>
            </div>
            <div style={{ display: 'flex', justifyContent: 'space-between', padding: '12px 0' }}>
              <span style={{ color: 'var(--muted)' }}>Identified Distinct Papers:</span>
              <strong style={{ fontFamily: 'monospace' }}>{stats.papers || '-'}</strong>
            </div>
          </div>

          <button
            className="primary"
            style={{ width: '100%', marginTop: '24px', opacity: stats.rawRows === 0 ? 0.5 : 1 }}
            disabled={stats.rawRows === 0}
            onClick={buildTimetable}
          >
            ⚡ Build Rule-Compliant Timetable
          </button>
        </div>
      </div>

      {/* Step 2: Rules */}
      <div style={{ background: 'white', padding: '24px', borderRadius: '12px', border: '1px solid var(--line)', boxShadow: 'var(--shadow)', marginBottom: '32px', opacity: stats.rawRows === 0 ? 0.5 : 1, pointerEvents: stats.rawRows === 0 ? 'none' : 'auto' }}>
        <div style={{ display: 'flex', justifyContent: 'space-between', alignItems: 'center', flexWrap: 'wrap', gap: '12px', marginBottom: '16px' }}>
          <h3 style={{ margin: 0, display: 'flex', alignItems: 'center', gap: '8px' }}>
            <span>⚙️</span> Step 2: Configure Two-Tier Allocation Checklists
          </h3>
          <div style={{ display: 'flex', gap: '8px', alignItems: 'center' }}>
            <button type="button" className="secondary" onClick={addRule}>+ Add New Custom Rule</button>
            <button
              type="button"
              className="primary"
              disabled={stats.rawRows === 0}
              onClick={buildTimetable}
            >
              ⚡ Build Rule-Compliant Timetable
            </button>
          </div>
        </div>
        {rulesDirty && (
          <div style={{ marginBottom: '16px', padding: '10px 14px', borderRadius: '8px', background: 'var(--warning-soft)', border: '1px solid rgba(245, 158, 11, 0.45)', color: 'var(--warning-ink)', fontSize: '13px', fontWeight: 600 }}>
            Rule settings were modified. Click <strong>⚡ Build Rule-Compliant Timetable</strong> to regenerate Master Plan Slots with the updated settings.
          </div>
        )}
        <p style={{ color: 'var(--muted)', fontSize: '14px', marginBottom: '24px' }}>
          Click <strong>+ Add New Custom Rule</strong> to insert a configuration block. Select your discovered Main Group, pick which subgroup patterns should bundle together into isolated slots, and click <strong>⚡ Build Rule-Compliant Timetable</strong>.
        </p>

        <div style={{ display: 'grid', gridTemplateColumns: 'repeat(auto-fill, minmax(320px, 1fr))', gap: '16px' }}>
          {rules.map(rule => {
            const discoveredSubs = rule.mainGroup
              ? Array.from(hierarchicalMap.get(rule.mainGroup) || []).sort()
              : [];
            const matchedPapers = rule.mainGroup && rule.subGroups.length > 0
              ? Array.from(paperMap.keys()).filter(code => matchesTwoTierRule(code, rule))
              : [];
            const matchedPaperCount = matchedPapers.length;
            const ruleConflictPairs = rule.type === 'pool' && matchedPaperCount > 1
              ? countSlotConflicts(matchedPapers, enrollmentMapState)
              : 0;
            const ruleSampleConflicts = ruleConflictPairs > 0
              ? findSampleRuleConflicts(matchedPapers, enrollmentMapState, 3)
              : [];

            return (
            <div key={rule.id} style={{ 
              padding: '16px', 
              borderRadius: '12px', 
              border: `1px solid ${rule.type === 'universal-group' ? 'rgba(245, 158, 11, 0.45)' : 'rgba(16, 185, 129, 0.45)'}`,
              background: rule.type === 'universal-group' ? 'var(--warning-soft)' : 'var(--success-soft)' 
            }}>
              <div style={{ display: 'flex', justifyContent: 'space-between', marginBottom: '12px', gap: '8px' }}>
                <select 
                  value={rule.type} 
                  onChange={e => updateRule(rule.id, 'type', e.target.value)}
                  style={{ fontWeight: 600, padding: '4px 8px', borderRadius: '4px', border: '1px solid var(--line)', flex: 1, minWidth: 0 }}
                >
                  <option value="pool">Elective Parallel Pool (Splits on Overlaps)</option>
                  <option value="universal-group">Universal Consolidated Day (All in 1 Day)</option>
                </select>
                <button type="button" onClick={() => removeRule(rule.id)} style={{ background: 'transparent', border: 'none', color: '#ef4444', cursor: 'pointer', fontWeight: 'bold' }}>✕</button>
              </div>

              <div className="form-group" style={{ marginBottom: '12px' }}>
                <label style={{ fontSize: '11px', textTransform: 'uppercase', color: 'var(--muted)' }}>1. Main Group</label>
                <select 
                  value={rule.mainGroup} 
                  onChange={e => {
                    const nextMain = e.target.value;
                    updateRuleFields(rule.id, { mainGroup: nextMain, subGroups: nextMain ? ['ALL'] : [] });
                  }}
                  style={{ width: '100%', padding: '6px', borderRadius: '6px', border: '1px solid var(--line)' }}
                >
                  <option value="">-- Select Main Group --</option>
                  {Array.from(hierarchicalMap.keys()).sort().map(key => (
                    <option key={key} value={key}>{key}</option>
                  ))}
                </select>
              </div>

              <div className="form-group" style={{ marginBottom: 0 }}>
                <label style={{ fontSize: '11px', textTransform: 'uppercase', color: 'var(--muted)' }}>2. Refine Subgroups (Multi-Select)</label>
                <div style={{ background: 'var(--panel)', border: '1px solid var(--line)', borderRadius: '6px', padding: '8px', maxHeight: '140px', overflowY: 'auto' }}>
                  {!rule.mainGroup ? (
                    <div style={{ fontSize: '12px', color: 'var(--muted)', fontStyle: 'italic' }}>Select a main group first...</div>
                  ) : (
                    <>
                      <label style={{ display: 'flex', alignItems: 'center', gap: '8px', fontSize: '12px', fontWeight: 'bold', color: 'var(--accent)', borderBottom: '1px solid var(--line)', paddingBottom: '4px', marginBottom: '4px', cursor: 'pointer' }}>
                        <input 
                          type="checkbox" 
                          checked={rule.subGroups.includes('ALL')}
                          onChange={(e) => updateRule(rule.id, 'subGroups', e.target.checked ? ['ALL'] : [])}
                        />
                        [Select All Subgroups]
                      </label>
                      {discoveredSubs.length === 0 ? (
                        <div style={{ fontSize: '11px', color: 'var(--muted)', fontStyle: 'italic', padding: '2px 0' }}>
                          No department sub-prefixes detected; use [Select All Subgroups] above.
                        </div>
                      ) : (
                        discoveredSubs.map(sub => {
                          const isChecked = rule.subGroups.includes('ALL') || rule.subGroups.includes(sub);
                          return (
                            <label key={sub} style={{ display: 'flex', alignItems: 'center', gap: '8px', fontSize: '12px', color: 'var(--ink)', cursor: 'pointer', padding: '2px 0' }}>
                              <input 
                                type="checkbox" 
                                checked={isChecked}
                                onChange={(e) => {
                                  if (rule.subGroups.includes('ALL')) {
                                    // Expand ALL into all other subgroups when unchecking a specific one
                                    const updated = e.target.checked
                                      ? ['ALL']
                                      : discoveredSubs.filter(s => s !== sub);
                                    updateRule(rule.id, 'subGroups', updated);
                                    return;
                                  }
                                  const current = rule.subGroups;
                                  const updated = e.target.checked 
                                    ? [...current, sub] 
                                    : current.filter(s => s !== sub);
                                  updateRule(rule.id, 'subGroups', updated);
                                }}
                              />
                              <span style={{ fontFamily: 'monospace', background: 'var(--bg)', padding: '0 4px', border: '1px solid var(--line)', borderRadius: '4px' }}>{sub}</span>
                            </label>
                          );
                        })
                      )}
                    </>
                  )}
                </div>
                {rule.mainGroup && (
                  <div style={{ marginTop: '8px', fontSize: '11px', fontWeight: 600, color: matchedPaperCount > 0 ? 'var(--success-ink)' : 'var(--warning-ink)' }}>
                    {rule.subGroups.length === 0
                      ? 'Select at least 1 subgroup (or [Select All Subgroups]) to apply this rule.'
                      : `Matches ${matchedPaperCount} paper${matchedPaperCount === 1 ? '' : 's'}${rule.type === 'universal-group' ? ' → grouped into 1 single day' : ''}`}
                  </div>
                )}
                {ruleConflictPairs > 0 && (
                  <div style={{ marginTop: '8px', padding: '8px', borderRadius: '6px', background: 'var(--warning-soft)', border: '1px solid rgba(245, 158, 11, 0.45)', fontSize: '11px', color: 'var(--warning-ink)' }}>
                    <div>
                      <strong>Note:</strong> {ruleConflictPairs} paper pair{ruleConflictPairs === 1 ? '' : 's'} share {creatorMode === 'group' ? 'groups' : 'PRNs'}, so Parallel Pool will split across multiple days.
                    </div>
                    {ruleSampleConflicts.length > 0 && (
                      <div style={{ marginTop: '4px', fontSize: '10.5px', lineHeight: 1.4 }}>
                        {ruleSampleConflicts.map((c, idx) => (
                          <div key={idx}>
                            • <code>{c.a}</code> ↔ <code>{c.b}</code> ({creatorMode === 'group' ? 'Group' : 'PRN'}: <strong>{c.entity}</strong>)
                          </div>
                        ))}
                      </div>
                    )}
                    <button
                      type="button"
                      onClick={() => switchRuleTypeAndRebuild(rule.id, 'universal-group')}
                      style={{
                        marginTop: '6px',
                        padding: '4px 8px',
                        fontSize: '11px',
                        fontWeight: 700,
                        borderRadius: '4px',
                        border: '1px solid #d97706',
                        background: 'var(--panel)',
                        color: 'var(--warning-ink)',
                        cursor: 'pointer'
                      }}
                    >
                      Force All {matchedPaperCount} Papers into 1 Day &amp; Rebuild
                    </button>
                  </div>
                )}
                {rule.mainGroup && matchedPaperCount > 0 && (() => {
                  const targetDays = Math.max(1, Math.floor(Number(rule.targetDays ?? 2) || 2));
                  const currentSig = `${stats.rawRows}_${rule.mainGroup}_${rule.subGroups.join(',')}_${targetDays}`;
                  const savedCheck = feasibilityByRule[rule.id];
                  const activeCheck = savedCheck && savedCheck.sig === currentSig ? savedCheck.result : null;

                  return (
                    <div style={{ marginTop: '10px', paddingTop: '10px', borderTop: '1px dashed var(--line)' }}>
                      <div style={{ display: 'flex', alignItems: 'center', gap: '6px', flexWrap: 'wrap' }}>
                        <span style={{ fontSize: '11px', color: 'var(--muted)', fontWeight: 600 }}>Can conduct in</span>
                        <input
                          type="number"
                          min={1}
                          max={20}
                          value={rule.targetDays ?? 2}
                          onChange={(e) => {
                            const val = Math.max(1, Math.min(20, Number(e.target.value) || 2));
                            updateRule(rule.id, 'targetDays', val, false);
                            if (savedCheck) runFeasibilityCheck(rule, matchedPapers, val);
                          }}
                          style={{ width: '48px', padding: '3px 6px', fontSize: '12px', fontWeight: 700, borderRadius: '4px', border: '1px solid var(--line)', textAlign: 'center' }}
                        />
                        <span style={{ fontSize: '11px', color: 'var(--muted)', fontWeight: 600 }}>days?</span>
                        <button
                          type="button"
                          onClick={() => runFeasibilityCheck(rule, matchedPapers, targetDays)}
                          style={{
                            marginLeft: 'auto',
                            padding: '4px 10px',
                            fontSize: '11px',
                            fontWeight: 700,
                            borderRadius: '6px',
                            border: '1px solid var(--accent)',
                            background: 'var(--panel)',
                            color: 'var(--accent-glow, var(--accent))',
                            cursor: 'pointer'
                          }}
                        >
                          Check Days Feasibility
                        </button>
                      </div>

                      {activeCheck && (
                        <div style={{
                          marginTop: '8px',
                          padding: '8px 10px',
                          borderRadius: '6px',
                          fontSize: '11px',
                          background: activeCheck.canFitTarget ? 'var(--success-soft)' : 'var(--danger-soft)',
                          border: `1px solid ${activeCheck.canFitTarget ? 'rgba(16, 185, 129, 0.45)' : 'rgba(239, 68, 68, 0.45)'}`,
                          color: activeCheck.canFitTarget ? 'var(--success-ink)' : 'var(--danger-ink)'
                        }}>
                          <div style={{ fontWeight: 700 }}>
                            {activeCheck.canFitTarget
                              ? `✓ Yes — ${rule.mainGroup} (${activeCheck.paperCount} papers) fits in ${activeCheck.minDays} conflict-free day${activeCheck.minDays === 1 ? '' : 's'}!`
                              : `✕ No — ${rule.mainGroup} needs at least ${activeCheck.minDays} conflict-free days (cannot fit in ${activeCheck.targetDays}).`}
                          </div>
                          <div style={{ marginTop: '4px', display: 'flex', flexWrap: 'wrap', gap: '6px' }}>
                            {activeCheck.dayBuckets.map((bucket, dIdx) => (
                              <span
                                key={dIdx}
                                title={bucket.join(', ')}
                                style={{
                                  padding: '2px 6px',
                                  borderRadius: '4px',
                                  background: 'var(--panel)',
                                  border: '1px solid var(--line)',
                                  color: 'var(--ink)',
                                  fontFamily: 'monospace',
                                  fontSize: '10px'
                                }}
                              >
                                Day {dIdx + 1}: {bucket.length} paper{bucket.length === 1 ? '' : 's'}
                              </span>
                            ))}
                          </div>
                          {!activeCheck.canFitTarget && activeCheck.blockingCycle && (
                            <div style={{ marginTop: '6px', fontSize: '10.5px' }}>
                              Blocking overlap loop: <code style={{ fontFamily: 'monospace' }}>{activeCheck.blockingCycle.join(' ↔ ')}</code>
                            </div>
                          )}
                          {!activeCheck.canFitTarget && activeCheck.sampleConflicts.length > 0 && (
                            <div style={{ marginTop: '4px', fontSize: '10.5px' }}>
                              Sample conflict: {activeCheck.sampleConflicts[0].a} &amp; {activeCheck.sampleConflicts[0].b} share {creatorMode === 'group' ? 'group' : 'PRN'} <strong>{activeCheck.sampleConflicts[0].entity}</strong>
                            </div>
                          )}
                          {activeCheck.canFitTarget && rule.type !== 'pool' && (
                            <button
                              type="button"
                              onClick={() => switchRuleTypeAndRebuild(rule.id, 'pool')}
                              style={{
                                marginTop: '6px',
                                padding: '4px 8px',
                                fontSize: '11px',
                                fontWeight: 700,
                                borderRadius: '4px',
                                border: '1px solid #059669',
                                background: '#d1fae5',
                                color: '#065f46',
                                cursor: 'pointer'
                              }}
                            >
                              Switch to Parallel Pool ({activeCheck.minDays} Conflict-Free Day{activeCheck.minDays === 1 ? '' : 's'})
                            </button>
                          )}
                        </div>
                      )}
                    </div>
                  );
                })()}
              </div>
            </div>
            );
          })}
        </div>
      </div>

      {/* Output Grid */}
      {finalSlots.length > 0 && (
        <div style={{ background: 'white', padding: '24px', borderRadius: '12px', border: '1px solid var(--line)', boxShadow: 'var(--shadow)' }}>
          <div style={{ display: 'flex', justifyContent: 'space-between', alignItems: 'center', flexWrap: 'wrap', gap: '12px', marginBottom: '8px' }}>
            <h3 style={{ margin: 0 }}>🗓️ Master Plan Slots ({finalSlots.length} Days)</h3>
            <button
              type="button"
              className="primary"
              onClick={handleExportExcel}
              style={{ display: 'inline-flex', alignItems: 'center', gap: '6px' }}
            >
              📥 Export Master Timetable (.xlsx)
            </button>
          </div>
          <p style={{ color: 'var(--muted)', fontSize: '14px', marginBottom: '24px' }}>Generated schedule slots showing applied Step 2 rules and conflict verification. Assign formal calendar dates below and export to Excel.</p>
          
          <div style={{ display: 'grid', gridTemplateColumns: 'repeat(auto-fill, minmax(270px, 1fr))', gap: '16px' }}>
            {finalSlots.map((slotPapers, index) => {
              const details = slotDetails[index] || { slotLabel: 'Auto-Scheduled Core', clashCount: 0 };
              const { slotLabel, clashCount } = details;

              return (
              <div key={index} style={{ border: '1px solid var(--line)', borderRadius: '8px', overflow: 'hidden' }}>
                <div style={{ background: 'var(--bg)', padding: '8px 12px', borderBottom: '1px solid var(--line)', display: 'flex', alignItems: 'center', justifyContent: 'space-between', gap: '8px' }}>
                  <div>
                    <strong>Day {index + 1} Slot</strong>
                    <div style={{ fontSize: '11px', color: 'var(--muted)' }}>
                      {slotPapers.length} paper{slotPapers.length === 1 ? '' : 's'} · {slotLabel}
                    </div>
                  </div>
                  <div style={{ display: 'flex', flexDirection: 'column', alignItems: 'flex-end', gap: '4px' }}>
                    <input
                      type="date"
                      value={slotDates[index] || ''}
                      onChange={(e) => setSlotDates(prev => ({ ...prev, [index]: e.target.value }))}
                      style={{ padding: '4px', borderRadius: '4px', border: '1px solid var(--line)', fontSize: '12px' }}
                    />
                    <span style={{ fontSize: '10px', fontWeight: 700, color: clashCount === 0 ? '#047857' : '#b45309' }}>
                      {clashCount === 0 ? '✓ 0 Conflicts' : `⚠ ${clashCount} Clash Pair${clashCount === 1 ? '' : 's'}`}
                    </span>
                  </div>
                </div>
                <div style={{ padding: '12px', maxHeight: '200px', overflowY: 'auto' }}>
                  {slotPapers.map(code => (
                    <div key={code} style={{ fontSize: '12px', fontFamily: 'monospace', padding: '4px 0', borderBottom: '1px dashed var(--line)' }}>
                      {code} <br/>
                      <span style={{ fontSize: '10px', color: 'var(--muted)', whiteSpace: 'normal', fontFamily: 'var(--font-family)' }}>
                        {paperMap.get(code)}
                      </span>
                    </div>
                  ))}
                </div>
              </div>
              );
            })}
          </div>
        </div>
      )}
      </div>
    </div>
  );
};

export default SchedulerPage;
