import { useState, useEffect, useCallback, useMemo } from 'react';
import { useNavigate } from 'react-router-dom';
import * as XLSX from 'xlsx';
import { readWorkbook } from '../utils/readWorkbook';
import { TableProperties } from 'lucide-react';
import ToolTopBar from '../components/ToolTopBar';
import useEscapeKey from '../utils/useEscapeKey';
import { supabase } from '../supabaseClient';
import { useAuth } from '../context/AuthContext';
import { readSpreadsheetFile } from '../utils/excelParser';
import { extractPrnSeatRowsFromAoa, mergeRevaluationDatasets } from '../utils/revaluationHelpers';
import { forceTextColumns } from '../utils/paymentReconciliationHelpers';
import { loadSavedUserDetails, fetchUserDetailsFromSupabase } from '../data/userDetailsData';
import { neutralizeFormulaCell } from '../utils/securityGuard';
import { downloadGuidedExcelTemplate, EXCEL_IMPORT_TEMPLATES } from '../utils/excelTemplateBuilder';
import { confirmDialog } from '../components/ui/feedback';

/** The sample rows use courses of the chosen semesters, so the three templates match each other. */
const applicationTemplate = (valuationType) => {
  const template = EXCEL_IMPORT_TEMPLATES.revalApplications;
  if (valuationType !== 'even') return template;
  return {
    ...template,
    sheets: template.sheets.map((sheet) => ({
      ...sheet,
      rows: sheet.rows.map((row) => row.map((cell) => String(cell).replace(/^KU1/, 'KU2')))
    }))
  };
};

const RevaluationPage = () => {
  const navigate = useNavigate();
  const { user } = useAuth();
  const [valuationType, setValuationType] = useState('odd'); // 'odd' (Sem 1,3,5 Result Sheet) | 'even' (Sem 2,4,6 Camp Report)
  const [appFiles, setAppFiles] = useState([]);
  const [resultFile, setResultFile] = useState(null);
  const [campFiles, setCampFiles] = useState([]);
  const [adesFiles, setAdesFiles] = useState([]);
  const [mergedData, setMergedData] = useState([]);
  const [mergedCols, setMergedCols] = useState([]);
  const [matchedFlags, setMatchedFlags] = useState([]);
  const [matchStats, setMatchStats] = useState(null);
  const [matchFilter, setMatchFilter] = useState('all'); // 'all' | 'matched' | 'unmatched'
  const [dragTarget, setDragTarget] = useState(null); // 'apps' | 'result' | 'camp' | 'ades' | null
  const [isProcessing, setIsProcessing] = useState(false);
  
  // Database Saved Datasets States
  const [savedDatasets, setSavedDatasets] = useState([]);
  const [loadingDb, setLoadingDb] = useState(false);
  const [showSaveModal, setShowSaveModal] = useState(false);
  const [saveName, setSaveName] = useState('');
  const [isSaving, setIsSaving] = useState(false);
  useEscapeKey(Boolean(showSaveModal) && !isSaving, () => setShowSaveModal(false));

  // Fetch saved datasets from configs table
  const fetchSavedDatasets = useCallback(async () => {
    if (!user) return;
    setLoadingDb(true);
    try {
      // Fetch only metadata and rowCount to prevent downloading massive data arrays on page load
      const { data, error } = await supabase
        .from('configs')
        .select('id, name, created_at, config_data->rowCount')
        .eq('config_data->>isDataset', 'true')
        .eq('user_id', user.id);
      if (error) throw error;
      setSavedDatasets(data || []);
    } catch (err) {
      console.error("Error fetching datasets:", err);
    } finally {
      setLoadingDb(false);
    }
  }, [user]);

  useEffect(() => {
    fetchSavedDatasets();
  }, [fetchSavedDatasets]);

  // Parse helper
  const parseFile = async (file) => {
    try {
      const { rows } = await readSpreadsheetFile(file);
      return rows;
    } catch (err) {
      throw new Error(`Failed to read ${file.name}: ${err.message}`, { cause: err });
    }
  };

  // ADES reports can contain 100k+ rows and banner headers; scan AoA directly without stack-unsafe array spreads
  const parseAdesFile = async (file) => {
    try {
      const buf = await file.arrayBuffer();
      const wb = readWorkbook(buf, { type: 'array' });
      const collected = [];
      for (const sheetName of wb.SheetNames || []) {
        const ws = wb.Sheets[sheetName];
        if (!ws) continue;
        const aoa = XLSX.utils.sheet_to_json(ws, { header: 1, defval: '', raw: true });
        const pairs = extractPrnSeatRowsFromAoa(aoa);
        for (let i = 0; i < pairs.length; i++) {
          collected.push(pairs[i]);
        }
      }
      if (collected.length > 0) return collected;
      return await parseFile(file);
    } catch (err) {
      throw new Error(`Failed to read ADES report ${file.name}: ${err.message}`, { cause: err });
    }
  };

  const filterValidSpreadsheets = (fileList) => {
    const files = Array.from(fileList || []);
    const valid = files.filter((f) => /\.(csv|xlsx|xls)$/i.test(f.name));
    if (files.length > 0 && valid.length === 0) {
      alert('Please drop valid spreadsheet files (.csv, .xlsx, .xls).');
    }
    return valid;
  };

  const handleAppFilesChange = (e) => {
    const selected = filterValidSpreadsheets(e.target.files);
    if (selected.length > 0) setAppFiles((prev) => [...prev, ...selected]);
    e.target.value = '';
  };

  const removeAppFile = (index) => {
    setAppFiles((prev) => prev.filter((_, i) => i !== index));
  };

  const handleCampFilesChange = (e) => {
    const selected = filterValidSpreadsheets(e.target.files);
    if (selected.length > 0) setCampFiles((prev) => [...prev, ...selected]);
    e.target.value = '';
  };

  const removeCampFile = (index) => {
    setCampFiles((prev) => prev.filter((_, i) => i !== index));
  };

  const handleAdesFilesChange = (e) => {
    const selected = filterValidSpreadsheets(e.target.files);
    if (selected.length > 0) setAdesFiles((prev) => [...prev, ...selected]);
    e.target.value = '';
  };

  const removeAdesFile = (index) => {
    setAdesFiles((prev) => prev.filter((_, i) => i !== index));
  };

  const getDropZoneProps = (targetId, onValidFiles, { multiple = true } = {}) => ({
    onDragEnter: (e) => {
      e.preventDefault();
      e.stopPropagation();
      setDragTarget(targetId);
    },
    onDragOver: (e) => {
      e.preventDefault();
      e.stopPropagation();
      if (dragTarget !== targetId) setDragTarget(targetId);
    },
    onDragLeave: (e) => {
      e.preventDefault();
      e.stopPropagation();
      if (!e.currentTarget.contains(e.relatedTarget)) {
        setDragTarget((prev) => (prev === targetId ? null : prev));
      }
    },
    onDrop: (e) => {
      e.preventDefault();
      e.stopPropagation();
      setDragTarget(null);
      const valid = filterValidSpreadsheets(e.dataTransfer?.files);
      if (valid.length > 0) {
        onValidFiles(multiple ? valid : [valid[0]]);
      }
    }
  });

  const handleValuationTypeChange = (mode) => {
    if (mode === valuationType) return;
    setValuationType(mode);
    setMergedData([]);
    setMergedCols([]);
    setMatchedFlags([]);
    setMatchStats(null);
    setMatchFilter('all');
  };

  const handleMerge = async () => {
    if (appFiles.length === 0) return alert('Upload at least one Application Report.');
    if (valuationType === 'odd' && !resultFile) {
      return alert('Upload the Result Excel Sheet for Odd Semester Valuation.');
    }
    if (valuationType === 'even' && campFiles.length === 0) {
      return alert('Upload at least one Camp Report for Even Semester Camp Valuation.');
    }

    setIsProcessing(true);
    try {
      let stackedApps = [];
      for (const file of appFiles) {
        const parsed = await parseFile(file);
        stackedApps = stackedApps.concat(parsed);
      }

      let targetRows = [];
      let adesRows = [];
      if (valuationType === 'odd') {
        targetRows = await parseFile(resultFile);
      } else {
        for (const file of campFiles) {
          const parsed = await parseFile(file);
          for (let i = 0; i < parsed.length; i++) targetRows.push(parsed[i]);
        }
        for (const file of adesFiles) {
          const parsed = await parseAdesFile(file);
          for (let i = 0; i < parsed.length; i++) adesRows.push(parsed[i]);
        }
      }

      let savedUserDetails = [];
      if (valuationType === 'even') {
        savedUserDetails = loadSavedUserDetails();
        if (savedUserDetails.length === 0) {
          const cloudRes = await fetchUserDetailsFromSupabase(supabase, user?.id);
          savedUserDetails = cloudRes.records || [];
        }
      }

      const { mergedData: merged, mergedCols: cols, matchedFlags: flags, stats } = mergeRevaluationDatasets({
        valuationType,
        appRows: stackedApps,
        targetRows,
        adesRows,
        userDetails: savedUserDetails
      });

      setMergedData(merged);
      setMergedCols(cols);
      setMatchedFlags(flags);
      setMatchStats(stats);
      setMatchFilter('all');
    } catch (err) {
      alert('Error processing files: ' + err.message);
    }
    setIsProcessing(false);
  };

  const filteredRows = useMemo(() => {
    if (matchFilter === 'all' || matchedFlags.length !== mergedData.length) return mergedData;
    return mergedData.filter((_, idx) => (matchFilter === 'matched' ? matchedFlags[idx] : !matchedFlags[idx]));
  }, [mergedData, matchedFlags, matchFilter]);

  const handleExportCsv = () => {
    if (filteredRows.length === 0) return;
    const header = mergedCols.map((c) => `"${String(c).replace(/"/g, '""')}"`).join(',');
    const csvRows = filteredRows.map((row) =>
      mergedCols.map((col) => `"${String(neutralizeFormulaCell(row[col])).replace(/"/g, '""')}"`).join(',')
    );
    const blob = new Blob(['\uFEFF' + header + '\n' + csvRows.join('\n')], {
      type: 'text/csv;charset=utf-8;'
    });
    const url = URL.createObjectURL(blob);
    const a = document.createElement('a');
    a.href = url;
    a.download =
      valuationType === 'even' ? 'Revaluation_Even_Sem_Camp_Summary.csv' : 'Revaluation_Odd_Sem_Summary.csv';
    a.click();
    URL.revokeObjectURL(url);
  };

  const handleExportExcel = () => {
    if (filteredRows.length === 0) return;
    const wb = XLSX.utils.book_new();
    const ws = XLSX.utils.json_to_sheet(filteredRows, { header: mergedCols });
    ws['!cols'] = mergedCols.map((c) => ({ wch: Math.max(String(c).length + 3, 14) }));
    forceTextColumns(ws, ['PRN number', 'PRN', 'PRNNo', 'PRN No', 'Register number', 'Register No', 'Register Number', 'Mobile', 'Faculty Index', 'College Code', 'TransactionID', 'Transaction ID']);
    XLSX.utils.book_append_sheet(
      wb,
      ws,
      valuationType === 'even' ? 'Even_Sem_Camp_Reval' : 'Odd_Sem_Result_Reval'
    );
    const filename =
      valuationType === 'even'
        ? `Revaluation_Even_Sem_Camp_Summary_${new Date().toISOString().slice(0, 10)}.xlsx`
        : `Revaluation_Odd_Sem_Summary_${new Date().toISOString().slice(0, 10)}.xlsx`;
    XLSX.writeFile(wb, filename);
  };

  const handleSendToStudio = () => {
    if (filteredRows.length === 0) return;
    navigate('/studio', {
      state: {
        activePage: 'template',
        dataset: { columns: mergedCols, rows: filteredRows },
        stats: { rows: filteredRows.length, cols: mergedCols.length }
      }
    });
  };

  const handleSaveToDatabase = async () => {
    if (!saveName.trim()) return alert("Please enter a name for the dataset.");
    if (!user) return alert("You must be logged in to save datasets.");

    setIsSaving(true);
    const payload = {
      isDataset: true,
      rowCount: mergedData.length,
      dataset: {
        columns: mergedCols,
        rows: mergedData
      },
      createdAt: new Date().toISOString()
    };

    const { error } = await supabase
      .from('configs')
      .insert([
        {
          name: saveName.trim(),
          config_data: payload,
          user_id: user.id
        }
      ]);

    setIsSaving(false);
    if (error) {
      alert("Error saving dataset: " + error.message);
    } else {
      alert("Dataset saved successfully!");
      setShowSaveModal(false);
      setSaveName('');
      fetchSavedDatasets(); // Update saved datasets list instantly
    }
  };

  const handleLoadSavedDataset = async (datasetInfo) => {
    if (!datasetInfo) return;
    setLoadingDb(true);
    try {
      // Fetch full dataset JSON on demand
      const { data, error } = await supabase
        .from('configs')
        .select('config_data')
        .eq('id', datasetInfo.id)
        .single();
        
      if (error) throw error;
      
      const configData = data?.config_data;
      const datasetObj = configData?.dataset;
      
      if (datasetObj) {
        setMergedCols(datasetObj.columns || []);
        setMergedData(datasetObj.rows || []);
        setMatchedFlags([]);
        setMatchStats(null);
        setMatchFilter('all');
        alert(`Loaded database dataset "${datasetInfo.name}" successfully! See preview below.`);
      } else {
        alert("Selected config is not a valid dataset.");
      }
    } catch (err) {
      alert("Error loading dataset: " + err.message);
    } finally {
      setLoadingDb(false);
    }
  };

  const handleDeleteSavedDataset = async (id) => {
    if (!(await confirmDialog({ title: 'Delete dataset?', message: "Are you sure you want to delete this dataset?", confirmLabel: 'Delete' }))) return;
    const { error } = await supabase.from('configs').delete().eq('id', id);
    if (error) {
      alert("Error deleting dataset: " + error.message);
    } else {
      fetchSavedDatasets();
    }
  };

  return (
    <div style={{ minHeight: '100vh', width: '100%', background: 'var(--bg)', color: 'var(--ink)' }}>
      <ToolTopBar
        title="Revaluation Process"
        subtitle={
          valuationType === 'odd'
            ? 'Odd Semester Valuation (Sem 1, 3, 5): Match Application Reports against Result Excel Sheet using PRN & Course Code.'
            : 'Even Semester Camp Valuation (Sem 2, 4, 6): Match Application Reports against Centralized Valuation Camp Report(s).'
        }
        icon={TableProperties}
        maxWidth="1400px"
      />
      <div className="og-page-wrap" style={{ maxWidth: '1400px' }}>

      {/* Valuation Type Selector */}
      <div
        style={{
          display: 'grid',
          gridTemplateColumns: 'repeat(auto-fit, minmax(280px, 1fr))',
          gap: '14px',
          marginBottom: '24px'
        }}
      >
        <button
          type="button"
          onClick={() => handleValuationTypeChange('odd')}
          style={{
            textAlign: 'left',
            padding: '16px 20px',
            borderRadius: '10px',
            cursor: 'pointer',
            border: valuationType === 'odd' ? '2px solid var(--accent)' : '1px solid var(--line)',
            background: valuationType === 'odd' ? 'var(--accent-soft)' : 'var(--panel)',
            color: 'var(--ink)',
            transition: 'all 0.15s ease'
          }}
        >
          <div style={{ display: 'flex', justifyContent: 'space-between', alignItems: 'center', marginBottom: '4px' }}>
            <strong style={{ fontSize: '14.5px', color: valuationType === 'odd' ? 'var(--accent)' : 'var(--ink)' }}>
              1. Odd Semester Valuation (Sem 1, 3, 5)
            </strong>
            {valuationType === 'odd' && (
              <span style={{ fontSize: '11px', fontWeight: 700, padding: '2px 8px', borderRadius: '999px', background: 'var(--accent)', color: '#fff' }}>
                ACTIVE
              </span>
            )}
          </div>
          <div style={{ fontSize: '12px', color: 'var(--muted)' }}>
            Compare multiple Application Reports directly with a single Result Excel Sheet (TH &amp; ESE).
          </div>
        </button>

        <button
          type="button"
          onClick={() => handleValuationTypeChange('even')}
          style={{
            textAlign: 'left',
            padding: '16px 20px',
            borderRadius: '10px',
            cursor: 'pointer',
            border: valuationType === 'even' ? '2px solid var(--accent)' : '1px solid var(--line)',
            background: valuationType === 'even' ? 'var(--accent-soft)' : 'var(--panel)',
            color: 'var(--ink)',
            transition: 'all 0.15s ease'
          }}
        >
          <div style={{ display: 'flex', justifyContent: 'space-between', alignItems: 'center', marginBottom: '4px' }}>
            <strong style={{ fontSize: '14.5px', color: valuationType === 'even' ? 'var(--accent)' : 'var(--ink)' }}>
              2. Even Semester Camp Valuation (Sem 2, 4, 6)
            </strong>
            {valuationType === 'even' && (
              <span style={{ fontSize: '11px', fontWeight: 700, padding: '2px 8px', borderRadius: '999px', background: 'var(--accent)', color: '#fff' }}>
                ACTIVE
              </span>
            )}
          </div>
          <div style={{ fontSize: '12px', color: 'var(--muted)' }}>
            Match multiple Application Reports against uploaded Camp Report(s) for Even Semester camp valuation.
          </div>
        </button>
      </div>

      <div style={{ display: 'grid', gridTemplateColumns: 'repeat(auto-fit, minmax(350px, 1fr))', gap: '24px', marginBottom: '32px' }}>
        {/* Application Reports Box (Multi-upload + Drag & Drop) */}
        <div
          {...getDropZoneProps('apps', (files) => setAppFiles((prev) => [...prev, ...files]), { multiple: true })}
          style={{
            border: dragTarget === 'apps' ? '2px dashed var(--accent)' : '1px dashed var(--line)',
            padding: '24px',
            borderRadius: '8px',
            background: dragTarget === 'apps' ? 'var(--accent-soft)' : 'var(--panel)',
            display: 'flex',
            flexDirection: 'column',
            gap: '12px',
            transition: 'all 0.15s ease'
          }}
        >
          <div style={{ display: 'flex', justifyContent: 'space-between', alignItems: 'center', gap: '8px' }}>
            <strong style={{ display: 'block' }}>Application Reports (Upload multiple)</strong>
            <button
              type="button"
              onClick={() => downloadGuidedExcelTemplate(applicationTemplate(valuationType))}
              title="Download guided Application Reports template with 3 sample rows and Instructions_Guide"
              style={{ padding: '4px 9px', fontSize: '11.5px', fontWeight: 600, borderRadius: '5px', border: '1px solid var(--line)', background: 'var(--bg)', color: 'var(--ink)', cursor: 'pointer', whiteSpace: 'nowrap' }}
            >
              📄 Template (.xlsx)
            </button>
          </div>
          <span style={{ fontSize: '12px', color: 'var(--muted)' }}>
            {dragTarget === 'apps' ? 'Drop Application Report file(s) here...' : 'Drag & drop .xlsx, .xls, or .csv files here, or click to select'}
          </span>
          <input 
            type="file" 
            multiple 
            accept=".csv, .xlsx, .xls" 
            onChange={handleAppFilesChange}
            id="multi-app-upload"
            style={{ display: 'none' }}
          />
          <label 
            htmlFor="multi-app-upload" 
            style={{ 
              display: 'inline-block', 
              padding: '12px 20px', 
              background: 'var(--accent-soft)', 
              color: 'var(--accent)', 
              borderRadius: '6px', 
              cursor: 'pointer', 
              textAlign: 'center', 
              fontWeight: '600',
              border: '1px solid var(--accent)'
            }}
          >
            Select or Drop Files
          </label>
          {appFiles.length > 0 && (
            <div style={{ marginTop: '12px', display: 'flex', flexDirection: 'column', gap: '6px', maxHeight: '180px', overflowY: 'auto' }}>
              {appFiles.map((file, idx) => (
                <div key={idx} style={{ display: 'flex', justifyContent: 'space-between', alignItems: 'center', background: 'var(--bg)', padding: '6px 12px', borderRadius: '4px', border: '1px solid var(--line)', fontSize: '13px' }}>
                  <span style={{ textOverflow: 'ellipsis', overflow: 'hidden', whiteSpace: 'nowrap', maxWidth: '80%' }}>📄 {file.name}</span>
                  <button 
                    onClick={() => removeAppFile(idx)} 
                    style={{ background: 'transparent', color: 'var(--danger)', border: 'none', padding: '0 4px', fontSize: '16px', cursor: 'pointer' }}
                  >
                    ×
                  </button>
                </div>
              ))}
            </div>
          )}
        </div>

        {/* Target Sheet Box: Result Sheet (Odd Sem) OR Camp Report(s) (Even Sem) */}
        {valuationType === 'odd' ? (
          <div
            {...getDropZoneProps('result', ([file]) => setResultFile(file), { multiple: false })}
            style={{
              border: dragTarget === 'result' ? '2px dashed var(--accent)' : '1px dashed var(--line)',
              padding: '24px',
              borderRadius: '8px',
              background: dragTarget === 'result' ? 'var(--accent-soft)' : 'var(--panel)',
              display: 'flex',
              flexDirection: 'column',
              gap: '12px',
              justifyContent: 'center',
              transition: 'all 0.15s ease'
            }}
          >
            <div style={{ display: 'flex', justifyContent: 'space-between', alignItems: 'center', gap: '8px' }}>
              <strong style={{ display: 'block' }}>Result Excel Sheet (Single file)</strong>
              <button
                type="button"
                onClick={() => downloadGuidedExcelTemplate(EXCEL_IMPORT_TEMPLATES.revalOddResult)}
                title="Download guided Odd Sem Result Sheet template with 3 sample rows and Instructions_Guide"
                style={{ padding: '4px 9px', fontSize: '11.5px', fontWeight: 600, borderRadius: '5px', border: '1px solid var(--line)', background: 'var(--bg)', color: 'var(--ink)', cursor: 'pointer', whiteSpace: 'nowrap' }}
              >
                📄 Template (.xlsx)
              </button>
            </div>
            <span style={{ fontSize: '12px', color: 'var(--muted)' }}>
              {dragTarget === 'result'
                ? 'Drop Result Sheet file here...'
                : 'Odd Semester (1, 3, 5) — Drag & drop or select file for PRN + Course Code (TH & ESE)'}
            </span>
            {resultFile ? (
              <div style={{ display: 'flex', justifyContent: 'space-between', alignItems: 'center', background: 'var(--bg)', padding: '12px', borderRadius: '4px', border: '1px solid var(--line)' }}>
                <span style={{ fontWeight: 600, color: 'var(--accent)' }}>✅ {resultFile.name}</span>
                <button
                  onClick={() => setResultFile(null)}
                  style={{ background: 'transparent', color: 'var(--danger)', border: 'none', padding: '0 4px', fontSize: '16px', cursor: 'pointer' }}
                >
                  ×
                </button>
              </div>
            ) : (
              <>
                <input
                  type="file"
                  accept=".csv, .xlsx, .xls"
                  onChange={(e) => {
                    const valid = filterValidSpreadsheets(e.target.files);
                    if (valid[0]) setResultFile(valid[0]);
                    e.target.value = '';
                  }}
                  id="result-upload"
                  style={{ display: 'none' }}
                />
                <label
                  htmlFor="result-upload"
                  style={{
                    display: 'inline-block',
                    padding: '12px 20px',
                    background: 'var(--accent-soft)',
                    color: 'var(--accent)',
                    borderRadius: '6px',
                    cursor: 'pointer',
                    textAlign: 'center',
                    fontWeight: '600',
                    border: '1px solid var(--accent)'
                  }}
                >
                  Select or Drop Result Sheet
                </label>
              </>
            )}
          </div>
        ) : (
          <div
            {...getDropZoneProps('camp', (files) => setCampFiles((prev) => [...prev, ...files]), { multiple: true })}
            style={{
              border: dragTarget === 'camp' ? '2px dashed var(--accent)' : '1px dashed var(--accent)',
              padding: '24px',
              borderRadius: '8px',
              background: dragTarget === 'camp' ? 'var(--accent-soft)' : 'var(--panel)',
              display: 'flex',
              flexDirection: 'column',
              gap: '12px',
              transition: 'all 0.15s ease'
            }}
          >
            <div style={{ display: 'flex', justifyContent: 'space-between', alignItems: 'center', gap: '8px' }}>
              <strong style={{ display: 'block' }}>Camp Report (Even Sem 2, 4, 6 Valuation)</strong>
              <button
                type="button"
                onClick={() => downloadGuidedExcelTemplate(EXCEL_IMPORT_TEMPLATES.revalEvenCamp)}
                title="Download guided Even Sem Camp Report template with 3 sample rows and Instructions_Guide"
                style={{ padding: '4px 9px', fontSize: '11.5px', fontWeight: 600, borderRadius: '5px', border: '1px solid var(--line)', background: 'var(--bg)', color: 'var(--ink)', cursor: 'pointer', whiteSpace: 'nowrap' }}
              >
                📄 Template (.xlsx)
              </button>
            </div>
            <span style={{ fontSize: '12px', color: 'var(--muted)' }}>
              {dragTarget === 'camp'
                ? 'Drop Camp Report file(s) here...'
                : <>Drag &amp; drop or select Camp Report file(s) (.xlsx, .xls, .csv). When a Match_Status column is present, strictly uses <strong>Exact Match</strong> rows.</>}
            </span>
            <input
              type="file"
              multiple
              accept=".csv, .xlsx, .xls"
              onChange={handleCampFilesChange}
              id="camp-upload"
              style={{ display: 'none' }}
            />
            <label
              htmlFor="camp-upload"
              style={{
                display: 'inline-block',
                padding: '12px 20px',
                background: 'var(--accent-soft)',
                color: 'var(--accent)',
                borderRadius: '6px',
                cursor: 'pointer',
                textAlign: 'center',
                fontWeight: '600',
                border: '1px solid var(--accent)'
              }}
            >
              Select or Drop Camp Report(s)
            </label>
            {campFiles.length > 0 && (
              <div style={{ marginTop: '12px', display: 'flex', flexDirection: 'column', gap: '6px', maxHeight: '180px', overflowY: 'auto' }}>
                {campFiles.map((file, idx) => (
                  <div key={idx} style={{ display: 'flex', justifyContent: 'space-between', alignItems: 'center', background: 'var(--bg)', padding: '6px 12px', borderRadius: '4px', border: '1px solid var(--line)', fontSize: '13px' }}>
                    <span style={{ textOverflow: 'ellipsis', overflow: 'hidden', whiteSpace: 'nowrap', maxWidth: '80%' }}>🏕️ {file.name}</span>
                    <button
                      onClick={() => removeCampFile(idx)}
                      style={{ background: 'transparent', color: 'var(--danger)', border: 'none', padding: '0 4px', fontSize: '16px', cursor: 'pointer' }}
                    >
                      ×
                    </button>
                  </div>
                ))}
              </div>
            )}
          </div>
        )}

        {/* Optional ADES Report Box for Even Semester (extracts Seat Number -> Register number next to PRN) */}
        {valuationType === 'even' && (
          <div
            {...getDropZoneProps('ades', (files) => setAdesFiles((prev) => [...prev, ...files]), { multiple: true })}
            style={{
              border: dragTarget === 'ades' ? '2px dashed var(--accent)' : '1px dashed var(--line)',
              padding: '24px',
              borderRadius: '8px',
              background: dragTarget === 'ades' ? 'var(--accent-soft)' : 'var(--panel)',
              display: 'flex',
              flexDirection: 'column',
              gap: '12px',
              transition: 'all 0.15s ease'
            }}
          >
            <div style={{ display: 'flex', justifyContent: 'space-between', alignItems: 'center', gap: '8px' }}>
              <strong style={{ display: 'block' }}>ADES Report (Optional — Extract Register Number)</strong>
              <button
                type="button"
                onClick={() => downloadGuidedExcelTemplate(EXCEL_IMPORT_TEMPLATES.revalAdesMap)}
                title="Download guided ADES Register Number mapping template with 3 sample rows and Instructions_Guide"
                style={{ padding: '4px 9px', fontSize: '11.5px', fontWeight: 600, borderRadius: '5px', border: '1px solid var(--line)', background: 'var(--bg)', color: 'var(--ink)', cursor: 'pointer', whiteSpace: 'nowrap' }}
              >
                📄 Template (.xlsx)
              </button>
            </div>
            <span style={{ fontSize: '12px', color: 'var(--muted)' }}>
              {dragTarget === 'ades'
                ? 'Drop ADES Report file(s) here...'
                : <>Drag &amp; drop or select ADES report(s) (.xlsx, .xls, .csv) to look up Seat Number against PRN and add a <strong>Register number</strong> column next to PRN Number.</>}
            </span>
            <input
              type="file"
              multiple
              accept=".csv, .xlsx, .xls"
              onChange={handleAdesFilesChange}
              id="ades-upload"
              style={{ display: 'none' }}
            />
            <label
              htmlFor="ades-upload"
              style={{
                display: 'inline-block',
                padding: '12px 20px',
                background: 'var(--accent-soft)',
                color: 'var(--accent)',
                borderRadius: '6px',
                cursor: 'pointer',
                textAlign: 'center',
                fontWeight: '600',
                border: '1px solid var(--accent)'
              }}
            >
              Select or Drop ADES Report(s)
            </label>
            {adesFiles.length > 0 && (
              <div style={{ marginTop: '12px', display: 'flex', flexDirection: 'column', gap: '6px', maxHeight: '180px', overflowY: 'auto' }}>
                {adesFiles.map((file, idx) => (
                  <div key={idx} style={{ display: 'flex', justifyContent: 'space-between', alignItems: 'center', background: 'var(--bg)', padding: '6px 12px', borderRadius: '4px', border: '1px solid var(--line)', fontSize: '13px' }}>
                    <span style={{ textOverflow: 'ellipsis', overflow: 'hidden', whiteSpace: 'nowrap', maxWidth: '80%' }}>🎓 {file.name}</span>
                    <button
                      onClick={() => removeAdesFile(idx)}
                      style={{ background: 'transparent', color: 'var(--danger)', border: 'none', padding: '0 4px', fontSize: '16px', cursor: 'pointer' }}
                    >
                      ×
                    </button>
                  </div>
                ))}
              </div>
            )}
          </div>
        )}

        {/* Database Saved Datasets */}
        <div style={{ border: '1px solid var(--line)', padding: '24px', borderRadius: '8px', background: 'var(--panel)', display: 'flex', flexDirection: 'column', gap: '12px' }}>
          <strong style={{ display: 'block' }}>Saved Tables in Database</strong>
          {loadingDb ? (
            <div style={{ fontSize: '13px', color: 'var(--muted)' }}>Loading saved tables...</div>
          ) : savedDatasets.length === 0 ? (
            <div style={{ fontSize: '13px', color: 'var(--muted)', background: 'var(--bg)', padding: '12px', borderRadius: '6px', textAlign: 'center' }}>No saved tables found.</div>
          ) : (
            <div style={{ display: 'flex', flexDirection: 'column', gap: '8px', maxHeight: '180px', overflowY: 'auto' }}>
              {savedDatasets.map(d => {
                const rowCount = d.rowCount !== undefined ? d.rowCount : (d.config_data?.rowCount !== undefined ? d.config_data.rowCount : (d.config_data?.dataset?.rows?.length || 0));
                return (
                  <div key={d.id} style={{ display: 'flex', justifyContent: 'space-between', alignItems: 'center', background: 'var(--bg)', padding: '8px 12px', borderRadius: '6px', border: '1px solid var(--line)', fontSize: '12px' }}>
                    <div style={{ textOverflow: 'ellipsis', overflow: 'hidden', whiteSpace: 'nowrap', maxWidth: '60%' }}>
                      <span style={{ fontWeight: 600, display: 'block' }}>💾 {d.name}</span>
                      <span style={{ color: 'var(--muted)', fontSize: '11px' }}>{rowCount} rows</span>
                    </div>
                    <div style={{ display: 'flex', gap: '6px' }}>
                      <button onClick={() => handleLoadSavedDataset(d)} className="secondary" style={{ padding: '4px 8px', fontSize: '11px', borderColor: 'var(--accent)', color: 'var(--accent)' }}>Load</button>
                      <button onClick={() => handleDeleteSavedDataset(d.id)} className="danger" style={{ padding: '4px 8px', fontSize: '11px' }}>Delete</button>
                    </div>
                  </div>
                );
              })}
            </div>
          )}
        </div>
      </div>

      <button onClick={handleMerge} disabled={isProcessing} style={{ width: '100%', marginBottom: '32px', padding: '16px', fontSize: '16px' }}>
        {isProcessing
          ? 'Merging Data...'
          : valuationType === 'even'
          ? 'Combine Application & Camp Reports'
          : 'Combine Application & Result Sheet'}
      </button>

      {mergedData.length > 0 && (
        <div className="card">
          {matchStats && (
            <div style={{ display: 'flex', flexWrap: 'wrap', gap: '10px', alignItems: 'center', marginBottom: '14px', padding: '10px 14px', borderRadius: '8px', background: 'var(--bg)', border: '1px solid var(--line)', fontSize: '12.5px' }}>
              <span style={{ fontWeight: 700, color: 'var(--accent)' }}>
                {matchStats.valuationType === 'even' ? '🏕️ Even Sem Camp Valuation' : '📄 Odd Sem Result Valuation'}
              </span>
              <span style={{ color: 'var(--muted)' }}>|</span>
              <span>Match Key: <strong>{matchStats.matchMode}</strong></span>
              <span style={{ color: 'var(--muted)' }}>|</span>
              <span>Paid Apps: <strong>{matchStats.paidAppRows}</strong> / {matchStats.totalAppRows}</span>
              <span style={{ color: 'var(--muted)' }}>|</span>
              <span style={{ color: '#059669', fontWeight: 600 }}>Matched: {matchStats.matchedCount}</span>
              <span style={{ color: matchStats.unmatchedCount > 0 ? '#d97706' : 'var(--muted)', fontWeight: 600 }}>Unmatched: {matchStats.unmatchedCount}</span>
              {matchStats.hasExactMatchFilter && (
                <>
                  <span style={{ color: 'var(--muted)' }}>|</span>
                  <span style={{ color: 'var(--accent)', fontWeight: 600 }}>
                    Exact Match Camp Rows: {matchStats.targetRowsCount} / {matchStats.totalRawCampRows}
                  </span>
                </>
              )}
              {matchStats.hasAdesReport && (
                <>
                  <span style={{ color: 'var(--muted)' }}>|</span>
                  <span style={{ color: '#0284c7', fontWeight: 600 }}>
                    ADES Register Mapped: {matchStats.adesMappedCount} / {matchStats.paidAppRows}
                  </span>
                </>
              )}
              {matchStats.hasCampFacultyCol && (
                <>
                  <span style={{ color: 'var(--muted)' }}>|</span>
                  <span style={{ color: '#7c3aed', fontWeight: 600 }}>
                    B_Faculty Details Matched: {matchStats.facultyMatchedCount} / {matchStats.matchedCount}
                  </span>
                </>
              )}
            </div>
          )}

          <div style={{ display: 'flex', justifyContent: 'space-between', alignItems: 'center', flexWrap: 'wrap', gap: '12px', marginBottom: '16px' }}>
            <div style={{ display: 'flex', alignItems: 'center', gap: '12px', flexWrap: 'wrap' }}>
              <h3 style={{ margin: 0 }}>Merged Result - {filteredRows.length} Rows</h3>
              {matchedFlags.length === mergedData.length && matchStats && (
                <div style={{ display: 'flex', gap: '6px' }}>
                  <button
                    type="button"
                    onClick={() => setMatchFilter('all')}
                    className={matchFilter === 'all' ? '' : 'secondary'}
                    style={{ padding: '4px 10px', fontSize: '11.5px' }}
                  >
                    All Paid ({mergedData.length})
                  </button>
                  <button
                    type="button"
                    onClick={() => setMatchFilter('matched')}
                    className={matchFilter === 'matched' ? '' : 'secondary'}
                    style={{ padding: '4px 10px', fontSize: '11.5px' }}
                  >
                    Matched ({matchStats.matchedCount})
                  </button>
                  <button
                    type="button"
                    onClick={() => setMatchFilter('unmatched')}
                    className={matchFilter === 'unmatched' ? '' : 'secondary'}
                    style={{ padding: '4px 10px', fontSize: '11.5px' }}
                  >
                    Unmatched ({matchStats.unmatchedCount})
                  </button>
                </div>
              )}
            </div>
            <div style={{ display: 'flex', gap: '10px', flexWrap: 'wrap' }}>
              <button onClick={handleExportCsv} className="secondary" style={{ borderColor: 'var(--accent)', color: 'var(--accent)' }}>⬇️ Export CSV</button>
              <button onClick={handleExportExcel} className="secondary" style={{ borderColor: 'var(--accent)', color: 'var(--accent)' }}>📊 Export Excel</button>
              <button onClick={() => setShowSaveModal(true)} className="secondary" style={{ borderColor: 'var(--accent)', color: 'var(--accent)' }}>💾 Save to Database</button>
              <button onClick={handleSendToStudio}>🎨 Send to Template Creator</button>
            </div>
          </div>

          <div style={{ overflowX: 'auto', maxHeight: '400px' }}>
            <table className="data-table" style={{ width: '100%', borderCollapse: 'collapse', fontSize: '12px' }}>
              <thead>
                <tr>
                  {mergedCols.map((c) => <th key={c} style={{ padding: '8px', textAlign: 'left', borderBottom: '1px solid var(--line)', background: '#f3f6f5', position: 'sticky', top: 0 }}>{c}</th>)}
                </tr>
              </thead>
              <tbody>
                {filteredRows.slice(0, 50).map((row, idx) => (
                  <tr key={idx}>
                    {mergedCols.map((c) => <td key={c} style={{ padding: '8px', borderBottom: '1px solid var(--line)' }}>{row[c]}</td>)}
                  </tr>
                ))}
              </tbody>
            </table>
          </div>
        </div>
      )}

      {/* Save Modal */}
      {showSaveModal && (
        <div style={{
          position: 'fixed',
          top: 0,
          left: 0,
          right: 0,
          bottom: 0,
          background: 'rgba(0,0,0,0.5)',
          display: 'flex',
          justifyContent: 'center',
          alignItems: 'center',
          zIndex: 1000,
          backdropFilter: 'blur(4px)'
        }}>
          <div className="card" style={{ width: '400px', background: 'var(--panel)', padding: '24px', borderRadius: '12px', border: '1px solid var(--line)' }}>
            <h3 style={{ marginTop: 0 }}>Save Combined Dataset</h3>
            <div className="form-group" style={{ marginBottom: '20px' }}>
              <label>Dataset Name</label>
              <input 
                type="text" 
                placeholder="e.g. Revaluation June 2026" 
                value={saveName} 
                onChange={e => setSaveName(e.target.value)} 
                style={{ width: '100%', marginTop: '4px' }}
              />
            </div>
            <div style={{ display: 'flex', justifyContent: 'flex-end', gap: '12px' }}>
              <button className="secondary" onClick={() => setShowSaveModal(false)} disabled={isSaving}>Cancel</button>
              <button onClick={handleSaveToDatabase} disabled={isSaving}>
                {isSaving ? "Saving..." : "Save"}
              </button>
            </div>
          </div>
        </div>
      )}
      </div>
    </div>
  );
};

export default RevaluationPage;
