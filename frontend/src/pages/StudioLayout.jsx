import { useState, useEffect, useRef, useCallback } from 'react';
import { Link, useLocation } from 'react-router-dom';
import {
  ArrowLeft,
  LayoutTemplate,
  FolderOpen,
  UploadCloud,
  FileSpreadsheet
} from 'lucide-react';
import HeaderControls from '../components/HeaderControls';
import { toast } from '../components/ui/feedback';
import TemplatePage from './TemplatePage';
import LibraryPage from './LibraryPage';
import {
  parseWorkbookForStudio,
  extractDatasetFromSheet,
  combineSheetsDatasets,
  migrateLegacyTemplate,
  migrateLegacyPipelineConfig
} from '../utils/reportStudioEngine';

const mapInitialView = (activePage) => (activePage === 'library' ? 'library' : 'designer');

// Lazy copy-on-write snapshot helper — avoids cloning 41k+ row objects on upload.
const snapshotDatasetRef = (ds) => ({
  columns: [...(ds.columns || [])],
  rows: ds.rows || [],
  fileName: ds.fileName || ''
});

const StudioLayout = () => {
  const location = useLocation();
  const topFileInputRef = useRef(null);
  const appendFileInputRef = useRef(null);

  const [activeView, setActiveView] = useState(() => mapInitialView(location.state?.activePage));
  const [dataset, setDataset] = useState(() => {
    const incoming = location.state?.dataset;
    if (incoming && Array.isArray(incoming.rows) && incoming.rows.length > 0) {
      return {
        columns: incoming.columns || [],
        rows: incoming.rows,
        fileName: incoming.fileName || 'Imported_Dataset.xlsx'
      };
    }
    return { columns: [], rows: [], fileName: '' };
  });
  const [originalDataset, setOriginalDataset] = useState(null);
  const [lookupDataset, setLookupDataset] = useState({ fileName: '', columns: [], rows: [] });
  const [editCount, setEditCount] = useState(0);
  const [workbookMeta, setWorkbookMeta] = useState(null);
  const [loadedTemplate, setLoadedTemplate] = useState(null);
  const [isUploading, setIsUploading] = useState(false);

  // Respect route navigation updates (e.g. from RevaluationPage -> /studio)
  useEffect(() => {
    if (location.state?.activePage) {
      setActiveView(mapInitialView(location.state.activePage));
    }
    if (location.state?.dataset && Array.isArray(location.state.dataset.rows) && location.state.dataset.rows.length > 0) {
      const nextDs = {
        columns: location.state.dataset.columns || [],
        rows: location.state.dataset.rows,
        fileName: location.state.dataset.fileName || 'Imported_Dataset.xlsx'
      };
      setDataset(nextDs);
      setOriginalDataset(snapshotDatasetRef(nextDs));
      setEditCount(0);
      setWorkbookMeta(null);
    }
  }, [location.state]);

  const handleLoadWorkbookFile = useCallback(async (file) => {
    if (!file) return;
    setIsUploading(true);
    try {
      const parsed = await parseWorkbookForStudio(file, file.name);
      const firstSheet = parsed.sheets[0];
      const extracted = extractDatasetFromSheet(firstSheet, firstSheet.detectedHeaderRow);
      const nextDs = {
        columns: extracted.columns,
        rows: extracted.rows,
        fileName: parsed.fileName
      };
      setWorkbookMeta({
        fileName: parsed.fileName,
        sheets: parsed.sheets,
        activeSheetName: firstSheet.name,
        headerRowIndex: firstSheet.detectedHeaderRow
      });
      setDataset(nextDs);
      setOriginalDataset(snapshotDatasetRef(nextDs));
      setEditCount(0);
      setActiveView('designer');
      toast.success(`Loaded "${file.name}" (${extracted.rows.toLocaleString()} rows, ${extracted.columns.length} cols${parsed.sheets.length > 1 ? `, ${parsed.sheets.length} sheets` : ''}).`);
    } catch (err) {
      toast.error(`Could not read spreadsheet: ${err.message}`);
    } finally {
      setIsUploading(false);
    }
  }, []);

  const handleAppendWorkbookFiles = useCallback(async (fileList) => {
    const files = Array.from(fileList || []).filter(Boolean);
    if (files.length === 0) return;
    setIsUploading(true);
    try {
      const baseCols = [...dataset.columns];
      const colSet = new Set(baseCols);
      const sourceTagCol = '_Source File';
      if (!colSet.has(sourceTagCol) && dataset.rows.length > 0) {
        colSet.add(sourceTagCol);
        baseCols.push(sourceTagCol);
      }

      const existingRows = dataset.rows.map((r) => (
        r[sourceTagCol] !== undefined ? r : { ...r, [sourceTagCol]: dataset.fileName || 'Initial_File' }
      ));

      let addedCount = 0;
      const appendedNames = [];
      const newRows = [];

      for (const f of files) {
        const parsed = await parseWorkbookForStudio(f, f.name);
        for (const sheet of parsed.sheets) {
          const extracted = extractDatasetFromSheet(sheet, sheet.detectedHeaderRow);
          extracted.columns.forEach((c) => {
            if (!colSet.has(c)) {
              colSet.add(c);
              baseCols.push(c);
            }
          });
          if (!colSet.has(sourceTagCol)) {
            colSet.add(sourceTagCol);
            baseCols.push(sourceTagCol);
          }
          extracted.rows.forEach((r) => {
            newRows.push({ ...r, [sourceTagCol]: f.name });
          });
          addedCount += extracted.rows.length;
        }
        appendedNames.push(f.name);
      }

      const combinedRows = [...existingRows, ...newRows];
      const nextDs = {
        columns: baseCols,
        rows: combinedRows,
        fileName: dataset.rows.length > 0
          ? `${dataset.fileName} + ${appendedNames.length} file(s)`
          : appendedNames.join(', ')
      };
      setDataset(nextDs);
      setOriginalDataset(snapshotDatasetRef(nextDs));
      setWorkbookMeta(null);
      setEditCount(0);
      setActiveView('designer');
      toast.success(`Appended ${addedCount.toLocaleString()} rows from ${appendedNames.length} file(s). Total: ${combinedRows.length.toLocaleString()} rows.`);
    } catch (err) {
      toast.error(`Append failed: ${err.message}`);
    } finally {
      setIsUploading(false);
    }
  }, [dataset.columns, dataset.rows, dataset.fileName]);

  const handleLoadLookupFile = useCallback(async (file) => {
    if (!file) return;
    try {
      const parsed = await parseWorkbookForStudio(file, file.name);
      const firstSheet = parsed.sheets[0];
      const extracted = extractDatasetFromSheet(firstSheet, firstSheet.detectedHeaderRow);
      setLookupDataset({
        fileName: parsed.fileName,
        columns: extracted.columns,
        rows: extracted.rows
      });
      toast.success(`Loaded lookup master "${file.name}" (${extracted.rows.toLocaleString()} rows).`);
    } catch (err) {
      toast.error(`Could not read lookup master: ${err.message}`);
    }
  }, []);

  const handleSelectSheet = useCallback((sheetName) => {
    if (!workbookMeta?.sheets?.length) return;
    if (sheetName === '__ALL__') {
      const combined = combineSheetsDatasets(workbookMeta.sheets, null);
      const nextDs = {
        columns: combined.columns,
        rows: combined.rows,
        fileName: `${workbookMeta.fileName} (All Sheets)`
      };
      setWorkbookMeta((prev) => ({ ...prev, activeSheetName: '__ALL__', headerRowIndex: 0 }));
      setDataset(nextDs);
      setOriginalDataset(snapshotDatasetRef(nextDs));
      setEditCount(0);
      toast.info(`Combined ${workbookMeta.sheets.length} sheets (${combined.rows.toLocaleString()} rows).`);
      return;
    }
    const target = workbookMeta.sheets.find((s) => s.name === sheetName);
    if (!target) return;
    const extracted = extractDatasetFromSheet(target, target.detectedHeaderRow);
    const nextDs = {
      columns: extracted.columns,
      rows: extracted.rows,
      fileName: workbookMeta.fileName
    };
    setWorkbookMeta((prev) => ({
      ...prev,
      activeSheetName: target.name,
      headerRowIndex: target.detectedHeaderRow
    }));
    setDataset(nextDs);
    setOriginalDataset(snapshotDatasetRef(nextDs));
    setEditCount(0);
  }, [workbookMeta]);

  const handleChangeHeaderRow = useCallback((newIndex) => {
    if (!workbookMeta?.sheets?.length) return;
    const safeIdx = Math.max(0, Number(newIndex) || 0);
    if (workbookMeta.activeSheetName === '__ALL__') {
      const combined = combineSheetsDatasets(workbookMeta.sheets, safeIdx);
      const nextDs = {
        columns: combined.columns,
        rows: combined.rows,
        fileName: `${workbookMeta.fileName} (All Sheets)`
      };
      setWorkbookMeta((prev) => ({ ...prev, headerRowIndex: safeIdx }));
      setDataset(nextDs);
      setOriginalDataset(snapshotDatasetRef(nextDs));
      setEditCount(0);
      return;
    }
    const target = workbookMeta.sheets.find((s) => s.name === workbookMeta.activeSheetName);
    if (!target) return;
    const extracted = extractDatasetFromSheet(target, safeIdx);
    const nextDs = {
      columns: extracted.columns,
      rows: extracted.rows,
      fileName: workbookMeta.fileName
    };
    setWorkbookMeta((prev) => ({ ...prev, headerRowIndex: safeIdx }));
    setDataset(nextDs);
    setOriginalDataset(snapshotDatasetRef(nextDs));
    setEditCount(0);
  }, [workbookMeta]);

  const handleClearDataset = useCallback(() => {
    setWorkbookMeta(null);
    setDataset({ columns: [], rows: [], fileName: '' });
    setOriginalDataset(null);
    setEditCount(0);
  }, []);

  const handleSetManualDataset = useCallback((nextDataset) => {
    setWorkbookMeta(null);
    setDataset(nextDataset);
    setOriginalDataset(snapshotDatasetRef(nextDataset));
    setEditCount(0);
  }, []);

  const handleMutateDatasetRows = useCallback((nextRows, { columns = null, deltaEdits = 1 } = {}) => {
    setDataset((prev) => {
      const nextCols = columns || prev.columns;
      return {
        ...prev,
        columns: nextCols,
        rows: nextRows
      };
    });
    setOriginalDataset((orig) => orig || snapshotDatasetRef({ columns: columns || dataset.columns, rows: dataset.rows, fileName: dataset.fileName || 'Edited_Data.xlsx' }));
    setEditCount((c) => Math.max(0, c + deltaEdits));
  }, [dataset.columns, dataset.rows, dataset.fileName]);

  const handleRevertDataset = useCallback(() => {
    if (!originalDataset) return;
    setDataset({
      columns: [...originalDataset.columns],
      rows: originalDataset.rows,
      fileName: originalDataset.fileName
    });
    setEditCount(0);
    toast.info('Reverted data to original uploaded spreadsheet.');
  }, [originalDataset]);

  const handleLoadTemplateFromLibrary = useCallback((tpl, meta = {}) => {
    const config = migrateLegacyTemplate(tpl);
    setLoadedTemplate({
      _loadId: Date.now(),
      id: tpl?.id || null,
      name: tpl?.name || 'Custom Report',
      description: tpl?.description || tpl?.layout_data?.description || '',
      category: tpl?.category || tpl?.layout_data?.category || 'General',
      storage: tpl?.storage || meta.storage || 'local',
      config,
      autoAdaptToDataset: tpl?.autoAdaptToDataset || meta.autoAdaptToDataset || null,
      source: meta.source || 'library'
    });
    setActiveView('designer');
  }, []);

  const handleMigrateLegacyPipeline = useCallback((legacyCfg) => {
    const config = migrateLegacyPipelineConfig(legacyCfg);
    setLoadedTemplate({
      _loadId: Date.now(),
      id: null,
      name: legacyCfg?.name || 'Migrated Report',
      description: 'Migrated from legacy pipeline config',
      category: 'General',
      storage: 'local',
      config,
      source: 'legacy_pipeline'
    });
    setActiveView('designer');
    toast.info(`Migrated pipeline "${legacyCfg?.name || ''}" into the Report Designer.`);
  }, []);

  const hasData = dataset.rows.length > 0;

  return (
    <div style={{ display: 'flex', flexDirection: 'column', height: '100vh', width: '100%', overflow: 'hidden', background: 'var(--bg)', color: 'var(--ink)' }}>
      {/* Compact Sticky Studio Top Bar */}
      <header
        style={{
          display: 'flex',
          alignItems: 'center',
          justifyContent: 'space-between',
          gap: '12px',
          padding: '8px 18px',
          background: 'var(--panel)',
          borderBottom: '1px solid var(--line)',
          flexShrink: 0,
          zIndex: 30,
          flexWrap: 'wrap'
        }}
      >
        <div style={{ display: 'flex', alignItems: 'center', gap: '12px', minWidth: 0, flexWrap: 'wrap' }}>
          <Link to="/" className="og-back-btn" style={{ padding: '5px 10px', fontSize: '12px' }}>
            <ArrowLeft size={13} /> Portal
          </Link>

          <div style={{ width: '1px', height: '20px', background: 'var(--line)' }} aria-hidden="true" />

          <div style={{ display: 'flex', alignItems: 'center', gap: '8px' }}>
            <div
              style={{
                width: '30px',
                height: '30px',
                borderRadius: '8px',
                display: 'inline-flex',
                alignItems: 'center',
                justifyContent: 'center',
                background: 'var(--accent-soft)',
                color: 'var(--accent)',
                border: '1px solid var(--line)'
              }}
            >
              <LayoutTemplate size={16} />
            </div>
            <span style={{ fontSize: '14.5px', fontWeight: 800, letterSpacing: '-0.01em', whiteSpace: 'nowrap' }}>
              Report Template Studio
            </span>
          </div>

          <div
            role="tablist"
            aria-label="Report Studio views"
            style={{
              display: 'inline-flex',
              padding: '3px',
              background: 'var(--bg)',
              border: '1px solid var(--line)',
              borderRadius: '8px',
              gap: '2px'
            }}
          >
            <button
              type="button"
              role="tab"
              aria-selected={activeView === 'designer'}
              onClick={() => setActiveView('designer')}
              style={{
                display: 'inline-flex',
                alignItems: 'center',
                gap: '6px',
                padding: '5px 12px',
                borderRadius: '6px',
                border: 'none',
                fontSize: '12px',
                fontWeight: 700,
                cursor: 'pointer',
                background: activeView === 'designer' ? 'var(--accent)' : 'transparent',
                color: activeView === 'designer' ? '#ffffff' : 'var(--ink)',
                boxShadow: 'none'
              }}
            >
              <LayoutTemplate size={13} /> Designer
            </button>
            <button
              type="button"
              role="tab"
              aria-selected={activeView === 'library'}
              onClick={() => setActiveView('library')}
              style={{
                display: 'inline-flex',
                alignItems: 'center',
                gap: '6px',
                padding: '5px 12px',
                borderRadius: '6px',
                border: 'none',
                fontSize: '12px',
                fontWeight: 700,
                cursor: 'pointer',
                background: activeView === 'library' ? 'var(--accent)' : 'transparent',
                color: activeView === 'library' ? '#ffffff' : 'var(--ink)',
                boxShadow: 'none'
              }}
            >
              <FolderOpen size={13} /> Cloud Library
            </button>
          </div>
        </div>

        <div style={{ display: 'flex', alignItems: 'center', gap: '8px', flexWrap: 'wrap' }}>
          <div
            style={{
              display: 'inline-flex',
              alignItems: 'center',
              gap: '6px',
              padding: '4px 10px',
              borderRadius: '999px',
              background: hasData ? 'var(--accent-soft)' : 'var(--bg)',
              border: '1px solid var(--line)',
              fontSize: '11.5px',
              fontWeight: 600,
              color: hasData ? 'var(--accent)' : 'var(--muted)',
              maxWidth: '300px',
              whiteSpace: 'nowrap',
              overflow: 'hidden',
              textOverflow: 'ellipsis'
            }}
            title={hasData ? `${dataset.fileName}: ${dataset.rows.length} rows, ${dataset.columns.length} columns` : 'Using sample preview dataset'}
          >
            <FileSpreadsheet size={13} style={{ flexShrink: 0 }} />
            <span style={{ overflow: 'hidden', textOverflow: 'ellipsis' }}>
              {hasData
                ? `${dataset.rows.length.toLocaleString()} rows · ${dataset.columns.length} cols${editCount > 0 ? ` · ${editCount} edited` : ''}`
                : 'Sample preview data'}
            </span>
          </div>

          <input
            ref={topFileInputRef}
            type="file"
            accept=".xlsx,.xls,.xlsm,.csv,.tsv,.ods,.zip"
            style={{ display: 'none' }}
            onChange={(e) => {
              const f = e.target.files?.[0];
              if (f) handleLoadWorkbookFile(f);
              e.target.value = '';
            }}
          />
          <button
            type="button"
            className="button"
            disabled={isUploading}
            onClick={() => topFileInputRef.current?.click()}
            style={{
              display: 'inline-flex',
              alignItems: 'center',
              gap: '6px',
              padding: '6px 12px',
              fontSize: '12px',
              fontWeight: 700
            }}
          >
            <UploadCloud size={14} /> {isUploading ? 'Reading...' : 'Upload Excel'}
          </button>

          {hasData && (
            <>
              <input
                ref={appendFileInputRef}
                type="file"
                multiple
                accept=".xlsx,.xls,.xlsm,.csv,.tsv,.ods,.zip"
                style={{ display: 'none' }}
                onChange={(e) => {
                  if (e.target.files?.length) handleAppendWorkbookFiles(e.target.files);
                  e.target.value = '';
                }}
              />
              <button
                type="button"
                className="button secondary"
                disabled={isUploading}
                onClick={() => appendFileInputRef.current?.click()}
                title="Append additional Excel files (e.g. continuing Year II/III/IV student sheets) onto the current dataset"
                style={{
                  display: 'inline-flex',
                  alignItems: 'center',
                  gap: '4px',
                  padding: '6px 10px',
                  fontSize: '12px',
                  fontWeight: 700
                }}
              >
                + Append
              </button>
            </>
          )}

          <HeaderControls compact />
        </div>
      </header>

      {/* Main Content Area */}
      <main style={{ flex: 1, minHeight: 0, overflow: activeView === 'library' ? 'auto' : 'hidden', display: 'flex', flexDirection: 'column' }}>
        {activeView === 'library' ? (
          <LibraryPage
            onLoadTemplate={handleLoadTemplateFromLibrary}
            onMigratePipeline={handleMigrateLegacyPipeline}
          />
        ) : (
          <TemplatePage
            dataset={dataset}
            workbookMeta={workbookMeta}
            lookupDataset={lookupDataset}
            initialTemplate={loadedTemplate}
            hasDataEdits={editCount > 0 && Boolean(originalDataset)}
            onUploadWorkbookFile={handleLoadWorkbookFile}
            onAppendWorkbookFiles={handleAppendWorkbookFiles}
            onLoadLookupFile={handleLoadLookupFile}
            onUpdateLookupDataset={setLookupDataset}
            onClearLookupDataset={() => setLookupDataset({ fileName: '', columns: [], rows: [] })}
            onSelectSheet={handleSelectSheet}
            onChangeHeaderRow={handleChangeHeaderRow}
            onSetManualDataset={handleSetManualDataset}
            onMutateDatasetRows={handleMutateDatasetRows}
            onRevertDataset={handleRevertDataset}
            onClearDataset={handleClearDataset}
          />
        )}
      </main>
    </div>
  );
};

export default StudioLayout;
