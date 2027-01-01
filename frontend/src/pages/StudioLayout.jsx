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

const StudioLayout = () => {
  const location = useLocation();
  const topFileInputRef = useRef(null);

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
  const [workbookMeta, setWorkbookMeta] = useState(null);
  const [loadedTemplate, setLoadedTemplate] = useState(null);
  const [isUploading, setIsUploading] = useState(false);

  // Respect route navigation updates (e.g. from RevaluationPage -> /studio)
  useEffect(() => {
    if (location.state?.activePage) {
      setActiveView(mapInitialView(location.state.activePage));
    }
    if (location.state?.dataset && Array.isArray(location.state.dataset.rows) && location.state.dataset.rows.length > 0) {
      setDataset({
        columns: location.state.dataset.columns || [],
        rows: location.state.dataset.rows,
        fileName: location.state.dataset.fileName || 'Imported_Dataset.xlsx'
      });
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
      setWorkbookMeta({
        fileName: parsed.fileName,
        sheets: parsed.sheets,
        activeSheetName: firstSheet.name,
        headerRowIndex: firstSheet.detectedHeaderRow
      });
      setDataset({
        columns: extracted.columns,
        rows: extracted.rows,
        fileName: parsed.fileName
      });
      setActiveView('designer');
      toast.success(`Loaded "${file.name}" (${extracted.rows.toLocaleString()} rows, ${extracted.columns.length} cols${parsed.sheets.length > 1 ? `, ${parsed.sheets.length} sheets` : ''}).`);
    } catch (err) {
      toast.error(`Could not read spreadsheet: ${err.message}`);
    } finally {
      setIsUploading(false);
    }
  }, []);

  const handleSelectSheet = useCallback((sheetName) => {
    if (!workbookMeta?.sheets?.length) return;
    if (sheetName === '__ALL__') {
      const combined = combineSheetsDatasets(workbookMeta.sheets, null);
      setWorkbookMeta((prev) => ({ ...prev, activeSheetName: '__ALL__', headerRowIndex: 0 }));
      setDataset({
        columns: combined.columns,
        rows: combined.rows,
        fileName: `${workbookMeta.fileName} (All Sheets)`
      });
      toast.info(`Combined ${workbookMeta.sheets.length} sheets (${combined.rows.toLocaleString()} rows).`);
      return;
    }
    const target = workbookMeta.sheets.find((s) => s.name === sheetName);
    if (!target) return;
    const extracted = extractDatasetFromSheet(target, target.detectedHeaderRow);
    setWorkbookMeta((prev) => ({
      ...prev,
      activeSheetName: target.name,
      headerRowIndex: target.detectedHeaderRow
    }));
    setDataset({
      columns: extracted.columns,
      rows: extracted.rows,
      fileName: workbookMeta.fileName
    });
  }, [workbookMeta]);

  const handleChangeHeaderRow = useCallback((newIndex) => {
    if (!workbookMeta?.sheets?.length) return;
    const safeIdx = Math.max(0, Number(newIndex) || 0);
    if (workbookMeta.activeSheetName === '__ALL__') {
      const combined = combineSheetsDatasets(workbookMeta.sheets, safeIdx);
      setWorkbookMeta((prev) => ({ ...prev, headerRowIndex: safeIdx }));
      setDataset({
        columns: combined.columns,
        rows: combined.rows,
        fileName: `${workbookMeta.fileName} (All Sheets)`
      });
      return;
    }
    const target = workbookMeta.sheets.find((s) => s.name === workbookMeta.activeSheetName);
    if (!target) return;
    const extracted = extractDatasetFromSheet(target, safeIdx);
    setWorkbookMeta((prev) => ({ ...prev, headerRowIndex: safeIdx }));
    setDataset({
      columns: extracted.columns,
      rows: extracted.rows,
      fileName: workbookMeta.fileName
    });
  }, [workbookMeta]);

  const handleClearDataset = useCallback(() => {
    setWorkbookMeta(null);
    setDataset({ columns: [], rows: [], fileName: '' });
  }, []);

  const handleSetManualDataset = useCallback((nextDataset) => {
    setWorkbookMeta(null);
    setDataset(nextDataset);
  }, []);

  const handleLoadTemplateFromLibrary = useCallback((tpl, meta = {}) => {
    const config = migrateLegacyTemplate(tpl);
    setLoadedTemplate({
      _loadId: Date.now(),
      name: tpl?.name || 'Custom Report',
      config,
      source: meta.source || 'library'
    });
    setActiveView('designer');
  }, []);

  const handleMigrateLegacyPipeline = useCallback((legacyCfg) => {
    const config = migrateLegacyPipelineConfig(legacyCfg);
    setLoadedTemplate({
      _loadId: Date.now(),
      name: legacyCfg?.name || 'Migrated Report',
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
        {/* Left: Back + Brand + View Switcher */}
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

          {/* Segmented View Switcher: Designer | Library */}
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
              <FolderOpen size={13} /> Library
            </button>
          </div>
        </div>

        {/* Right: Dataset Pill + Quick Upload + Global Controls */}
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
              maxWidth: '280px',
              whiteSpace: 'nowrap',
              overflow: 'hidden',
              textOverflow: 'ellipsis'
            }}
            title={hasData ? `${dataset.fileName}: ${dataset.rows.length} rows, ${dataset.columns.length} columns` : 'Using sample preview dataset'}
          >
            <FileSpreadsheet size={13} style={{ flexShrink: 0 }} />
            <span style={{ overflow: 'hidden', textOverflow: 'ellipsis' }}>
              {hasData
                ? `${dataset.rows.length.toLocaleString()} rows · ${dataset.columns.length} cols`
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
            initialTemplate={loadedTemplate}
            onUploadWorkbookFile={handleLoadWorkbookFile}
            onSelectSheet={handleSelectSheet}
            onChangeHeaderRow={handleChangeHeaderRow}
            onSetManualDataset={handleSetManualDataset}
            onClearDataset={handleClearDataset}
          />
        )}
      </main>
    </div>
  );
};

export default StudioLayout;
