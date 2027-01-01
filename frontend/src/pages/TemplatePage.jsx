import { useState, useEffect, useMemo, useRef, useCallback } from 'react';
import {
  LayoutTemplate,
  Database,
  Columns3,
  Palette,
  FileText,
  Layers,
  Save,
  Undo2,
  Redo2,
  Download,
  Upload,
  PanelLeftClose,
  PanelLeftOpen,
  Plus,
  Trash2,
  Eye,
  EyeOff,
  ArrowUp,
  ArrowDown,
  Copy,
  FileSpreadsheet,
  Archive,
  Printer,
  ChevronLeft,
  ChevronRight,
  ChevronDown,
  Search,
  Sparkles,
  Image as ImageIcon,
  Bold,
  Italic,
  AlignLeft,
  AlignCenter,
  AlignRight,
  UploadCloud,
  X,
  ClipboardPaste,
  Table2,
  RefreshCw,
  Filter,
  Cloud,
  HardDrive,
  RotateCcw,
  Eraser,
  Wand2
} from 'lucide-react';
import { logoBase64 } from '../assets/logoBase64';
import { emblemBase64 } from '../assets/emblemBase64';
import { toast, confirmDialog } from '../components/ui/feedback';
import useEscapeKey from '../utils/useEscapeKey';
import { downloadGuidedExcelTemplate, EXCEL_IMPORT_TEMPLATES } from '../utils/excelTemplateBuilder';
import { readWorkbook } from '../utils/readWorkbook';
import { sanitizeSpreadsheetRows } from '../utils/securityGuard';
import {
  REPORT_THEME_PRESETS,
  CONDITIONAL_STYLE_PRESETS,
  PAGE_SIZES_MM,
  DENSITY_OPTIONS,
  DEFAULT_STUDIO_TEMPLATE,
  SAMPLE_STUDIO_DATASET,
  cloneTemplate,
  makeDefaultColumn,
  createColumnsFromHeaders,
  applyStudioPipeline,
  resolveCellValue,
  evaluateConditionalRules,
  computeSummaryRow,
  computeKpiItems,
  resolveTokens,
  migrateLegacyTemplate,
  applyFindAndReplace,
  applyBulkColumnTransform,
  parseRichTextBlocks
} from '../utils/reportStudioEngine';
import {
  TEMPLATE_CATEGORIES,
  optimizeLogoDataUrl,
  listSavedStudioTemplates,
  saveStudioTemplateToCloud,
  deleteStudioTemplateFromCloud
} from '../utils/reportStudioSupabase';
import {
  exportStudioPdf,
  exportStudioXlsx,
  exportStudioCsv,
  exportStudioZip,
  exportReportPackPdf,
  exportReportPackXlsx
} from '../utils/reportStudioExport';
import {
  applyDerivedFields,
  analyzeDatasetHealth,
  autoDetectEnrolmentSchema,
  buildEnrolmentPackConfig,
  runReportPackPipeline
} from '../utils/reportStudioAnalytics';
import {
  DerivedFieldsPanel,
  AdvancedPivotPanel,
  LookupJoinPanel,
  ReportSectionsBar
} from '../components/studio/StudioAnalyticsPanels';
import { safeFileName } from '../utils/pdf/reportPdf';

const MAX_HISTORY = 30;
const PREVIEW_ROW_CAP = 60;

const FORMAT_OPTIONS = [
  { value: 'auto', label: 'Auto' },
  { value: 'text', label: 'Text (@)' },
  { value: 'integer', label: 'Integer' },
  { value: 'decimal2', label: 'Decimal (0.00)' },
  { value: 'currency_inr', label: 'Currency (₹)' },
  { value: 'currency_usd', label: 'Currency ($)' },
  { value: 'percent', label: 'Percent (%)' },
  { value: 'date_dmy', label: 'Date (DD/MM/YYYY)' },
  { value: 'upper', label: 'UPPERCASE' },
  { value: 'title', label: 'Title Case' }
];

const SUMMARY_OPTIONS = [
  { value: 'none', label: 'None' },
  { value: 'sum', label: 'Sum' },
  { value: 'avg', label: 'Average' },
  { value: 'count', label: 'Count' },
  { value: 'min', label: 'Min' },
  { value: 'max', label: 'Max' }
];

const FILTER_OPS = [
  { value: 'equals', label: 'Equals (=)' },
  { value: 'not_equals', label: 'Not Equals (≠)' },
  { value: 'contains', label: 'Contains' },
  { value: 'not_contains', label: 'Does Not Contain' },
  { value: 'starts_with', label: 'Starts With' },
  { value: 'ends_with', label: 'Ends With' },
  { value: 'gt', label: 'Greater Than (>)' },
  { value: 'gte', label: 'At Least (≥)' },
  { value: 'lt', label: 'Less Than (<)' },
  { value: 'lte', label: 'At Most (≤)' },
  { value: 'between', label: 'Between' },
  { value: 'is_blank', label: 'Is Blank' },
  { value: 'not_blank', label: 'Not Blank' }
];

const COND_OPS = [
  { value: 'equals', label: '=' },
  { value: 'not_equals', label: '≠' },
  { value: 'contains', label: 'Contains' },
  { value: 'gt', label: '>' },
  { value: 'gte', label: '≥' },
  { value: 'lt', label: '<' },
  { value: 'lte', label: '≤' },
  { value: 'is_blank', label: 'Blank' }
];

const INSPECTOR_TABS = [
  { id: 'data', label: 'Data', icon: Database },
  { id: 'columns', label: 'Cols', icon: Columns3 },
  { id: 'style', label: 'Style', icon: Palette },
  { id: 'header', label: 'Header', icon: FileText },
  { id: 'group', label: 'Group', icon: Layers }
];

const TOKEN_CHIPS = [
  { token: '{{group}}', label: 'Group' },
  { token: '{{count}}', label: 'Count' },
  { token: '{{date}}', label: 'Date' },
  { token: '{{sheet}}', label: 'Sheet' }
];

const labelStyle = {
  display: 'block',
  fontSize: '11px',
  fontWeight: 700,
  color: 'var(--muted)',
  marginBottom: '4px',
  textTransform: 'uppercase',
  letterSpacing: '0.025em'
};

const inputBaseStyle = {
  width: '100%',
  fontSize: '12.5px',
  padding: '6px 9px',
  borderRadius: '6px',
  border: '1px solid var(--line)',
  background: 'var(--bg)',
  color: 'var(--ink)',
  boxSizing: 'border-box'
};

const cardSectionStyle = {
  padding: '12px',
  borderRadius: '9px',
  border: '1px solid var(--line)',
  background: 'var(--bg)',
  display: 'flex',
  flexDirection: 'column',
  gap: '10px'
};

const TemplatePage = ({
  dataset = { columns: [], rows: [], fileName: '' },
  workbookMeta = null,
  lookupDataset = { fileName: '', columns: [], rows: [] },
  initialTemplate = null,
  hasDataEdits = false,
  onUploadWorkbookFile,
  onAppendWorkbookFiles,
  onLoadLookupFile,
  onUpdateLookupDataset,
  onClearLookupDataset,
  onSelectSheet,
  onChangeHeaderRow,
  onSetManualDataset,
  onMutateDatasetRows,
  onRevertDataset,
  onClearDataset
}) => {
  const logoInputRef = useRef(null);
  const secondaryLogoInputRef = useRef(null);
  const jsonImportRef = useRef(null);
  const dataFileInputRef = useRef(null);
  const appendInlineInputRef = useRef(null);
  const lastDatasetSigRef = useRef('');
  const loadedTemplateMatchRef = useRef(false);
  const lastLoadedTplIdRef = useRef(null);
  const prevPivotSigRef = useRef('');
  const autoAdaptPendingRef = useRef(null);

  const [templateName, setTemplateName] = useState(initialTemplate?.name || 'Custom Data Report');
  const [templateId, setTemplateId] = useState(initialTemplate?.id || null);
  const [templateDescription, setTemplateDescription] = useState(initialTemplate?.description || '');
  const [templateCategory, setTemplateCategory] = useState(initialTemplate?.category || 'General');
  const [templateStorage, setTemplateStorage] = useState(initialTemplate?.storage || null);
  const [isDirty, setIsDirty] = useState(false);

  const [config, setConfig] = useState(() => {
    if (initialTemplate?.config) return migrateLegacyTemplate(initialTemplate.config);
    return cloneTemplate(DEFAULT_STUDIO_TEMPLATE);
  });

  // Supabase Cloud Templates Picker State
  const [cloudTemplates, setCloudTemplates] = useState([]);
  const [cloudConnected, setCloudConnected] = useState(false);
  const [showCloudPicker, setShowCloudPicker] = useState(false);
  const [cloudSearch, setCloudSearch] = useState('');
  const [showSaveModal, setShowSaveModal] = useState(false);
  const [saveFormName, setSaveFormName] = useState('');
  const [saveFormCategory, setSaveFormCategory] = useState('General');
  const [saveFormDesc, setSaveFormDesc] = useState('');
  const [isSavingCloud, setIsSavingCloud] = useState(false);

  // Rich Data Editor State (Grid View)
  const [editingCell, setEditingCell] = useState(null); // { rowObj, field, value }
  const [dataHistory, setDataHistory] = useState([]);
  const [showFindReplace, setShowFindReplace] = useState(false);
  const [findText, setFindText] = useState('');
  const [replaceText, setReplaceText] = useState('');
  const [findCol, setFindCol] = useState('__ALL__');
  const [findMatchCase, setFindMatchCase] = useState(false);
  const [findWholeCell, setFindWholeCell] = useState(false);
  const [showBulkClean, setShowBulkClean] = useState(false);
  const [bulkCol, setBulkCol] = useState('__ALL__');
  const [bulkFillValue, setBulkFillValue] = useState('');

  // Undo / Redo History
  const [historyPast, setHistoryPast] = useState([]);
  const [historyFuture, setHistoryFuture] = useState([]);

  // UI State
  const [activeTab, setActiveTab] = useState('data');
  const [inspectorOpen, setInspectorOpen] = useState(true);
  const [previewMode, setPreviewMode] = useState('paper'); // 'paper' | 'grid'
  const [previewSearch, setPreviewSearch] = useState('');
  const [columnSearch, setColumnSearch] = useState('');
  const [activeGroupIndex, setActiveGroupIndex] = useState(0);
  const [activeSectionIdx, setActiveSectionIdx] = useState(0);
  const [expandedColId, setExpandedColId] = useState(null);
  const [showAddColMenu, setShowAddColMenu] = useState(false);
  const [showZipMenu, setShowZipMenu] = useState(false);
  const [showPasteModal, setShowPasteModal] = useState(false);
  const [pastedText, setPastedText] = useState('');
  const [isDragging, setIsDragging] = useState(false);
  const [isExporting, setIsExporting] = useState(false);
  const [lastFocusedHeaderId, setLastFocusedHeaderId] = useState(null);

  useEscapeKey(showPasteModal, () => setShowPasteModal(false));
  useEscapeKey(showAddColMenu, () => setShowAddColMenu(false));
  useEscapeKey(showZipMenu, () => setShowZipMenu(false));
  useEscapeKey(showCloudPicker, () => setShowCloudPicker(false));
  useEscapeKey(showSaveModal, () => setShowSaveModal(false));
  useEscapeKey(showBulkClean, () => setShowBulkClean(false));

  const refreshCloudTemplates = useCallback(async () => {
    const res = await listSavedStudioTemplates();
    setCloudTemplates(res.templates);
    setCloudConnected(res.cloudConnected);
  }, []);

  useEffect(() => {
    refreshCloudTemplates();
  }, [refreshCloudTemplates]);

  const usingSampleData = !(dataset?.rows?.length > 0);
  const activeDataset = useMemo(
    () => (usingSampleData ? SAMPLE_STUDIO_DATASET : dataset),
    [usingSampleData, dataset]
  );

  // History-aware config updater
  const applyConfigChange = useCallback((updater, recordHistory = true) => {
    setConfig((prev) => {
      const next = typeof updater === 'function' ? updater(prev) : { ...prev, ...updater };
      if (recordHistory) {
        setHistoryPast((p) => [...p.slice(-(MAX_HISTORY - 1)), prev]);
        setHistoryFuture([]);
      }
      return next;
    });
    setIsDirty(true);
  }, []);

  const handleUndo = useCallback(() => {
    setHistoryPast((past) => {
      if (past.length === 0) return past;
      const previous = past[past.length - 1];
      setHistoryFuture((fut) => [config, ...fut.slice(0, MAX_HISTORY - 1)]);
      setConfig(previous);
      return past.slice(0, -1);
    });
  }, [config]);

  const handleRedo = useCallback(() => {
    setHistoryFuture((fut) => {
      if (fut.length === 0) return fut;
      const next = fut[0];
      setHistoryPast((past) => [...past.slice(-(MAX_HISTORY - 1)), config]);
      setConfig(next);
      return fut.slice(1);
    });
  }, [config]);

  // Keyboard shortcuts: Ctrl/Cmd+Z & Ctrl/Cmd+Shift+Z
  useEffect(() => {
    const onKeyDown = (e) => {
      const tag = e.target?.tagName?.toLowerCase();
      if (tag === 'input' || tag === 'textarea' || tag === 'select') return;
      if ((e.metaKey || e.ctrlKey) && e.key.toLowerCase() === 'z') {
        e.preventDefault();
        if (e.shiftKey) handleRedo();
        else handleUndo();
      }
    };
    window.addEventListener('keydown', onKeyDown);
    return () => window.removeEventListener('keydown', onKeyDown);
  }, [handleUndo, handleRedo]);

  // Load template selected from Library or Blueprints
  useEffect(() => {
    if (!initialTemplate) return;
    const loadId = initialTemplate._loadId || initialTemplate.name;
    if (loadId && loadId === lastLoadedTplIdRef.current) return;
    lastLoadedTplIdRef.current = loadId;

    const migrated = migrateLegacyTemplate(initialTemplate);
    const shouldAutoAdapt = initialTemplate.autoAdaptToDataset === 'enrolment_pack';
    if (shouldAutoAdapt && dataset?.columns?.length > 0) {
      setConfig(buildEnrolmentPackConfig(dataset.columns, migrated));
      autoAdaptPendingRef.current = null;
    } else {
      setConfig(migrated);
      autoAdaptPendingRef.current = shouldAutoAdapt ? 'enrolment_pack' : null;
    }
    setTemplateName(initialTemplate.name || 'Custom Data Report');
    setTemplateId(initialTemplate.id || null);
    setTemplateDescription(initialTemplate.description || '');
    setTemplateCategory(initialTemplate.category || 'General');
    setTemplateStorage(initialTemplate.storage || null);
    setIsDirty(false);
    setHistoryPast([]);
    setHistoryFuture([]);
    setActiveGroupIndex(0);
    setActiveSectionIdx(0);
    loadedTemplateMatchRef.current = initialTemplate.source === 'library';
  }, [initialTemplate, dataset?.columns]);

  // Smart Dataset Auto-Sync when a real Excel file is loaded or sheet changes
  useEffect(() => {
    if (usingSampleData) {
      lastDatasetSigRef.current = '';
      return;
    }
    const cols = dataset.columns || [];
    const sig = `${dataset.fileName}|${dataset.rows.length}|${cols.join('||')}`;
    if (sig === lastDatasetSigRef.current) return;
    lastDatasetSigRef.current = sig;

    if (autoAdaptPendingRef.current === 'enrolment_pack') {
      autoAdaptPendingRef.current = null;
      setConfig((prev) => buildEnrolmentPackConfig(cols, prev));
      setActiveSectionIdx(0);
      setActiveGroupIndex(0);
      toast.success('Auto-mapped all 4 Enrolment & Intake Pack sections to your uploaded Excel.');
      return;
    }

    setConfig((prev) => {
      // Preserve saved pack templates when a new file is uploaded
      if (Array.isArray(prev.sections) && prev.sections.length > 0) {
        return prev;
      }
      // If user loaded a saved library template whose columns match the uploaded file, keep their layout
      if (loadedTemplateMatchRef.current) {
        const colSet = new Set(cols);
        const fieldCols = (prev.tableColumns || []).filter((c) => c.kind === 'field' && c.field);
        const matched = fieldCols.filter((c) => colSet.has(c.field)).length;
        if (fieldCols.length > 0 && matched >= Math.max(1, Math.floor(fieldCols.length * 0.5))) {
          loadedTemplateMatchRef.current = false;
          return prev;
        }
        loadedTemplateMatchRef.current = false;
      }

      const { tableColumns, suggestedOrientation } = createColumnsFromHeaders(cols, dataset.rows);
      return {
        ...prev,
        tableColumns,
        orientation: suggestedOrientation,
        filters: [],
        sortBy: [],
        dedupeBy: '',
        pivot: { ...prev.pivot, enabled: false, mode: 'summary', groupCol: '', rowCols: [], colPivotFields: [], metrics: [] },
        groupBy: prev.groupBy !== 'none' && cols.includes(prev.groupBy) ? prev.groupBy : 'none'
      };
    });
    setActiveGroupIndex(0);
    setActiveTab('columns');
  }, [usingSampleData, dataset]);

  // Derived columns available to Filters / Pivot / Sort dropdowns
  const derivedMeta = useMemo(
    () => (Array.isArray(config.derivedFields) && config.derivedFields.length > 0
      ? applyDerivedFields([], activeDataset.columns, config.derivedFields)
      : { columns: activeDataset.columns }),
    [activeDataset.columns, config.derivedFields]
  );
  const sourcePlusDerivedColumns = derivedMeta.columns;

  // Dataset Health Diagnostics (duplicates & blanks on ID columns)
  const datasetHealth = useMemo(
    () => (activeDataset.rows.length > 0 ? analyzeDatasetHealth(activeDataset.rows, activeDataset.columns, config.dedupeBy) : null),
    [activeDataset.rows, activeDataset.columns, config.dedupeBy]
  );
  const enrolmentSchema = useMemo(
    () => autoDetectEnrolmentSchema(activeDataset.columns),
    [activeDataset.columns]
  );

  // Multi-Section Pack Mode helpers
  const isPackMode = Array.isArray(config.sections) && config.sections.length > 0;
  const safeSectionIdx = isPackMode ? Math.min(activeSectionIdx, config.sections.length - 1) : 0;
  const activeSection = isPackMode ? config.sections[safeSectionIdx] : null;
  const activeSectionViewConfig = useMemo(
    () => (isPackMode && activeSection
      ? {
          ...config,
          filters: activeSection.filters || [],
          filterMode: activeSection.filterMode || 'AND',
          pivot: activeSection.pivot || { enabled: false },
          lookupJoin: activeSection.lookupJoin
            ? { ...(config.lookupJoin || {}), ...activeSection.lookupJoin }
            : { enabled: false, keyMappings: [], bringCols: [], varianceMetrics: [] },
          sortBy: activeSection.sortBy || [],
          groupBy: activeSection.groupBy || 'none',
          conditionalRules: activeSection.conditionalRules || []
        }
      : config),
    [isPackMode, activeSection, config]
  );

  const patchActiveScope = useCallback((updater) => {
    if (!isPackMode || !activeSection) {
      applyConfigChange(updater);
      return;
    }
    applyConfigChange((prev) => {
      const nextSections = [...(prev.sections || [])];
      const cur = nextSections[safeSectionIdx];
      if (!cur) return prev;
      const patch = typeof updater === 'function' ? updater(cur) : updater;
      nextSections[safeSectionIdx] = { ...cur, ...patch };
      return { ...prev, sections: nextSections };
    });
  }, [isPackMode, activeSection, safeSectionIdx, applyConfigChange]);

  const runtimeCtx = useMemo(
    () => ({ lookupRows: lookupDataset?.rows || [] }),
    [lookupDataset?.rows]
  );

  // Pipeline Execution — Single Mode OR Multi-Section Pack Mode (computes derived fields once!)
  const packResults = useMemo(
    () => (isPackMode
      ? runReportPackPipeline(activeDataset.rows, activeDataset.columns, config, runtimeCtx, applyStudioPipeline, createColumnsFromHeaders)
      : []),
    [isPackMode, activeDataset.rows, activeDataset.columns, config, runtimeCtx]
  );

  const singleProcessedData = useMemo(
    () => (isPackMode
      ? null
      : applyStudioPipeline(activeDataset.rows, activeDataset.columns, config, runtimeCtx)),
    [isPackMode, activeDataset.rows, activeDataset.columns, config, runtimeCtx]
  );

  const activePackResult = isPackMode
    ? (packResults.find((r) => r.section?.id === activeSection?.id) || packResults[0] || null)
    : null;

  const processedData = isPackMode
    ? (activePackResult?.processedData || { groups: { 'All Records': [] }, groupKeys: ['All Records'], totalFilteredRows: 0, totalSourceRows: activeDataset.rows.length, effectiveColumns: sourcePlusDerivedColumns, flatRows: [], groupCol: 'none', columnHints: {}, lookupMatchStats: null })
    : singleProcessedData;

  const effectiveTableColumns = useMemo(
    () => (isPackMode
      ? (activePackResult?.effectiveConfig?.tableColumns || [])
      : (config.tableColumns || [])),
    [isPackMode, activePackResult, config.tableColumns]
  );

  // When Pivot / Cross-Tab / Lookup changes output columns in Single Mode, auto-sync cleanly
  useEffect(() => {
    if (isPackMode || !singleProcessedData) return;
    const isAggregated = Boolean(config.pivot?.enabled || config.lookupJoin?.enabled);
    const sig = isAggregated ? `ON|${singleProcessedData.effectiveColumns.join('|')}` : 'OFF';
    if (sig === prevPivotSigRef.current) return;
    const wasOn = prevPivotSigRef.current.startsWith('ON|');
    prevPivotSigRef.current = sig;

    if (isAggregated) {
      const { tableColumns } = createColumnsFromHeaders(
        singleProcessedData.effectiveColumns,
        singleProcessedData.flatRows,
        singleProcessedData.columnHints || {},
        { maxInitialVisible: Infinity }
      );
      setConfig((prev) => ({ ...prev, tableColumns }));
    } else if (wasOn) {
      const { tableColumns } = createColumnsFromHeaders(activeDataset.columns, activeDataset.rows);
      setConfig((prev) => ({ ...prev, tableColumns }));
    }
  }, [isPackMode, config.pivot?.enabled, config.lookupJoin?.enabled, singleProcessedData, activeDataset.columns, activeDataset.rows]);

  // Keep active group index valid
  const safeGroupIdx = Math.min(activeGroupIndex, Math.max(0, processedData.groupKeys.length - 1));
  const activeGroupKey = processedData.groupKeys[safeGroupIdx] || 'All Records';
  const activeGroupRows = useMemo(() => processedData.groups[activeGroupKey] || [], [processedData.groups, activeGroupKey]);
  const visibleCols = useMemo(
    () => effectiveTableColumns.filter((c) => c && c.visible !== false),
    [effectiveTableColumns]
  );

  const previewRows = useMemo(() => {
    const q = previewSearch.trim().toLowerCase();
    if (!q) return activeGroupRows;
    return activeGroupRows.filter((row, idx) =>
      visibleCols.some((col) => {
        const res = resolveCellValue(row, col, idx);
        return String(res.formatted ?? '').toLowerCase().includes(q);
      })
    );
  }, [activeGroupRows, previewSearch, visibleCols]);

  const effectiveRenderConfig = useMemo(
    () => (isPackMode && activePackResult?.effectiveConfig ? activePackResult.effectiveConfig : config),
    [isPackMode, activePackResult, config]
  );

  const summaryRow = useMemo(() => computeSummaryRow(previewRows, visibleCols), [previewRows, visibleCols]);
  const kpiItems = useMemo(
    () => (config.kpiCards?.show ? computeKpiItems(previewRows, processedData.groupCol !== 'none' ? [activeGroupKey] : processedData.groupKeys, effectiveRenderConfig, visibleCols) : []),
    [config.kpiCards?.show, effectiveRenderConfig, previewRows, processedData.groupCol, processedData.groupKeys, activeGroupKey, visibleCols]
  );

  const isGrouped = processedData.groupCol && processedData.groupCol !== 'none';
  const availableFields = processedData.effectiveColumns;

  // --- Handlers: Data / Paste / Upload ---
  const handleDrop = (e) => {
    e.preventDefault();
    setIsDragging(false);
    const f = e.dataTransfer?.files?.[0];
    if (f && onUploadWorkbookFile) onUploadWorkbookFile(f);
  };

  const handlePasteSubmit = () => {
    if (!pastedText.trim()) {
      toast.warning('Please paste tab- or comma-separated table text.');
      return;
    }
    try {
      const wb = readWorkbook(new TextEncoder().encode(pastedText), { cellDates: false, dense: true });
      const firstSheetName = wb.SheetNames?.[0];
      if (!firstSheetName) throw new Error('Could not detect rows.');
      const ws = wb.Sheets[firstSheetName];
      const matrix = (ws && ws['!ref']) ? [] : null;
      if (matrix === null) throw new Error('Empty pasted data.');
      const jsonRows = [];
      const aoa = [];
      const ref = ws['!ref'];
      const [sCell, eCell] = ref.split(':');
      const parseRef = (r) => {
        const m = String(r).match(/^([A-Z]+)(\d+)$/i);
        if (!m) return { r: 0, c: 0 };
        let c = 0;
        for (const ch of m[1].toUpperCase()) c = c * 26 + (ch.charCodeAt(0) - 64);
        return { r: parseInt(m[2], 10) - 1, c: c - 1 };
      };
      const start = parseRef(sCell);
      const end = parseRef(eCell || sCell);
      for (let r = start.r; r <= end.r; r++) {
        const arr = [];
        for (let c = start.c; c <= end.c; c++) {
          const denseRow = ws[r];
          let cell = null;
          if (Array.isArray(denseRow)) cell = denseRow[c];
          else {
            let colStr = '';
            let n = c;
            while (n >= 0) {
              colStr = String.fromCharCode((n % 26) + 65) + colStr;
              n = Math.floor(n / 26) - 1;
            }
            cell = ws[`${colStr}${r + 1}`];
          }
          arr.push(cell ? String(cell.w ?? cell.v ?? '').trim() : '');
        }
        if (arr.some((x) => x !== '')) aoa.push(arr);
      }
      if (aoa.length < 2) throw new Error('Need at least a header row and 1 data row.');
      const headers = aoa[0].map((h, i) => h || `Column_${i + 1}`);
      for (let i = 1; i < aoa.length; i++) {
        const obj = {};
        headers.forEach((h, c) => { obj[h] = aoa[i][c] ?? ''; });
        jsonRows.push(obj);
      }
      const cleanRows = sanitizeSpreadsheetRows(jsonRows);
      onSetManualDataset?.({ columns: headers, rows: cleanRows, fileName: 'Pasted_Data.csv' });
      setShowPasteModal(false);
      setPastedText('');
      toast.success(`Loaded ${cleanRows.length} pasted rows (${headers.length} columns).`);
    } catch (err) {
      toast.error(`Could not parse pasted text: ${err.message}`);
    }
  };

  // --- Handlers: Columns ---
  const addColumnByKind = (kind) => {
    const firstField = availableFields[0] || '';
    const secondField = availableFields[1] || firstField;
    let col;
    if (kind === 'slNo') {
      col = makeDefaultColumn({ label: 'Sl No', kind: 'slNo', width: 12, align: 'center', bold: true });
    } else if (kind === 'formula') {
      col = makeDefaultColumn({ label: 'Calculated', kind: 'formula', formulaOp: 'ADD', colA: firstField, colB: secondField, align: 'right', format: 'decimal2', summary: 'sum', width: 22 });
    } else if (kind === 'combine') {
      col = makeDefaultColumn({ label: 'Combined', kind: 'combine', combineCols: [firstField, secondField].filter(Boolean), separator: ' - ', width: 38 });
    } else if (kind === 'date_part') {
      col = makeDefaultColumn({ label: 'Month', kind: 'date_part', field: firstField, datePart: 'month', align: 'center', width: 22 });
    } else if (kind === 'static') {
      col = makeDefaultColumn({ label: 'Label', kind: 'static', staticText: '', align: 'center', width: 22 });
    } else if (kind === 'blank') {
      col = makeDefaultColumn({ label: 'Signature', kind: 'blank', align: 'center', width: 28 });
    } else {
      col = makeDefaultColumn({ label: firstField || 'Column', kind: 'field', field: firstField, width: 28 });
    }
    applyConfigChange((prev) => ({ ...prev, tableColumns: [...(prev.tableColumns || []), col] }));
    setExpandedColId(col.id);
    setShowAddColMenu(false);
  };

  const updateColumn = (id, updates) => {
    applyConfigChange((prev) => ({
      ...prev,
      tableColumns: (prev.tableColumns || []).map((c) => (c.id === id ? { ...c, ...updates } : c))
    }));
  };

  const removeColumn = (id) => {
    applyConfigChange((prev) => ({
      ...prev,
      tableColumns: (prev.tableColumns || []).filter((c) => c.id !== id)
    }));
  };

  const duplicateColumn = (col) => {
    const copy = makeDefaultColumn({ ...col, id: `col_${Date.now()}`, label: `${col.label} Copy` });
    applyConfigChange((prev) => ({ ...prev, tableColumns: [...(prev.tableColumns || []), copy] }));
    setExpandedColId(copy.id);
  };

  const moveColumn = (idx, dir) => {
    applyConfigChange((prev) => {
      const list = [...(prev.tableColumns || [])];
      const target = idx + dir;
      if (target < 0 || target >= list.length) return prev;
      [list[idx], list[target]] = [list[target], list[idx]];
      return { ...prev, tableColumns: list };
    });
  };

  const handleSyncAllColumns = () => {
    const { tableColumns, suggestedOrientation } = createColumnsFromHeaders(availableFields, processedData.flatRows);
    applyConfigChange((prev) => ({ ...prev, tableColumns, orientation: suggestedOrientation }));
    toast.success(`Synced ${tableColumns.length} columns from ${usingSampleData ? 'sample data' : 'Excel sheet'}.`);
  };

  // --- Handlers: Supabase Save / Save As / Cloud Quick Load ---
  const openSaveModal = (prefillName = '') => {
    setSaveFormName(prefillName || templateName || 'Custom Data Report');
    setSaveFormCategory(templateCategory || 'General');
    setSaveFormDesc(templateDescription || '');
    setShowSaveModal(true);
  };

  const performCloudSave = async ({ name, category, description, existingId = null, overwriteByName = true }) => {
    const cleanName = String(name || '').trim();
    if (!cleanName) {
      toast.warning('Please enter a template name.');
      return false;
    }
    setIsSavingCloud(true);
    try {
      const res = await saveStudioTemplateToCloud({
        name: cleanName,
        category: category || 'General',
        description: description || '',
        config,
        existingId,
        overwriteByName
      });
      if (!res.ok) {
        toast.error(res.cloudError || 'Could not save template.');
        return false;
      }
      setTemplateName(cleanName);
      setTemplateCategory(category || 'General');
      setTemplateDescription(description || '');
      setTemplateId(res.record?.id || null);
      setTemplateStorage(res.savedToCloud ? 'cloud' : 'local');
      setIsDirty(false);
      await refreshCloudTemplates();
      if (res.savedToCloud) {
        toast.success(
          res.action === 'updated'
            ? `Updated "${cleanName}" in Supabase Cloud.`
            : `Saved "${cleanName}" to Supabase Cloud.`
        );
      } else {
        toast.warning(`Saved "${cleanName}" locally only. ${res.cloudError || ''}`);
      }
      return true;
    } finally {
      setIsSavingCloud(false);
    }
  };

  const handleQuickSave = async () => {
    if (templateId && templateStorage === 'cloud') {
      await performCloudSave({
        name: templateName,
        category: templateCategory,
        description: templateDescription,
        existingId: templateId,
        overwriteByName: true
      });
    } else {
      openSaveModal(templateName);
    }
  };

  const handleSaveModalSubmit = async (e) => {
    e.preventDefault();
    const isSameExisting = templateId && saveFormName.trim().toLowerCase() === templateName.trim().toLowerCase();
    const ok = await performCloudSave({
      name: saveFormName,
      category: saveFormCategory,
      description: saveFormDesc,
      existingId: isSameExisting ? templateId : null,
      overwriteByName: true
    });
    if (ok) setShowSaveModal(false);
  };

  const handleApplyCloudTemplate = (tpl) => {
    const migrated = migrateLegacyTemplate(tpl);
    setConfig(migrated);
    setTemplateName(tpl.name || 'Custom Data Report');
    setTemplateId(tpl.id || null);
    setTemplateDescription(tpl.description || '');
    setTemplateCategory(tpl.category || 'General');
    setTemplateStorage(tpl.storage || 'local');
    setIsDirty(false);
    setHistoryPast([]);
    setHistoryFuture([]);
    setShowCloudPicker(false);
    toast.success(`Applied template "${tpl.name}".`);
  };

  const handleDeleteCloudTemplateQuick = async (e, tpl) => {
    e.stopPropagation();
    const ok = await confirmDialog({
      title: `Delete "${tpl.name}"?`,
      message: tpl.storage === 'cloud'
        ? 'Removes this template from Supabase Cloud and local cache.'
        : 'Removes this template from local cache.',
      confirmLabel: 'Delete',
      tone: 'danger'
    });
    if (!ok) return;
    await deleteStudioTemplateFromCloud(tpl.id, tpl.name);
    if (String(templateId) === String(tpl.id)) {
      setTemplateId(null);
      setTemplateStorage(null);
    }
    await refreshCloudTemplates();
    toast.success(`Deleted "${tpl.name}".`);
  };

  // --- Handlers: Rich Data Editing (Grid View) ---
  const ensureEditableRows = useCallback(() => {
    return activeDataset.rows.map((r) => ({ ...r }));
  }, [activeDataset.rows]);

  const commitDatasetEdit = useCallback((nextRows, opts = {}) => {
    setDataHistory((h) => [...h.slice(-19), activeDataset.rows.map((r) => ({ ...r }))]);
    if (onMutateDatasetRows) {
      onMutateDatasetRows(nextRows, { columns: activeDataset.columns, deltaEdits: opts.deltaEdits ?? 1 });
    }
  }, [activeDataset.rows, activeDataset.columns, onMutateDatasetRows]);

  const handleUndoDataEdit = () => {
    if (dataHistory.length === 0) return;
    const prevRows = dataHistory[dataHistory.length - 1];
    setDataHistory((h) => h.slice(0, -1));
    onMutateDatasetRows?.(prevRows, { columns: activeDataset.columns, deltaEdits: -1 });
    toast.info('Undid last data edit.');
  };

  const handleCommitInlineCell = () => {
    if (!editingCell) return;
    const { rowObj, field, value } = editingCell;
    const targetIdx = activeDataset.rows.indexOf(rowObj);
    if (targetIdx === -1) {
      setEditingCell(null);
      return;
    }
    if (String(rowObj[field] ?? '') === String(value)) {
      setEditingCell(null);
      return;
    }
    const nextRows = ensureEditableRows();
    nextRows[targetIdx] = { ...nextRows[targetIdx], [field]: value };
    commitDatasetEdit(nextRows);
    setEditingCell(null);
  };

  const handleAddRow = () => {
    const blank = {};
    activeDataset.columns.forEach((c) => { blank[c] = ''; });
    const nextRows = [...ensureEditableRows(), blank];
    commitDatasetEdit(nextRows);
    toast.success('Added a blank row at the bottom.');
  };

  const handleDuplicateRow = (rowObj) => {
    const idx = activeDataset.rows.indexOf(rowObj);
    if (idx === -1) return;
    const nextRows = ensureEditableRows();
    nextRows.splice(idx + 1, 0, { ...nextRows[idx] });
    commitDatasetEdit(nextRows);
    toast.success('Row duplicated.');
  };

  const handleDeleteRow = (rowObj) => {
    const idx = activeDataset.rows.indexOf(rowObj);
    if (idx === -1) return;
    const nextRows = ensureEditableRows();
    nextRows.splice(idx, 1);
    commitDatasetEdit(nextRows);
    toast.info('Row removed.');
  };

  const handleRunFindReplace = () => {
    if (!findText) return toast.warning('Enter text to find.');
    const { rows: nextRows, replacedCount } = applyFindAndReplace(activeDataset.rows, activeDataset.columns, {
      find: findText,
      replace: replaceText,
      targetCol: findCol,
      matchCase: findMatchCase,
      wholeCell: findWholeCell
    });
    if (replacedCount === 0) return toast.info('No matching cells found.');
    commitDatasetEdit(nextRows);
    toast.success(`Replaced ${replacedCount} match${replacedCount === 1 ? '' : 'es'}.`);
  };

  const handleRunBulkTransform = (action) => {
    const { rows: nextRows, changedCount } = applyBulkColumnTransform(
      activeDataset.rows,
      activeDataset.columns,
      bulkCol,
      action,
      bulkFillValue
    );
    setShowBulkClean(false);
    if (changedCount === 0) return toast.info('No cells needed updating.');
    commitDatasetEdit(nextRows);
    toast.success(`Updated ${changedCount} cell${changedCount === 1 ? '' : 's'}.`);
  };

  const handleExportJson = () => {
    const payload = {
      schema: 'opsgrid-report-template-v2',
      name: templateName || 'Report_Template',
      config,
      exportedAt: new Date().toISOString()
    };
    const blob = new Blob([JSON.stringify(payload, null, 2)], { type: 'application/json' });
    const url = URL.createObjectURL(blob);
    const a = document.createElement('a');
    a.href = url;
    a.download = `${safeFileName(templateName || 'Report_Template')}.template.json`;
    a.click();
    window.setTimeout(() => URL.revokeObjectURL(url), 1000);
    toast.success('Exported template JSON.');
  };

  const handleImportJson = async (e) => {
    const f = e.target.files?.[0];
    e.target.value = '';
    if (!f) return;
    try {
      const parsed = JSON.parse(await f.text());
      const migrated = migrateLegacyTemplate(parsed);
      applyConfigChange(() => migrated);
      if (parsed.name) setTemplateName(parsed.name);
      toast.success(`Loaded template "${parsed.name || f.name}".`);
    } catch (err) {
      toast.error(`Invalid template JSON: ${err.message}`);
    }
  };

  const handleResetTemplate = async () => {
    const ok = await confirmDialog({
      title: 'Reset template to defaults?',
      message: 'This clears custom headers, styling, filters, and column overrides. Your uploaded Excel data remains loaded.',
      confirmLabel: 'Reset',
      tone: 'danger'
    });
    if (!ok) return;
    const base = cloneTemplate(DEFAULT_STUDIO_TEMPLATE);
    if (!usingSampleData) {
      const { tableColumns, suggestedOrientation } = createColumnsFromHeaders(dataset.columns, dataset.rows);
      base.tableColumns = tableColumns;
      base.orientation = suggestedOrientation;
    }
    applyConfigChange(() => base);
    toast.info('Template reset to defaults.');
  };

  // --- Handlers: Exports ---
  const exportOptions = useMemo(() => ({
    templateName: templateName || 'Report',
    sheetName: workbookMeta?.activeSheetName === '__ALL__' ? 'All Sheets' : (workbookMeta?.activeSheetName || activeDataset.fileName || '')
  }), [templateName, workbookMeta?.activeSheetName, activeDataset.fileName]);

  const handleExportPdf = async (scope) => {
    if (visibleCols.length === 0) return toast.warning('Enable at least one column to export.');
    setIsExporting(true);
    try {
      if (isPackMode && scope === 'pack') {
        exportReportPackPdf(packResults, config, { templateName: templateName || 'Report_Pack' });
        toast.success(`Downloaded unified ${packResults.length}-section PDF Pack.`);
      } else {
        exportStudioPdf(processedData, effectiveRenderConfig, { ...exportOptions, scope, activeGroupKey });
        toast.success(scope === 'all' ? 'Downloaded Master PDF.' : 'Downloaded Page PDF.');
      }
    } catch (err) {
      toast.error(`PDF export failed: ${err.message}`);
    } finally {
      setIsExporting(false);
    }
  };

  const handleExportXlsx = async () => {
    if (visibleCols.length === 0 && !isPackMode) return toast.warning('Enable at least one column to export.');
    setIsExporting(true);
    try {
      if (isPackMode) {
        await exportReportPackXlsx(packResults, config, { templateName: templateName || 'Report_Pack', includeOverviewSheet: true });
        toast.success(`Downloaded ${packResults.length}-section Excel Pack (.xlsx).`);
      } else {
        await exportStudioXlsx(processedData, config, {
          ...exportOptions,
          mode: config.excelGroupMode || 'separate_sheets',
          activeGroupKey
        });
        toast.success('Downloaded styled Excel (.xlsx) report.');
      }
    } catch (err) {
      toast.error(`Excel export failed: ${err.message}`);
    } finally {
      setIsExporting(false);
    }
  };

  // --- Handlers: Multi-Section Pack Management ---
  const handleEnterPackMode = () => {
    const firstSec = {
      id: `sec_${Date.now()}`,
      name: '1. Main Summary',
      subtitle: 'Primary view',
      sheetName: '1_Main_Summary',
      enabled: true,
      autoSyncColumns: true,
      filters: [...(config.filters || [])],
      filterMode: config.filterMode || 'AND',
      pivot: { ...(config.pivot || { enabled: false }) },
      lookupJoin: config.lookupJoin?.enabled ? { ...config.lookupJoin } : { enabled: false, keyMappings: [], bringCols: [], varianceMetrics: [] },
      sortBy: [...(config.sortBy || [])],
      groupBy: config.groupBy || 'none',
      tableColumns: [],
      conditionalRules: [...(config.conditionalRules || [])]
    };
    applyConfigChange((prev) => ({ ...prev, sections: [firstSec] }));
    setActiveSectionIdx(0);
    toast.success('Entered Multi-Section Pack Mode — click + Add to create more tabs.');
  };

  const handleAutoBuildEnrolmentPack = () => {
    const next = buildEnrolmentPackConfig(activeDataset.columns, config);
    applyConfigChange(() => next);
    setTemplateName('Programme Enrolment & Intake Capacity Pack');
    setTemplateCategory('Statutory / Enrolment');
    setActiveSectionIdx(0);
    setActiveGroupIndex(0);
    toast.success('Built 4-section Enrolment, Intake & Disaggregation Pack! Upload Approved Intake Master in the Data tab to compute Occupancy % & Vacancy.');
  };

  const handleAddSection = () => {
    const num = (config.sections?.length || 0) + 1;
    const nextSec = {
      id: `sec_${Date.now()}`,
      name: `${num}. New Section`,
      subtitle: '',
      sheetName: `${num}_Section`,
      enabled: true,
      autoSyncColumns: true,
      filters: [],
      filterMode: 'AND',
      pivot: {
        enabled: true,
        mode: 'crosstab',
        groupCol: sourcePlusDerivedColumns[0] || '',
        rowCols: [sourcePlusDerivedColumns[0] || ''].filter(Boolean),
        colPivotFields: sourcePlusDerivedColumns[1] ? [{ id: `cp_${Date.now()}`, col: sourcePlusDerivedColumns[1], prefix: '', maxCategories: 10, includeOthers: true, sortBy: 'alpha' }] : [],
        nestedColPivot: false,
        valueAgg: 'count',
        valueCol: '',
        includeRowTotal: true,
        includeRowPct: false,
        maxCategories: 10,
        includeOthers: true,
        metrics: []
      },
      lookupJoin: { enabled: false, keyMappings: [], bringCols: [], varianceMetrics: [] },
      sortBy: [],
      groupBy: 'none',
      tableColumns: [],
      conditionalRules: []
    };
    applyConfigChange((prev) => ({ ...prev, sections: [...(prev.sections || []), nextSec] }));
    setActiveSectionIdx(config.sections?.length || 0);
  };

  const handleUpdateSection = (idx, patch) => {
    applyConfigChange((prev) => {
      const arr = [...(prev.sections || [])];
      if (!arr[idx]) return prev;
      arr[idx] = { ...arr[idx], ...patch };
      return { ...prev, sections: arr };
    });
  };

  const handleDuplicateSection = (idx) => {
    const src = config.sections?.[idx];
    if (!src) return;
    const copy = {
      ...JSON.parse(JSON.stringify(src)),
      id: `sec_${Date.now()}`,
      name: `${src.name} (Copy)`,
      sheetName: `${src.sheetName || 'Tab'}_Copy`.slice(0, 31)
    };
    applyConfigChange((prev) => {
      const arr = [...(prev.sections || [])];
      arr.splice(idx + 1, 0, copy);
      return { ...prev, sections: arr };
    });
    setActiveSectionIdx(idx + 1);
  };

  const handleMoveSection = (idx, dir) => {
    const target = idx + dir;
    if (target < 0 || target >= (config.sections?.length || 0)) return;
    applyConfigChange((prev) => {
      const arr = [...(prev.sections || [])];
      [arr[idx], arr[target]] = [arr[target], arr[idx]];
      return { ...prev, sections: arr };
    });
    setActiveSectionIdx(target);
  };

  const handleDeleteSection = (idx) => {
    if ((config.sections?.length || 0) <= 1) return;
    applyConfigChange((prev) => ({ ...prev, sections: prev.sections.filter((_, i) => i !== idx) }));
    setActiveSectionIdx((i) => Math.max(0, i >= idx ? i - 1 : i));
  };

  const handleExitPackMode = () => {
    const cur = activeSection;
    applyConfigChange((prev) => ({
      ...prev,
      sections: [],
      filters: cur?.filters || [],
      filterMode: cur?.filterMode || 'AND',
      pivot: cur?.pivot || prev.pivot,
      sortBy: cur?.sortBy || [],
      groupBy: cur?.groupBy || 'none'
    }));
    setActiveSectionIdx(0);
    toast.info('Returned to Single-Report Mode.');
  };

  const handleExportCsv = () => {
    if (visibleCols.length === 0) return toast.warning('Enable at least one column to export.');
    exportStudioCsv(previewSearch.trim() ? previewRows : processedData.flatRows, visibleCols, templateName || 'Report');
    toast.success('Downloaded CSV file.');
  };

  const handleExportZip = async (format) => {
    setShowZipMenu(false);
    if (visibleCols.length === 0) return toast.warning('Enable at least one column to export.');
    setIsExporting(true);
    try {
      await exportStudioZip(processedData, config, { ...exportOptions, format });
      toast.success('Downloaded batch ZIP archive.');
    } catch (err) {
      toast.error(`ZIP export failed: ${err.message}`);
    } finally {
      setIsExporting(false);
    }
  };

  // --- Header & Dual Logo Helpers ---
  const handleLogoUpload = (e, target = 'primary') => {
    const file = e.target.files?.[0];
    e.target.value = '';
    if (!file) return;
    const reader = new FileReader();
    reader.onload = async (evt) => {
      const optimized = await optimizeLogoDataUrl(evt.target.result, 480);
      applyConfigChange((prev) => (
        target === 'secondary'
          ? { ...prev, secondaryLogo: { ...prev.secondaryLogo, show: true, src: optimized } }
          : { ...prev, logo: { ...prev.logo, show: true, src: optimized } }
      ));
      toast.success(`${target === 'secondary' ? 'Secondary' : 'Primary'} logo uploaded & optimized.`);
    };
    reader.readAsDataURL(file);
  };

  const insertTokenIntoHeader = (token) => {
    const list = config.headersList || [];
    if (list.length === 0) return;
    const targetId = list.some((h) => h.id === lastFocusedHeaderId) ? lastFocusedHeaderId : list[list.length - 1].id;
    applyConfigChange((prev) => ({
      ...prev,
      headersList: (prev.headersList || []).map((h) =>
        h.id === targetId ? { ...h, text: `${h.text || ''}${h.text && !h.text.endsWith(' ') ? ' ' : ''}${token}` } : h
      )
    }));
  };

  const tokenCtx = useMemo(() => ({
    group: activeGroupKey,
    count: previewRows.length,
    totalRows: processedData.totalFilteredRows,
    date: new Date().toLocaleDateString('en-GB'),
    time: new Date().toLocaleTimeString('en-GB', { hour: '2-digit', minute: '2-digit' }),
    sheet: workbookMeta?.activeSheetName === '__ALL__' ? 'All Sheets' : (workbookMeta?.activeSheetName || activeDataset.fileName || ''),
    title: templateName
  }), [activeGroupKey, previewRows.length, processedData.totalFilteredRows, workbookMeta?.activeSheetName, activeDataset.fileName, templateName]);

  const densityObj = DENSITY_OPTIONS[config.tableTheme?.density] || DENSITY_OPTIONS.normal;
  const pageDims = PAGE_SIZES_MM[config.pageSize] || PAGE_SIZES_MM.A4;
  const paperMaxWidth = config.orientation === 'landscape'
    ? Math.round(pageDims.h * 3.78)
    : Math.round(pageDims.w * 3.78);

  const activeFilterCount = (config.filters || []).filter((f) => f && f.enabled !== false && f.col).length;
  const activeSortCount = (config.sortBy || []).filter((s) => s && s.col).length;

  return (
    <div style={{ display: 'flex', flexDirection: 'column', flex: 1, minHeight: 0, overflow: 'hidden' }}>
      {/* Workspace Sub-Bar */}
      <div
        style={{
          display: 'flex',
          alignItems: 'center',
          justifyContent: 'space-between',
          gap: '10px',
          padding: '7px 16px',
          background: 'var(--surface-subtle)',
          borderBottom: '1px solid var(--line)',
          flexShrink: 0,
          flexWrap: 'wrap'
        }}
      >
        <div style={{ display: 'flex', alignItems: 'center', gap: '8px', flex: '1 1 280px', minWidth: 0 }}>
          <button
            type="button"
            className="button secondary"
            onClick={() => setInspectorOpen((o) => !o)}
            title={inspectorOpen ? 'Hide Inspector' : 'Show Inspector'}
            style={{ padding: '5px 8px', display: 'inline-flex', alignItems: 'center', gap: '5px', fontSize: '11.5px' }}
          >
            {inspectorOpen ? <PanelLeftClose size={14} /> : <PanelLeftOpen size={14} />}
            <span>{inspectorOpen ? 'Hide Controls' : 'Show Controls'}</span>
          </button>

          <input
            type="text"
            value={templateName}
            onChange={(e) => setTemplateName(e.target.value)}
            placeholder="Report Template Name..."
            aria-label="Report template name"
            style={{
              ...inputBaseStyle,
              maxWidth: '280px',
              fontWeight: 700,
              background: 'var(--panel)'
            }}
          />

          <span
            style={{
              display: 'inline-flex',
              alignItems: 'center',
              gap: '4px',
              padding: '3px 8px',
              borderRadius: '999px',
              fontSize: '10.5px',
              fontWeight: 700,
              whiteSpace: 'nowrap',
              background: isDirty
                ? 'rgba(245,158,11,0.14)'
                : templateStorage === 'cloud'
                  ? 'rgba(16,185,129,0.14)'
                  : 'var(--bg)',
              color: isDirty
                ? '#f59e0b'
                : templateStorage === 'cloud'
                  ? '#10b981'
                  : 'var(--muted)',
              border: '1px solid var(--line)'
            }}
            title={cloudConnected ? 'Connected to Supabase Cloud templates' : 'Using local encrypted cache'}
          >
            {templateStorage === 'cloud' && !isDirty ? <Cloud size={11} /> : <HardDrive size={11} />}
            {isDirty ? 'Unsaved' : templateStorage === 'cloud' ? 'Supabase ✓' : 'Draft'}
          </span>

          <div style={{ display: 'inline-flex', gap: '3px' }}>
            <button
              type="button"
              className="button secondary"
              disabled={historyPast.length === 0}
              onClick={handleUndo}
              title="Undo (Ctrl+Z)"
              style={{ padding: '5px 7px' }}
            >
              <Undo2 size={14} />
            </button>
            <button
              type="button"
              className="button secondary"
              disabled={historyFuture.length === 0}
              onClick={handleRedo}
              title="Redo (Ctrl+Shift+Z)"
              style={{ padding: '5px 7px' }}
            >
              <Redo2 size={14} />
            </button>
          </div>
        </div>

        <div style={{ display: 'flex', alignItems: 'center', gap: '6px', flexWrap: 'wrap', position: 'relative' }}>
          {/* Cloud Templates Quick Picker */}
          <div style={{ position: 'relative' }}>
            <button
              type="button"
              className="button secondary"
              onClick={() => { setShowCloudPicker((o) => !o); refreshCloudTemplates(); }}
              style={{ padding: '5px 10px', fontSize: '11.5px', fontWeight: 700, display: 'inline-flex', alignItems: 'center', gap: '5px' }}
              title="Load a saved template from Supabase Cloud"
            >
              <Cloud size={13} color={cloudConnected ? '#10b981' : 'var(--muted)'} />
              Templates ({cloudTemplates.length})
              <ChevronDown size={11} />
            </button>

            {showCloudPicker && (
              <div
                style={{
                  position: 'absolute',
                  right: 0,
                  top: '100%',
                  marginTop: '6px',
                  width: '320px',
                  maxHeight: '380px',
                  display: 'flex',
                  flexDirection: 'column',
                  background: 'var(--panel)',
                  border: '1px solid var(--line)',
                  borderRadius: '10px',
                  boxShadow: '0 14px 36px rgba(0,0,0,0.28)',
                  zIndex: 60,
                  overflow: 'hidden'
                }}
              >
                <div style={{ padding: '8px', borderBottom: '1px solid var(--line)', display: 'flex', gap: '6px', alignItems: 'center' }}>
                  <input
                    type="text"
                    value={cloudSearch}
                    onChange={(e) => setCloudSearch(e.target.value)}
                    placeholder="Filter saved templates..."
                    style={{ ...inputBaseStyle, flex: 1, padding: '4px 8px', fontSize: '11.5px' }}
                  />
                  <button type="button" className="button secondary" onClick={refreshCloudTemplates} title="Refresh" style={{ padding: '4px 6px' }}>
                    <RefreshCw size={12} />
                  </button>
                </div>
                <div style={{ overflowY: 'auto', padding: '6px', display: 'flex', flexDirection: 'column', gap: '4px' }}>
                  {cloudTemplates
                    .filter((t) => !cloudSearch.trim() || String(t.name || '').toLowerCase().includes(cloudSearch.trim().toLowerCase()))
                    .map((tpl) => (
                      <div
                        key={tpl.id || tpl.name}
                        onClick={() => handleApplyCloudTemplate(tpl)}
                        style={{
                          padding: '7px 9px',
                          borderRadius: '7px',
                          border: String(tpl.id) === String(templateId) ? '1.5px solid var(--accent)' : '1px solid var(--line)',
                          background: 'var(--bg)',
                          cursor: 'pointer',
                          display: 'flex',
                          justifyContent: 'space-between',
                          alignItems: 'center',
                          gap: '6px'
                        }}
                      >
                        <div style={{ minWidth: 0, flex: 1 }}>
                          <div style={{ fontSize: '12px', fontWeight: 700, color: 'var(--ink)', overflow: 'hidden', textOverflow: 'ellipsis', whiteSpace: 'nowrap' }}>
                            {tpl.name}
                          </div>
                          <div style={{ fontSize: '10px', color: 'var(--muted)', display: 'flex', alignItems: 'center', gap: '5px' }}>
                            <span>{tpl.category || 'General'}</span>
                            <span>·</span>
                            <span style={{ color: tpl.storage === 'cloud' ? '#10b981' : '#f59e0b', fontWeight: 700 }}>
                              {tpl.storage === 'cloud' ? 'Supabase' : 'Local'}
                            </span>
                          </div>
                        </div>
                        <button
                          type="button"
                          onClick={(e) => handleDeleteCloudTemplateQuick(e, tpl)}
                          title="Delete template"
                          style={{ background: 'none', border: 'none', color: 'var(--danger)', cursor: 'pointer', padding: '3px', boxShadow: 'none' }}
                        >
                          <Trash2 size={12} />
                        </button>
                      </div>
                    ))}
                  {cloudTemplates.length === 0 && (
                    <div style={{ padding: '18px 10px', textAlign: 'center', fontSize: '11.5px', color: 'var(--muted)' }}>
                      No saved templates yet. Click <strong>Save</strong> to store this design in Supabase.
                    </div>
                  )}
                </div>
              </div>
            )}
          </div>

          <input ref={jsonImportRef} type="file" accept=".json" style={{ display: 'none' }} onChange={handleImportJson} />
          <button type="button" className="button secondary" onClick={() => jsonImportRef.current?.click()} title="Import template JSON" style={{ padding: '5px 8px', fontSize: '11.5px', display: 'inline-flex', alignItems: 'center', gap: '4px' }}>
            <Upload size={13} />
          </button>
          <button type="button" className="button secondary" onClick={handleExportJson} title="Export template JSON" style={{ padding: '5px 8px', fontSize: '11.5px', display: 'inline-flex', alignItems: 'center', gap: '4px' }}>
            <Download size={13} /> JSON
          </button>
          <button type="button" className="button secondary" onClick={handleResetTemplate} title="Reset template" style={{ padding: '5px 8px', fontSize: '11.5px', display: 'inline-flex', alignItems: 'center', gap: '4px' }}>
            <RefreshCw size={13} />
          </button>
          <button type="button" className="button secondary" onClick={() => openSaveModal(templateName)} style={{ padding: '5px 10px', fontSize: '11.5px', fontWeight: 700, display: 'inline-flex', alignItems: 'center', gap: '4px' }}>
            Save As
          </button>
          <button type="button" className="button" disabled={isSavingCloud} onClick={handleQuickSave} style={{ padding: '5px 12px', fontSize: '12px', fontWeight: 700, display: 'inline-flex', alignItems: 'center', gap: '5px' }}>
            <Save size={13} /> {isSavingCloud ? 'Saving...' : (templateId && templateStorage === 'cloud' ? 'Update' : 'Save')}
          </button>
        </div>
      </div>

      {/* Main Split Workspace: Collapsible Inspector + Live Canvas */}
      <div style={{ display: 'flex', flex: 1, minHeight: 0, overflow: 'hidden' }}>
        {/* LEFT INSPECTOR */}
        {inspectorOpen && (
          <aside
            style={{
              width: '385px',
              flexShrink: 0,
              background: 'var(--panel)',
              borderRight: '1px solid var(--line)',
              display: 'flex',
              flexDirection: 'column',
              minHeight: 0,
              overflow: 'hidden'
            }}
          >
            {/* 5 Crisp Inspector Tabs */}
            <div
              data-tool-tabs
              style={{
                display: 'grid',
                gridTemplateColumns: 'repeat(5, 1fr)',
                gap: '3px',
                padding: '6px 8px',
                borderBottom: '1px solid var(--line)',
                background: 'var(--surface-subtle)',
                flexShrink: 0
              }}
            >
              {INSPECTOR_TABS.map(({ id, label, icon: Icon }) => {
                const active = activeTab === id;
                const badge = id === 'data' && (activeFilterCount + activeSortCount > 0)
                  ? activeFilterCount + activeSortCount
                  : id === 'columns'
                    ? visibleCols.length
                    : 0;
                return (
                  <button
                    key={id}
                    type="button"
                    aria-pressed={active}
                    onClick={() => setActiveTab(id)}
                    style={{
                      display: 'flex',
                      flexDirection: 'column',
                      alignItems: 'center',
                      justifyContent: 'center',
                      gap: '2px',
                      padding: '6px 2px',
                      borderRadius: '6px',
                      border: 'none',
                      fontSize: '10.5px',
                      fontWeight: 700,
                      cursor: 'pointer',
                      background: active ? 'var(--accent)' : 'transparent',
                      color: active ? '#ffffff' : 'var(--ink)',
                      boxShadow: 'none',
                      position: 'relative'
                    }}
                  >
                    <Icon size={14} />
                    <span>{label}{badge > 0 && id === 'data' ? ` (${badge})` : ''}</span>
                  </button>
                );
              })}
            </div>

            {/* Scrollable Inspector Body */}
            <div style={{ flex: 1, overflowY: 'auto', padding: '12px', display: 'flex', flexDirection: 'column', gap: '12px' }}>
              {/* ============ TAB 1: DATA ============ */}
              {activeTab === 'data' && (
                <>
                  {/* Dropzone */}
                  <div
                    onDragOver={(e) => { e.preventDefault(); setIsDragging(true); }}
                    onDragLeave={(e) => { e.preventDefault(); setIsDragging(false); }}
                    onDrop={handleDrop}
                    onClick={() => dataFileInputRef.current?.click()}
                    style={{
                      padding: '14px 12px',
                      borderRadius: '9px',
                      border: `1.5px dashed ${isDragging ? 'var(--accent)' : 'var(--line)'}`,
                      background: isDragging ? 'var(--accent-soft)' : 'var(--bg)',
                      textAlign: 'center',
                      cursor: 'pointer'
                    }}
                  >
                    <UploadCloud size={22} color="var(--accent)" style={{ marginBottom: '4px' }} />
                    <div style={{ fontSize: '12.5px', fontWeight: 700, color: 'var(--ink)' }}>
                      {usingSampleData ? 'Drop Excel / CSV / ZIP here' : dataset.fileName}
                    </div>
                    <div style={{ fontSize: '11px', color: 'var(--muted)', marginTop: '2px' }}>
                      {usingSampleData
                        ? 'Previewing sample dataset until you upload'
                        : `${dataset.rows.length.toLocaleString()} rows · ${dataset.columns.length} columns (click to replace)`}
                    </div>
                    <input
                      ref={dataFileInputRef}
                      type="file"
                      accept=".xlsx,.xls,.xlsm,.csv,.tsv,.ods,.zip"
                      style={{ display: 'none' }}
                      onChange={(e) => {
                        const f = e.target.files?.[0];
                        if (f && onUploadWorkbookFile) onUploadWorkbookFile(f);
                        e.target.value = '';
                      }}
                    />
                  </div>

                  {/* Quick Data Actions */}
                  <div style={{ display: 'flex', gap: '5px', flexWrap: 'wrap' }}>
                    <button type="button" className="button secondary" onClick={() => setShowPasteModal(true)} style={{ flex: 1, padding: '5px 7px', fontSize: '11px', justifyContent: 'center', display: 'inline-flex', alignItems: 'center', gap: '4px' }}>
                      <ClipboardPaste size={12} /> Paste
                    </button>
                    {!usingSampleData && (
                      <>
                        <input
                          ref={appendInlineInputRef}
                          type="file"
                          multiple
                          accept=".xlsx,.xls,.xlsm,.csv,.tsv,.ods,.zip"
                          style={{ display: 'none' }}
                          onChange={(e) => {
                            if (e.target.files?.length) onAppendWorkbookFiles?.(e.target.files);
                            e.target.value = '';
                          }}
                        />
                        <button type="button" className="button secondary" onClick={() => appendInlineInputRef.current?.click()} style={{ flex: 1, padding: '5px 7px', fontSize: '11px', justifyContent: 'center', display: 'inline-flex', alignItems: 'center', gap: '4px' }} title="Append Year II/III/IV or extra files">
                          <Plus size={12} /> Append
                        </button>
                      </>
                    )}
                    <button type="button" className="button secondary" onClick={() => downloadGuidedExcelTemplate(EXCEL_IMPORT_TEMPLATES.configUniversal)} style={{ flex: 1, padding: '5px 7px', fontSize: '11px', justifyContent: 'center', display: 'inline-flex', alignItems: 'center', gap: '4px' }}>
                      <FileSpreadsheet size={12} /> Sample
                    </button>
                    {!usingSampleData && (
                      <button type="button" className="button danger" onClick={onClearDataset} title="Clear uploaded data" style={{ padding: '5px 8px', fontSize: '11px' }}>
                        <Trash2 size={13} />
                      </button>
                    )}
                  </div>

                  {/* Dataset Health Banner (Duplicate / Blank ID checks) */}
                  {datasetHealth && datasetHealth.idDiagnostics.some((d) => d.duplicateCount > 0 || d.blankCount > 0) && (
                    <div style={{ padding: '8px 10px', borderRadius: '8px', background: 'rgba(245,158,11,0.1)', border: '1px solid rgba(245,158,11,0.35)', fontSize: '11px', display: 'flex', flexDirection: 'column', gap: '4px' }}>
                      <strong style={{ color: '#b45309' }}>Data Quality Check</strong>
                      {datasetHealth.idDiagnostics.filter((d) => d.duplicateCount > 0 || d.blankCount > 0).map((d) => (
                        <div key={d.col} style={{ display: 'flex', justifyContent: 'space-between', alignItems: 'center', gap: '6px' }}>
                          <span style={{ color: 'var(--ink)' }}>
                            <strong>{d.col}</strong>: {d.duplicateCount} dupes{d.blankCount > 0 ? `, ${d.blankCount} blank` : ''}
                          </span>
                          {config.dedupeBy !== d.col && d.duplicateCount > 0 && (
                            <button type="button" onClick={() => applyConfigChange((p) => ({ ...p, dedupeBy: d.col }))} style={{ padding: '1px 6px', fontSize: '10px', fontWeight: 700, borderRadius: '4px', border: '1px solid #d97706', background: 'transparent', color: '#b45309', cursor: 'pointer', boxShadow: 'none' }}>
                              Dedupe
                            </button>
                          )}
                        </div>
                      ))}
                    </div>
                  )}

                  {/* Derived / Classification Fields (shared across pack) */}
                  <DerivedFieldsPanel
                    derivedFields={config.derivedFields || []}
                    sourceColumns={activeDataset.columns}
                    onChange={(nextDerived) => applyConfigChange((p) => ({ ...p, derivedFields: nextDerived }))}
                  />

                  {/* Multi-Sheet & Header Row Controls */}
                  {workbookMeta?.sheets?.length > 0 && (
                    <div style={cardSectionStyle}>
                      <div style={{ display: 'grid', gridTemplateColumns: '1fr 90px', gap: '8px' }}>
                        <div>
                          <label style={labelStyle}>Worksheet</label>
                          <select
                            value={workbookMeta.activeSheetName}
                            onChange={(e) => onSelectSheet?.(e.target.value)}
                            style={inputBaseStyle}
                          >
                            {workbookMeta.sheets.length > 1 && (
                              <option value="__ALL__">All Sheets Combined ({workbookMeta.sheets.length})</option>
                            )}
                            {workbookMeta.sheets.map((s) => (
                              <option key={s.name} value={s.name}>
                                {s.name} ({s.rowCount} rows)
                              </option>
                            ))}
                          </select>
                        </div>
                        <div>
                          <label style={labelStyle}>Header Row</label>
                          <input
                            type="number"
                            min={1}
                            max={20}
                            value={(workbookMeta.headerRowIndex || 0) + 1}
                            onChange={(e) => onChangeHeaderRow?.(Math.max(0, (parseInt(e.target.value, 10) || 1) - 1))}
                            style={{ ...inputBaseStyle, textAlign: 'center' }}
                          />
                        </div>
                      </div>
                    </div>
                  )}

                  {/* Filters */}
                  <div style={cardSectionStyle}>
                    <div style={{ display: 'flex', justifyContent: 'space-between', alignItems: 'center' }}>
                      <span style={{ fontSize: '12px', fontWeight: 800, display: 'inline-flex', alignItems: 'center', gap: '6px' }}>
                        <Filter size={13} color="var(--accent)" /> Row Filters ({(activeSectionViewConfig.filters || []).length})
                      </span>
                      <div style={{ display: 'flex', gap: '4px', alignItems: 'center' }}>
                        {(activeSectionViewConfig.filters || []).length > 1 && (
                          <button
                            type="button"
                            className="button secondary"
                            onClick={() => patchActiveScope((p) => ({ filterMode: p.filterMode === 'OR' ? 'AND' : 'OR' }))}
                            style={{ padding: '2px 7px', fontSize: '10.5px', fontWeight: 800 }}
                          >
                            {activeSectionViewConfig.filterMode === 'OR' ? 'ANY (OR)' : 'ALL (AND)'}
                          </button>
                        )}
                        <button
                          type="button"
                          className="button secondary"
                          onClick={() => patchActiveScope((p) => ({
                            filters: [
                              ...(p.filters || []),
                              { id: `flt_${Date.now()}`, col: sourcePlusDerivedColumns[0] || '', op: 'contains', val: '', val2: '', enabled: true }
                            ]
                          }))}
                          style={{ padding: '3px 8px', fontSize: '11px', display: 'inline-flex', alignItems: 'center', gap: '3px' }}
                        >
                          <Plus size={12} /> Add
                        </button>
                      </div>
                    </div>

                    {(activeSectionViewConfig.filters || []).map((f) => (
                      <div key={f.id} style={{ padding: '8px', borderRadius: '6px', background: 'var(--panel)', border: '1px solid var(--line)', display: 'flex', flexDirection: 'column', gap: '6px' }}>
                        <div style={{ display: 'flex', gap: '5px', alignItems: 'center' }}>
                          <input
                            type="checkbox"
                            checked={f.enabled !== false}
                            onChange={(e) => patchActiveScope((p) => ({
                              filters: (p.filters || []).map((x) => (x.id === f.id ? { ...x, enabled: e.target.checked } : x))
                            }))}
                            style={{ accentColor: 'var(--accent)' }}
                          />
                          <select
                            value={f.col}
                            onChange={(e) => patchActiveScope((p) => ({
                              filters: (p.filters || []).map((x) => (x.id === f.id ? { ...x, col: e.target.value } : x))
                            }))}
                            style={{ ...inputBaseStyle, flex: 1, padding: '4px 6px', fontSize: '11.5px' }}
                          >
                            {sourcePlusDerivedColumns.map((c) => <option key={c} value={c}>{c}</option>)}
                          </select>
                          <button
                            type="button"
                            onClick={() => patchActiveScope((p) => ({ filters: (p.filters || []).filter((x) => x.id !== f.id) }))}
                            style={{ background: 'none', border: 'none', color: 'var(--danger)', cursor: 'pointer', padding: '2px', boxShadow: 'none' }}
                          >
                            <Trash2 size={13} />
                          </button>
                        </div>
                        <div style={{ display: 'flex', gap: '5px' }}>
                          <select
                            value={f.op}
                            onChange={(e) => patchActiveScope((p) => ({
                              filters: (p.filters || []).map((x) => (x.id === f.id ? { ...x, op: e.target.value } : x))
                            }))}
                            style={{ ...inputBaseStyle, width: '130px', padding: '4px 6px', fontSize: '11.5px' }}
                          >
                            {FILTER_OPS.map((op) => <option key={op.value} value={op.value}>{op.label}</option>)}
                          </select>
                          {f.op !== 'is_blank' && f.op !== 'not_blank' && (
                            <input
                              type="text"
                              value={f.val}
                              onChange={(e) => patchActiveScope((p) => ({
                                filters: (p.filters || []).map((x) => (x.id === f.id ? { ...x, val: e.target.value } : x))
                              }))}
                              placeholder={f.op === 'between' ? 'Min' : 'Value...'}
                              style={{ ...inputBaseStyle, flex: 1, padding: '4px 6px', fontSize: '11.5px' }}
                            />
                          )}
                          {f.op === 'between' && (
                            <input
                              type="text"
                              value={f.val2 || ''}
                              onChange={(e) => patchActiveScope((p) => ({
                                filters: (p.filters || []).map((x) => (x.id === f.id ? { ...x, val2: e.target.value } : x))
                              }))}
                              placeholder="Max"
                              style={{ ...inputBaseStyle, width: '65px', padding: '4px 6px', fontSize: '11.5px' }}
                            />
                          )}
                        </div>
                      </div>
                    ))}
                  </div>

                  {/* Multi-Column Sort */}
                  <div style={cardSectionStyle}>
                    <div style={{ display: 'flex', justifyContent: 'space-between', alignItems: 'center' }}>
                      <span style={{ fontSize: '12px', fontWeight: 800 }}>Sort Order ({(activeSectionViewConfig.sortBy || []).length})</span>
                      <button
                        type="button"
                        className="button secondary"
                        onClick={() => patchActiveScope((p) => ({
                          sortBy: [...(p.sortBy || []), { id: `srt_${Date.now()}`, col: availableFields[0] || '', dir: 'asc' }]
                        }))}
                        style={{ padding: '3px 8px', fontSize: '11px', display: 'inline-flex', alignItems: 'center', gap: '3px' }}
                      >
                        <Plus size={12} /> Add
                      </button>
                    </div>
                    {(activeSectionViewConfig.sortBy || []).map((s) => (
                      <div key={s.id} style={{ display: 'flex', gap: '6px', alignItems: 'center' }}>
                        <select
                          value={s.col}
                          onChange={(e) => patchActiveScope((p) => ({
                            sortBy: (p.sortBy || []).map((x) => (x.id === s.id ? { ...x, col: e.target.value } : x))
                          }))}
                          style={{ ...inputBaseStyle, flex: 1, padding: '4px 6px', fontSize: '11.5px' }}
                        >
                          {availableFields.map((c) => <option key={c} value={c}>{c}</option>)}
                        </select>
                        <select
                          value={s.dir}
                          onChange={(e) => patchActiveScope((p) => ({
                            sortBy: (p.sortBy || []).map((x) => (x.id === s.id ? { ...x, dir: e.target.value } : x))
                          }))}
                          style={{ ...inputBaseStyle, width: '90px', padding: '4px 6px', fontSize: '11.5px' }}
                        >
                          <option value="asc">Asc ↑</option>
                          <option value="desc">Desc ↓</option>
                        </select>
                        <button
                          type="button"
                          onClick={() => patchActiveScope((p) => ({ sortBy: (p.sortBy || []).filter((x) => x.id !== s.id) }))}
                          style={{ background: 'none', border: 'none', color: 'var(--danger)', cursor: 'pointer', padding: '2px', boxShadow: 'none' }}
                        >
                          <Trash2 size={13} />
                        </button>
                      </div>
                    ))}
                  </div>

                  {/* Deduplicate */}
                  <div style={cardSectionStyle}>
                    <label style={labelStyle}>Remove Duplicate Rows</label>
                    <select
                      value={config.dedupeBy || ''}
                      onChange={(e) => applyConfigChange((p) => ({ ...p, dedupeBy: e.target.value }))}
                      style={inputBaseStyle}
                    >
                      <option value="">Keep all rows</option>
                      <option value="__ROW__">Exact duplicate full rows</option>
                      {sourcePlusDerivedColumns.map((c) => <option key={c} value={c}>Unique by: {c}</option>)}
                    </select>
                  </div>

                  {/* Advanced 2D Cross-Tab & Multi-Breakdown Pivot Engine */}
                  <AdvancedPivotPanel
                    pivot={activeSectionViewConfig.pivot || {}}
                    sourceColumns={sourcePlusDerivedColumns}
                    onChange={(nextPivot) => patchActiveScope({ pivot: nextPivot })}
                  />

                  {/* Secondary Lookup Join & Capacity / Target Variance */}
                  <LookupJoinPanel
                    lookupJoin={activeSectionViewConfig.lookupJoin || {}}
                    sourceColumns={processedData.effectiveColumns || sourcePlusDerivedColumns}
                    sourceRows={activeDataset.rows}
                    lookupDataset={lookupDataset}
                    matchStats={processedData.lookupMatchStats}
                    onChange={(nextLookup) => patchActiveScope({ lookupJoin: nextLookup })}
                    onUploadLookupFile={onLoadLookupFile}
                    onUpdateLookupDataset={onUpdateLookupDataset}
                    onClearLookupDataset={() => {
                      onClearLookupDataset?.();
                      patchActiveScope((p) => ({ lookupJoin: { ...(p.lookupJoin || {}), inlineRows: [], inlineColumns: [] } }));
                    }}
                  />
                </>
              )}

              {/* ============ TAB 2: COLUMNS ============ */}
              {activeTab === 'columns' && (
                <>
                  <div style={{ display: 'flex', justifyContent: 'space-between', alignItems: 'center', gap: '6px', position: 'relative' }}>
                    <button
                      type="button"
                      className="button secondary"
                      onClick={handleSyncAllColumns}
                      style={{ flex: 1, padding: '6px 8px', fontSize: '11.5px', justifyContent: 'center', display: 'inline-flex', alignItems: 'center', gap: '5px' }}
                    >
                      <RefreshCw size={12} /> Sync Excel Cols
                    </button>
                    <button
                      type="button"
                      className="button"
                      onClick={() => setShowAddColMenu((o) => !o)}
                      style={{ flex: 1, padding: '6px 10px', fontSize: '11.5px', justifyContent: 'center', display: 'inline-flex', alignItems: 'center', gap: '4px' }}
                    >
                      <Plus size={13} /> Add Column <ChevronDown size={12} />
                    </button>

                    {showAddColMenu && (
                      <div
                        style={{
                          position: 'absolute',
                          top: '100%',
                          right: 0,
                          marginTop: '4px',
                          width: '210px',
                          background: 'var(--panel)',
                          border: '1px solid var(--line)',
                          borderRadius: '8px',
                          boxShadow: '0 10px 28px rgba(0,0,0,0.2)',
                          zIndex: 40,
                          padding: '4px',
                          display: 'flex',
                          flexDirection: 'column',
                          gap: '2px'
                        }}
                      >
                        {[
                          { kind: 'field', label: 'Excel Column' },
                          { kind: 'formula', label: 'Calculated Formula (+,−,×,÷,%)' },
                          { kind: 'combine', label: 'Combine Columns' },
                          { kind: 'date_part', label: 'Date Part (Day/Month/Year)' },
                          { kind: 'slNo', label: 'Serial No (1, 2, 3...)' },
                          { kind: 'static', label: 'Static Text' },
                          { kind: 'blank', label: 'Signature / Blank Box' }
                        ].map((opt) => (
                          <button
                            key={opt.kind}
                            type="button"
                            onClick={() => addColumnByKind(opt.kind)}
                            style={{
                              textAlign: 'left',
                              padding: '7px 10px',
                              borderRadius: '6px',
                              border: 'none',
                              background: 'transparent',
                              color: 'var(--ink)',
                              fontSize: '12px',
                              fontWeight: 600,
                              cursor: 'pointer',
                              boxShadow: 'none'
                            }}
                          >
                            {opt.label}
                          </button>
                        ))}
                      </div>
                    )}
                  </div>

                  {/* Column Search & Wide-Sheet Helpers */}
                  {effectiveTableColumns.length > 10 && (
                    <div style={{ display: 'flex', gap: '5px', alignItems: 'center' }}>
                      <input
                        type="text"
                        value={columnSearch}
                        onChange={(e) => setColumnSearch(e.target.value)}
                        placeholder={`Search ${effectiveTableColumns.length} columns...`}
                        style={{ ...inputBaseStyle, flex: 1, padding: '4px 8px', fontSize: '11.5px' }}
                      />
                      <button
                        type="button"
                        className="button secondary"
                        onClick={() => applyConfigChange((p) => ({ ...p, tableColumns: (p.tableColumns || []).map((c) => ({ ...c, visible: true })) }))}
                        style={{ padding: '4px 7px', fontSize: '10.5px', whiteSpace: 'nowrap' }}
                        title="Show all columns"
                      >
                        All
                      </button>
                      <button
                        type="button"
                        className="button secondary"
                        onClick={() => applyConfigChange((p) => ({ ...p, tableColumns: (p.tableColumns || []).map((c, i) => ({ ...c, visible: i < 12 })) }))}
                        style={{ padding: '4px 7px', fontSize: '10.5px', whiteSpace: 'nowrap' }}
                        title="Show only first 12 columns"
                      >
                        Top 12
                      </button>
                    </div>
                  )}

                  {/* Column Cards */}
                  <div style={{ display: 'flex', flexDirection: 'column', gap: '7px' }}>
                    {effectiveTableColumns
                      .filter((c) => !columnSearch.trim() || String(c.label || '').toLowerCase().includes(columnSearch.trim().toLowerCase()))
                      .map((col, idx) => {
                      const isExpanded = expandedColId === col.id;
                      const isVisible = col.visible !== false;
                      return (
                        <div
                          key={col.id}
                          style={{
                            borderRadius: '8px',
                            border: '1px solid var(--line)',
                            background: 'var(--bg)',
                            opacity: isVisible ? 1 : 0.62,
                            overflow: 'hidden'
                          }}
                        >
                          <div
                            style={{
                              display: 'flex',
                              alignItems: 'center',
                              gap: '6px',
                              padding: '7px 8px',
                              cursor: 'pointer'
                            }}
                            onClick={() => setExpandedColId(isExpanded ? null : col.id)}
                          >
                            <button
                              type="button"
                              onClick={(e) => { e.stopPropagation(); updateColumn(col.id, { visible: !isVisible }); }}
                              title={isVisible ? 'Hide column' : 'Show column'}
                              style={{ background: 'none', border: 'none', color: isVisible ? 'var(--accent)' : 'var(--muted)', cursor: 'pointer', padding: '2px', boxShadow: 'none' }}
                            >
                              {isVisible ? <Eye size={13} /> : <EyeOff size={13} />}
                            </button>
                            <div style={{ flex: 1, minWidth: 0 }}>
                              <div style={{ fontSize: '12px', fontWeight: 700, color: 'var(--ink)', overflow: 'hidden', textOverflow: 'ellipsis', whiteSpace: 'nowrap' }}>
                                {col.label || '(Untitled)'}
                              </div>
                              <div style={{ fontSize: '10px', color: 'var(--muted)' }}>
                                {col.kind}{col.summary && col.summary !== 'none' ? ` · ${col.summary.toUpperCase()}` : ''}
                              </div>
                            </div>
                            <button type="button" disabled={idx === 0} onClick={(e) => { e.stopPropagation(); moveColumn(idx, -1); }} style={{ background: 'none', border: 'none', color: idx === 0 ? 'var(--line)' : 'var(--muted)', cursor: idx === 0 ? 'default' : 'pointer', padding: '2px', boxShadow: 'none' }}>
                              <ArrowUp size={12} />
                            </button>
                            <button type="button" disabled={idx === config.tableColumns.length - 1} onClick={(e) => { e.stopPropagation(); moveColumn(idx, 1); }} style={{ background: 'none', border: 'none', color: idx === config.tableColumns.length - 1 ? 'var(--line)' : 'var(--muted)', cursor: idx === config.tableColumns.length - 1 ? 'default' : 'pointer', padding: '2px', boxShadow: 'none' }}>
                              <ArrowDown size={12} />
                            </button>
                            <button type="button" onClick={(e) => { e.stopPropagation(); duplicateColumn(col); }} title="Duplicate" style={{ background: 'none', border: 'none', color: 'var(--muted)', cursor: 'pointer', padding: '2px', boxShadow: 'none' }}>
                              <Copy size={12} />
                            </button>
                            <button type="button" onClick={(e) => { e.stopPropagation(); removeColumn(col.id); }} title="Remove" style={{ background: 'none', border: 'none', color: 'var(--danger)', cursor: 'pointer', padding: '2px', boxShadow: 'none' }}>
                              <Trash2 size={12} />
                            </button>
                          </div>

                          {isExpanded && (
                            <div style={{ padding: '10px', borderTop: '1px solid var(--line)', background: 'var(--panel)', display: 'flex', flexDirection: 'column', gap: '8px' }}>
                              <div>
                                <label style={labelStyle}>Header Label</label>
                                <input type="text" value={col.label || ''} onChange={(e) => updateColumn(col.id, { label: e.target.value })} style={{ ...inputBaseStyle, fontWeight: 700 }} />
                              </div>

                              {(col.kind === 'field' || col.kind === 'date_part') && (
                                <div>
                                  <label style={labelStyle}>Source Column</label>
                                  <select value={col.field || ''} onChange={(e) => updateColumn(col.id, { field: e.target.value })} style={inputBaseStyle}>
                                    {availableFields.map((c) => <option key={c} value={c}>{c}</option>)}
                                  </select>
                                </div>
                              )}

                              {col.kind === 'date_part' && (
                                <div>
                                  <label style={labelStyle}>Date Part</label>
                                  <select value={col.datePart || 'formatted_date'} onChange={(e) => updateColumn(col.id, { datePart: e.target.value })} style={inputBaseStyle}>
                                    <option value="formatted_date">DD/MM/YYYY</option>
                                    <option value="day_of_week">Day of Week</option>
                                    <option value="day_of_month">Day Number</option>
                                    <option value="month">Month Name</option>
                                    <option value="year">Year</option>
                                  </select>
                                </div>
                              )}

                              {col.kind === 'static' && (
                                <div>
                                  <label style={labelStyle}>Static Text</label>
                                  <input type="text" value={col.staticText || ''} onChange={(e) => updateColumn(col.id, { staticText: e.target.value })} style={inputBaseStyle} />
                                </div>
                              )}

                              {col.kind === 'combine' && (
                                <div style={{ display: 'flex', flexDirection: 'column', gap: '6px' }}>
                                  <div style={{ display: 'grid', gridTemplateColumns: '1fr 1fr', gap: '6px' }}>
                                    <div>
                                      <label style={labelStyle}>Col 1</label>
                                      <select value={col.combineCols?.[0] || ''} onChange={(e) => {
                                        const arr = [...(col.combineCols || [])];
                                        arr[0] = e.target.value;
                                        updateColumn(col.id, { combineCols: arr });
                                      }} style={inputBaseStyle}>
                                        {availableFields.map((c) => <option key={c} value={c}>{c}</option>)}
                                      </select>
                                    </div>
                                    <div>
                                      <label style={labelStyle}>Col 2</label>
                                      <select value={col.combineCols?.[1] || ''} onChange={(e) => {
                                        const arr = [...(col.combineCols || [])];
                                        arr[1] = e.target.value;
                                        updateColumn(col.id, { combineCols: arr });
                                      }} style={inputBaseStyle}>
                                        <option value="">-- None --</option>
                                        {availableFields.map((c) => <option key={c} value={c}>{c}</option>)}
                                      </select>
                                    </div>
                                  </div>
                                  <div style={{ display: 'grid', gridTemplateColumns: '1fr 1fr 1fr', gap: '5px' }}>
                                    <input type="text" placeholder="Prefix" value={col.prefix || ''} onChange={(e) => updateColumn(col.id, { prefix: e.target.value })} style={inputBaseStyle} />
                                    <input type="text" placeholder="Sep" value={col.separator ?? ' - '} onChange={(e) => updateColumn(col.id, { separator: e.target.value })} style={inputBaseStyle} />
                                    <input type="text" placeholder="Suffix" value={col.suffix || ''} onChange={(e) => updateColumn(col.id, { suffix: e.target.value })} style={inputBaseStyle} />
                                  </div>
                                </div>
                              )}

                              {col.kind === 'formula' && (
                                <div style={{ display: 'flex', flexDirection: 'column', gap: '6px' }}>
                                  <div style={{ display: 'grid', gridTemplateColumns: '1fr 90px', gap: '6px' }}>
                                    <select value={col.colA || ''} onChange={(e) => updateColumn(col.id, { colA: e.target.value })} style={inputBaseStyle}>
                                      {availableFields.map((c) => <option key={c} value={c}>{c}</option>)}
                                    </select>
                                    <select value={col.formulaOp || 'ADD'} onChange={(e) => updateColumn(col.id, { formulaOp: e.target.value })} style={inputBaseStyle}>
                                      <option value="ADD">+</option>
                                      <option value="SUBTRACT">−</option>
                                      <option value="MULTIPLY">×</option>
                                      <option value="DIVIDE">÷</option>
                                      <option value="PERCENT">%</option>
                                    </select>
                                  </div>
                                  <div style={{ display: 'grid', gridTemplateColumns: '1fr 80px', gap: '6px' }}>
                                    <select value={col.colB || ''} onChange={(e) => updateColumn(col.id, { colB: e.target.value })} style={inputBaseStyle}>
                                      <option value="">Use Constant</option>
                                      {availableFields.map((c) => <option key={c} value={c}>{c}</option>)}
                                    </select>
                                    {!col.colB && (
                                      <input type="number" placeholder="Num" value={col.constantVal ?? ''} onChange={(e) => updateColumn(col.id, { constantVal: e.target.value })} style={inputBaseStyle} />
                                    )}
                                  </div>
                                </div>
                              )}

                              <div style={{ display: 'grid', gridTemplateColumns: '1fr 1fr', gap: '6px' }}>
                                <div>
                                  <label style={labelStyle}>Format</label>
                                  <select value={col.format || 'auto'} onChange={(e) => updateColumn(col.id, { format: e.target.value })} style={inputBaseStyle}>
                                    {FORMAT_OPTIONS.map((o) => <option key={o.value} value={o.value}>{o.label}</option>)}
                                  </select>
                                </div>
                                <div>
                                  <label style={labelStyle}>Footer Total</label>
                                  <select value={col.summary || 'none'} onChange={(e) => updateColumn(col.id, { summary: e.target.value })} style={inputBaseStyle}>
                                    {SUMMARY_OPTIONS.map((o) => <option key={o.value} value={o.value}>{o.label}</option>)}
                                  </select>
                                </div>
                              </div>

                              <div style={{ display: 'flex', alignItems: 'center', justifyContent: 'space-between', gap: '8px', flexWrap: 'wrap' }}>
                                <div style={{ display: 'flex', gap: '3px' }}>
                                  {['left', 'center', 'right'].map((al) => (
                                    <button
                                      key={al}
                                      type="button"
                                      onClick={() => updateColumn(col.id, { align: al })}
                                      style={{
                                        padding: '4px 7px',
                                        borderRadius: '5px',
                                        border: '1px solid var(--line)',
                                        background: col.align === al ? 'var(--accent)' : 'var(--bg)',
                                        color: col.align === al ? '#fff' : 'var(--ink)',
                                        cursor: 'pointer',
                                        boxShadow: 'none'
                                      }}
                                    >
                                      {al === 'left' ? <AlignLeft size={12} /> : al === 'center' ? <AlignCenter size={12} /> : <AlignRight size={12} />}
                                    </button>
                                  ))}
                                </div>
                                <div style={{ display: 'flex', alignItems: 'center', gap: '4px' }}>
                                  <span style={{ fontSize: '11px', color: 'var(--muted)' }}>W:</span>
                                  <input
                                    type="number"
                                    min={8}
                                    max={120}
                                    value={col.width || 25}
                                    onChange={(e) => updateColumn(col.id, { width: parseInt(e.target.value, 10) || 25 })}
                                    style={{ ...inputBaseStyle, width: '50px', padding: '3px 5px', textAlign: 'center' }}
                                  />
                                </div>
                                <label style={{ display: 'inline-flex', alignItems: 'center', gap: '4px', fontSize: '11.5px', fontWeight: 600, cursor: 'pointer' }}>
                                  <input type="checkbox" checked={Boolean(col.bold)} onChange={(e) => updateColumn(col.id, { bold: e.target.checked })} style={{ accentColor: 'var(--accent)' }} />
                                  Bold
                                </label>
                              </div>
                            </div>
                          )}
                        </div>
                      );
                    })}
                  </div>

                  {/* Conditional Highlight Rules */}
                  <div style={cardSectionStyle}>
                    <div style={{ display: 'flex', justifyContent: 'space-between', alignItems: 'center' }}>
                      <span style={{ fontSize: '12px', fontWeight: 800, display: 'inline-flex', alignItems: 'center', gap: '5px' }}>
                        <Sparkles size={13} color="var(--accent)" /> Conditional Highlights ({(config.conditionalRules || []).length})
                      </span>
                      <button
                        type="button"
                        className="button secondary"
                        onClick={() => applyConfigChange((p) => ({
                          ...p,
                          conditionalRules: [
                            ...(p.conditionalRules || []),
                            { id: `cr_${Date.now()}`, colId: '*', op: 'equals', val: '', preset: 'red', enabled: true }
                          ]
                        }))}
                        style={{ padding: '2px 8px', fontSize: '11px' }}
                      >
                        + Rule
                      </button>
                    </div>
                    {(config.conditionalRules || []).map((rule) => (
                      <div key={rule.id} style={{ display: 'flex', flexDirection: 'column', gap: '5px', padding: '7px', borderRadius: '6px', background: 'var(--panel)', border: '1px solid var(--line)' }}>
                        <div style={{ display: 'flex', gap: '4px', alignItems: 'center' }}>
                          <select
                            value={rule.colId}
                            onChange={(e) => applyConfigChange((p) => ({
                              ...p,
                              conditionalRules: p.conditionalRules.map((x) => (x.id === rule.id ? { ...x, colId: e.target.value } : x))
                            }))}
                            style={{ ...inputBaseStyle, flex: 1, padding: '4px', fontSize: '11px' }}
                          >
                            <option value="*">Any Column</option>
                            {(config.tableColumns || []).map((c) => <option key={c.id} value={c.id}>{c.label}</option>)}
                          </select>
                          <select
                            value={rule.preset}
                            onChange={(e) => applyConfigChange((p) => ({
                              ...p,
                              conditionalRules: p.conditionalRules.map((x) => (x.id === rule.id ? { ...x, preset: e.target.value } : x))
                            }))}
                            style={{ ...inputBaseStyle, width: '92px', padding: '4px', fontSize: '11px' }}
                          >
                            {Object.values(CONDITIONAL_STYLE_PRESETS).map((pr) => (
                              <option key={pr.id} value={pr.id}>{pr.label}</option>
                            ))}
                          </select>
                          <button type="button" onClick={() => applyConfigChange((p) => ({ ...p, conditionalRules: p.conditionalRules.filter((x) => x.id !== rule.id) }))} style={{ background: 'none', border: 'none', color: 'var(--danger)', cursor: 'pointer', padding: '2px', boxShadow: 'none' }}>
                            <Trash2 size={12} />
                          </button>
                        </div>
                        <div style={{ display: 'flex', gap: '4px' }}>
                          <select
                            value={rule.op}
                            onChange={(e) => applyConfigChange((p) => ({
                              ...p,
                              conditionalRules: p.conditionalRules.map((x) => (x.id === rule.id ? { ...x, op: e.target.value } : x))
                            }))}
                            style={{ ...inputBaseStyle, width: '90px', padding: '4px', fontSize: '11px' }}
                          >
                            {COND_OPS.map((o) => <option key={o.value} value={o.value}>{o.label}</option>)}
                          </select>
                          {rule.op !== 'is_blank' && (
                            <input
                              type="text"
                              value={rule.val}
                              onChange={(e) => applyConfigChange((p) => ({
                                ...p,
                                conditionalRules: p.conditionalRules.map((x) => (x.id === rule.id ? { ...x, val: e.target.value } : x))
                              }))}
                              placeholder="Match value (e.g. Rejected)"
                              style={{ ...inputBaseStyle, flex: 1, padding: '4px 6px', fontSize: '11px' }}
                            />
                          )}
                        </div>
                      </div>
                    ))}
                  </div>
                </>
              )}

              {/* ============ TAB 3: STYLE & PAGE ============ */}
              {activeTab === 'style' && (
                <>
                  {/* Theme Presets */}
                  <div style={cardSectionStyle}>
                    <label style={labelStyle}>Visual Theme Preset</label>
                    <div style={{ display: 'grid', gridTemplateColumns: '1fr 1fr', gap: '7px' }}>
                      {Object.values(REPORT_THEME_PRESETS).map((preset) => {
                        const selected = config.tableTheme?.preset === preset.id;
                        return (
                          <button
                            key={preset.id}
                            type="button"
                            onClick={() => applyConfigChange((p) => ({
                              ...p,
                              tableTheme: { ...preset, preset: preset.id }
                            }))}
                            style={{
                              display: 'flex',
                              flexDirection: 'column',
                              gap: '6px',
                              padding: '8px',
                              borderRadius: '7px',
                              border: selected ? '2px solid var(--accent)' : '1px solid var(--line)',
                              background: 'var(--panel)',
                              color: 'var(--ink)',
                              cursor: 'pointer',
                              textAlign: 'left',
                              boxShadow: 'none'
                            }}
                          >
                            <div style={{ display: 'flex', height: '14px', borderRadius: '4px', overflow: 'hidden', border: '1px solid var(--line)' }}>
                              <span style={{ flex: 2, background: preset.headerBg }} />
                              <span style={{ flex: 1, background: preset.accentColor }} />
                              <span style={{ flex: 1, background: preset.zebraBg }} />
                            </div>
                            <span style={{ fontSize: '11px', fontWeight: 700 }}>{preset.name}</span>
                          </button>
                        );
                      })}
                    </div>
                  </div>

                  {/* Page Setup */}
                  <div style={cardSectionStyle}>
                    <label style={labelStyle}>Page Setup</label>
                    <div style={{ display: 'grid', gridTemplateColumns: '1fr 1fr', gap: '8px' }}>
                      <div>
                        <span style={{ fontSize: '10.5px', color: 'var(--muted)' }}>Size</span>
                        <select value={config.pageSize} onChange={(e) => applyConfigChange((p) => ({ ...p, pageSize: e.target.value }))} style={inputBaseStyle}>
                          {Object.entries(PAGE_SIZES_MM).map(([k, v]) => <option key={k} value={k}>{v.label}</option>)}
                        </select>
                      </div>
                      <div>
                        <span style={{ fontSize: '10.5px', color: 'var(--muted)' }}>Margins</span>
                        <select value={config.margins || 'normal'} onChange={(e) => applyConfigChange((p) => ({ ...p, margins: e.target.value }))} style={inputBaseStyle}>
                          <option value="compact">Compact (10 mm)</option>
                          <option value="normal">Normal (14 mm)</option>
                          <option value="wide">Wide (18 mm)</option>
                        </select>
                      </div>
                    </div>

                    <div style={{ display: 'grid', gridTemplateColumns: '1fr 1fr', gap: '6px' }}>
                      {['portrait', 'landscape'].map((ori) => (
                        <button
                          key={ori}
                          type="button"
                          onClick={() => applyConfigChange((p) => ({ ...p, orientation: ori }))}
                          style={{
                            padding: '7px',
                            borderRadius: '6px',
                            border: config.orientation === ori ? '2px solid var(--accent)' : '1px solid var(--line)',
                            background: config.orientation === ori ? 'var(--accent-soft)' : 'var(--panel)',
                            color: config.orientation === ori ? 'var(--accent)' : 'var(--ink)',
                            fontSize: '12px',
                            fontWeight: 700,
                            textTransform: 'capitalize',
                            cursor: 'pointer',
                            boxShadow: 'none'
                          }}
                        >
                          {ori}
                        </button>
                      ))}
                    </div>

                    <label style={{ display: 'flex', alignItems: 'center', gap: '7px', fontSize: '12px', fontWeight: 600, cursor: 'pointer' }}>
                      <input type="checkbox" checked={config.autoFitColumns !== false} onChange={(e) => applyConfigChange((p) => ({ ...p, autoFitColumns: e.target.checked }))} style={{ accentColor: 'var(--accent)' }} />
                      Auto-fit columns to PDF page width
                    </label>
                  </div>

                  {/* Table Appearance */}
                  <div style={cardSectionStyle}>
                    <label style={labelStyle}>Table Appearance</label>
                    <div style={{ display: 'grid', gridTemplateColumns: '1fr 1fr', gap: '8px' }}>
                      <div>
                        <span style={{ fontSize: '10.5px', color: 'var(--muted)' }}>Row Density</span>
                        <select value={config.tableTheme?.density || 'normal'} onChange={(e) => applyConfigChange((p) => ({ ...p, tableTheme: { ...p.tableTheme, density: e.target.value } }))} style={inputBaseStyle}>
                          <option value="compact">Compact</option>
                          <option value="normal">Normal</option>
                          <option value="spacious">Spacious</option>
                        </select>
                      </div>
                      <div>
                        <span style={{ fontSize: '10.5px', color: 'var(--muted)' }}>Borders</span>
                        <select value={config.tableTheme?.borderStyle || 'grid'} onChange={(e) => applyConfigChange((p) => ({ ...p, tableTheme: { ...p.tableTheme, borderStyle: e.target.value } }))} style={inputBaseStyle}>
                          <option value="grid">Full Grid</option>
                          <option value="horizontal">Horizontal Lines</option>
                          <option value="minimal">Minimal</option>
                        </select>
                      </div>
                    </div>

                    <div style={{ display: 'grid', gridTemplateColumns: '1fr 1fr', gap: '8px' }}>
                      <div>
                        <span style={{ fontSize: '10.5px', color: 'var(--muted)' }}>Font Size (pt)</span>
                        <input
                          type="number"
                          min={6.5}
                          max={13}
                          step={0.5}
                          value={config.tableTheme?.fontSize || 8.5}
                          onChange={(e) => applyConfigChange((p) => ({ ...p, tableTheme: { ...p.tableTheme, fontSize: parseFloat(e.target.value) || 8.5 } }))}
                          style={inputBaseStyle}
                        />
                      </div>
                      <label style={{ display: 'flex', alignItems: 'center', gap: '7px', fontSize: '12px', fontWeight: 600, cursor: 'pointer', paddingTop: '14px' }}>
                        <input type="checkbox" checked={config.tableTheme?.zebra !== false} onChange={(e) => applyConfigChange((p) => ({ ...p, tableTheme: { ...p.tableTheme, zebra: e.target.checked } }))} style={{ accentColor: 'var(--accent)' }} />
                        Zebra Stripes
                      </label>
                    </div>

                    <div style={{ display: 'grid', gridTemplateColumns: 'repeat(2, 1fr)', gap: '8px' }}>
                      {[
                        { key: 'headerBg', label: 'Header Bg' },
                        { key: 'headerColor', label: 'Header Text' },
                        { key: 'borderColor', label: 'Borders' },
                        { key: 'zebraBg', label: 'Alt Row' },
                        { key: 'accentColor', label: 'Accent' }
                      ].map(({ key, label }) => (
                        <label key={key} style={{ display: 'flex', alignItems: 'center', justifyContent: 'space-between', fontSize: '11.5px', fontWeight: 600, padding: '4px 6px', borderRadius: '6px', background: 'var(--panel)', border: '1px solid var(--line)' }}>
                          <span>{label}</span>
                          <input
                            type="color"
                            value={config.tableTheme?.[key] || '#0f172a'}
                            onChange={(e) => applyConfigChange((p) => ({ ...p, tableTheme: { ...p.tableTheme, [key]: e.target.value, preset: 'custom' } }))}
                            style={{ width: '24px', height: '20px', border: 'none', background: 'transparent', cursor: 'pointer', padding: 0 }}
                          />
                        </label>
                      ))}
                    </div>
                  </div>
                </>
              )}

              {/* ============ TAB 4: HEADER & FOOTER ============ */}
              {activeTab === 'header' && (
                <>
                  {/* Dual Logo / Letterhead Branding */}
                  <div style={cardSectionStyle}>
                    <label style={{ display: 'flex', alignItems: 'center', gap: '8px', cursor: 'pointer', fontSize: '12.5px', fontWeight: 800 }}>
                      <input type="checkbox" checked={Boolean(config.logo?.show)} onChange={(e) => applyConfigChange((p) => ({ ...p, logo: { ...p.logo, show: e.target.checked, src: p.logo?.src || logoBase64 } }))} style={{ accentColor: 'var(--accent)' }} />
                      Primary Logo (PDF &amp; Excel)
                    </label>
                    {config.logo?.show && (
                      <div style={{ display: 'flex', flexDirection: 'column', gap: '7px' }}>
                        <div style={{ display: 'flex', gap: '5px', flexWrap: 'wrap' }}>
                          <button type="button" className="button secondary" onClick={() => logoInputRef.current?.click()} style={{ flex: 1, padding: '5px 8px', fontSize: '11px', display: 'inline-flex', justifyContent: 'center', alignItems: 'center', gap: '4px' }}>
                            <ImageIcon size={12} /> Upload
                          </button>
                          <button type="button" className="button secondary" onClick={() => applyConfigChange((p) => ({ ...p, logo: { ...p.logo, src: logoBase64 } }))} style={{ padding: '5px 7px', fontSize: '10.5px' }}>
                            Crest
                          </button>
                          <button type="button" className="button secondary" onClick={() => applyConfigChange((p) => ({ ...p, logo: { ...p.logo, src: emblemBase64 } }))} style={{ padding: '5px 7px', fontSize: '10.5px' }}>
                            Emblem
                          </button>
                          <input ref={logoInputRef} type="file" accept="image/*" style={{ display: 'none' }} onChange={(e) => handleLogoUpload(e, 'primary')} />
                        </div>
                        <div style={{ display: 'flex', justifyContent: 'space-between', alignItems: 'center', gap: '6px' }}>
                          <div style={{ display: 'flex', gap: '3px' }}>
                            {['left', 'center', 'right'].map((pos) => (
                              <button
                                key={pos}
                                type="button"
                                onClick={() => applyConfigChange((p) => ({ ...p, logo: { ...p.logo, position: pos } }))}
                                style={{
                                  padding: '3px 7px',
                                  fontSize: '10.5px',
                                  textTransform: 'capitalize',
                                  borderRadius: '5px',
                                  border: '1px solid var(--line)',
                                  background: config.logo?.position === pos ? 'var(--accent)' : 'var(--panel)',
                                  color: config.logo?.position === pos ? '#fff' : 'var(--ink)',
                                  cursor: 'pointer',
                                  boxShadow: 'none'
                                }}
                              >
                                {pos}
                              </button>
                            ))}
                          </div>
                          <div style={{ display: 'flex', alignItems: 'center', gap: '5px' }}>
                            <input type="range" min={10} max={36} value={config.logo?.width || 16} onChange={(e) => applyConfigChange((p) => ({ ...p, logo: { ...p.logo, width: parseInt(e.target.value, 10) } }))} style={{ width: '68px' }} />
                            <span style={{ fontSize: '10.5px', color: 'var(--muted)', fontWeight: 700 }}>{config.logo?.width || 16}mm</span>
                          </div>
                        </div>
                      </div>
                    )}

                    <div style={{ borderTop: '1px solid var(--line)', paddingTop: '8px', display: 'flex', flexDirection: 'column', gap: '7px' }}>
                      <label style={{ display: 'flex', alignItems: 'center', gap: '8px', cursor: 'pointer', fontSize: '12px', fontWeight: 700 }}>
                        <input type="checkbox" checked={Boolean(config.secondaryLogo?.show)} onChange={(e) => applyConfigChange((p) => ({ ...p, secondaryLogo: { ...(p.secondaryLogo || { width: 16 }), show: e.target.checked, src: p.secondaryLogo?.src || emblemBase64 } }))} style={{ accentColor: 'var(--accent)' }} />
                        Secondary Logo (Right Side)
                      </label>
                      {config.secondaryLogo?.show && (
                        <>
                          <div style={{ display: 'flex', gap: '5px' }}>
                            <button type="button" className="button secondary" onClick={() => secondaryLogoInputRef.current?.click()} style={{ flex: 1, padding: '4px 8px', fontSize: '11px', display: 'inline-flex', justifyContent: 'center', alignItems: 'center', gap: '4px' }}>
                              <ImageIcon size={12} /> Upload Right
                            </button>
                            <button type="button" className="button secondary" onClick={() => applyConfigChange((p) => ({ ...p, secondaryLogo: { ...p.secondaryLogo, src: logoBase64 } }))} style={{ padding: '4px 7px', fontSize: '10.5px' }}>
                              Crest
                            </button>
                            <button type="button" className="button secondary" onClick={() => applyConfigChange((p) => ({ ...p, secondaryLogo: { ...p.secondaryLogo, src: emblemBase64 } }))} style={{ padding: '4px 7px', fontSize: '10.5px' }}>
                              Emblem
                            </button>
                            <input ref={secondaryLogoInputRef} type="file" accept="image/*" style={{ display: 'none' }} onChange={(e) => handleLogoUpload(e, 'secondary')} />
                          </div>
                          <div style={{ display: 'flex', alignItems: 'center', justifyContent: 'space-between' }}>
                            <span style={{ fontSize: '10.5px', color: 'var(--muted)', fontWeight: 600 }}>Right logo size</span>
                            <div style={{ display: 'flex', alignItems: 'center', gap: '5px' }}>
                              <input type="range" min={10} max={36} value={config.secondaryLogo?.width || 16} onChange={(e) => applyConfigChange((p) => ({ ...p, secondaryLogo: { ...p.secondaryLogo, width: parseInt(e.target.value, 10) } }))} style={{ width: '78px' }} />
                              <span style={{ fontSize: '10.5px', color: 'var(--muted)', fontWeight: 700 }}>{config.secondaryLogo?.width || 16}mm</span>
                            </div>
                          </div>
                        </>
                      )}
                    </div>

                    <div style={{ borderTop: '1px solid var(--line)', paddingTop: '8px' }}>
                      <label style={labelStyle}>Letterhead Style</label>
                      <select
                        value={config.headerStyle || 'accent_line'}
                        onChange={(e) => applyConfigChange((p) => ({ ...p, headerStyle: e.target.value, showHeaderDivider: e.target.value !== 'none' }))}
                        style={inputBaseStyle}
                      >
                        <option value="accent_line">Accent Single Line</option>
                        <option value="double_rule">Official Double Rule</option>
                        <option value="banner_box">Tinted Header Banner</option>
                        <option value="none">Clean (No Rule)</option>
                      </select>
                    </div>
                  </div>

                  {/* Header Lines */}
                  <div style={cardSectionStyle}>
                    <div style={{ display: 'flex', justifyContent: 'space-between', alignItems: 'center' }}>
                      <span style={{ fontSize: '12px', fontWeight: 800 }}>Header Lines ({(config.headersList || []).length})</span>
                      <button
                        type="button"
                        className="button secondary"
                        onClick={() => applyConfigChange((p) => ({
                          ...p,
                          headersList: [
                            ...(p.headersList || []),
                            { id: `h_${Date.now()}`, text: 'New Header Line', size: 10, bold: false, italic: false, align: 'center', color: '#334155', font: 'helvetica' }
                          ]
                        }))}
                        style={{ padding: '2px 8px', fontSize: '11px' }}
                      >
                        + Line
                      </button>
                    </div>

                    <div style={{ display: 'flex', alignItems: 'center', gap: '4px', flexWrap: 'wrap' }}>
                      <span style={{ fontSize: '10px', color: 'var(--muted)', fontWeight: 700 }}>Insert token:</span>
                      {TOKEN_CHIPS.map((tc) => (
                        <button
                          key={tc.token}
                          type="button"
                          onClick={() => insertTokenIntoHeader(tc.token)}
                          style={{
                            padding: '2px 6px',
                            borderRadius: '4px',
                            border: '1px solid var(--line)',
                            background: 'var(--accent-soft)',
                            color: 'var(--accent)',
                            fontSize: '10px',
                            fontWeight: 700,
                            cursor: 'pointer',
                            boxShadow: 'none'
                          }}
                        >
                          +{tc.label}
                        </button>
                      ))}
                    </div>

                    {(config.headersList || []).map((h, idx) => (
                      <div key={h.id} style={{ padding: '8px', borderRadius: '6px', background: 'var(--panel)', border: '1px solid var(--line)', display: 'flex', flexDirection: 'column', gap: '6px' }}>
                        <div style={{ display: 'flex', justifyContent: 'space-between', alignItems: 'center' }}>
                          <span style={{ fontSize: '10px', fontWeight: 700, color: 'var(--muted)' }}>LINE {idx + 1}</span>
                          <div style={{ display: 'flex', gap: '2px' }}>
                            <button type="button" disabled={idx === 0} onClick={() => applyConfigChange((p) => {
                              const arr = [...p.headersList];
                              [arr[idx], arr[idx - 1]] = [arr[idx - 1], arr[idx]];
                              return { ...p, headersList: arr };
                            })} style={{ background: 'none', border: 'none', color: 'var(--muted)', cursor: 'pointer', padding: '2px', boxShadow: 'none' }}><ArrowUp size={12} /></button>
                            <button type="button" disabled={idx === config.headersList.length - 1} onClick={() => applyConfigChange((p) => {
                              const arr = [...p.headersList];
                              [arr[idx], arr[idx + 1]] = [arr[idx + 1], arr[idx]];
                              return { ...p, headersList: arr };
                            })} style={{ background: 'none', border: 'none', color: 'var(--muted)', cursor: 'pointer', padding: '2px', boxShadow: 'none' }}><ArrowDown size={12} /></button>
                            <button type="button" onClick={() => applyConfigChange((p) => ({ ...p, headersList: p.headersList.filter((x) => x.id !== h.id) }))} style={{ background: 'none', border: 'none', color: 'var(--danger)', cursor: 'pointer', padding: '2px', boxShadow: 'none' }}><Trash2 size={12} /></button>
                          </div>
                        </div>
                        <input
                          type="text"
                          value={h.text || ''}
                          onFocus={() => setLastFocusedHeaderId(h.id)}
                          onChange={(e) => applyConfigChange((p) => ({
                            ...p,
                            headersList: p.headersList.map((x) => (x.id === h.id ? { ...x, text: e.target.value } : x))
                          }))}
                          style={{ ...inputBaseStyle, fontWeight: h.bold ? 700 : 400, fontStyle: h.italic ? 'italic' : 'normal' }}
                        />
                        <div style={{ display: 'flex', alignItems: 'center', justifyContent: 'space-between', gap: '4px', flexWrap: 'wrap' }}>
                          <input type="number" min={7} max={28} value={h.size || 11} onChange={(e) => applyConfigChange((p) => ({ ...p, headersList: p.headersList.map((x) => (x.id === h.id ? { ...x, size: parseFloat(e.target.value) || 11 } : x)) }))} style={{ ...inputBaseStyle, width: '48px', padding: '3px 4px', textAlign: 'center', fontSize: '11px' }} />
                          <input type="color" value={h.color || '#0f172a'} onChange={(e) => applyConfigChange((p) => ({ ...p, headersList: p.headersList.map((x) => (x.id === h.id ? { ...x, color: e.target.value } : x)) }))} style={{ width: '24px', height: '22px', border: 'none', background: 'transparent', cursor: 'pointer', padding: 0 }} />
                          <div style={{ display: 'flex', gap: '2px' }}>
                            <button type="button" onClick={() => applyConfigChange((p) => ({ ...p, headersList: p.headersList.map((x) => (x.id === h.id ? { ...x, bold: !x.bold } : x)) }))} style={{ padding: '3px 5px', borderRadius: '4px', border: '1px solid var(--line)', background: h.bold ? 'var(--accent)' : 'var(--bg)', color: h.bold ? '#fff' : 'var(--ink)', cursor: 'pointer', boxShadow: 'none' }}><Bold size={11} /></button>
                            <button type="button" onClick={() => applyConfigChange((p) => ({ ...p, headersList: p.headersList.map((x) => (x.id === h.id ? { ...x, italic: !x.italic } : x)) }))} style={{ padding: '3px 5px', borderRadius: '4px', border: '1px solid var(--line)', background: h.italic ? 'var(--accent)' : 'var(--bg)', color: h.italic ? '#fff' : 'var(--ink)', cursor: 'pointer', boxShadow: 'none' }}><Italic size={11} /></button>
                          </div>
                          <div style={{ display: 'flex', gap: '2px' }}>
                            {['left', 'center', 'right'].map((al) => (
                              <button key={al} type="button" onClick={() => applyConfigChange((p) => ({ ...p, headersList: p.headersList.map((x) => (x.id === h.id ? { ...x, align: al } : x)) }))} style={{ padding: '3px 5px', borderRadius: '4px', border: '1px solid var(--line)', background: (h.align || 'center') === al ? 'var(--accent)' : 'var(--bg)', color: (h.align || 'center') === al ? '#fff' : 'var(--ink)', cursor: 'pointer', boxShadow: 'none' }}>
                                {al === 'left' ? <AlignLeft size={11} /> : al === 'center' ? <AlignCenter size={11} /> : <AlignRight size={11} />}
                              </button>
                            ))}
                          </div>
                        </div>
                      </div>
                    ))}

                    <label style={{ display: 'flex', alignItems: 'center', gap: '7px', fontSize: '12px', fontWeight: 600, cursor: 'pointer' }}>
                      <input type="checkbox" checked={config.showHeaderDivider !== false} onChange={(e) => applyConfigChange((p) => ({ ...p, showHeaderDivider: e.target.checked }))} style={{ accentColor: 'var(--accent)' }} />
                      Accent divider line under header
                    </label>
                  </div>

                  {/* Metadata Key-Value Info Strip */}
                  <div style={cardSectionStyle}>
                    <label style={{ display: 'flex', alignItems: 'center', gap: '8px', cursor: 'pointer', fontSize: '12.5px', fontWeight: 800 }}>
                      <input type="checkbox" checked={Boolean(config.metaFields?.show)} onChange={(e) => applyConfigChange((p) => ({ ...p, metaFields: { ...(p.metaFields || { items: [] }), show: e.target.checked } }))} style={{ accentColor: 'var(--accent)' }} />
                      Metadata Info Strip
                    </label>
                    {config.metaFields?.show && (
                      <div style={{ display: 'flex', flexDirection: 'column', gap: '6px' }}>
                        {(config.metaFields.items || []).map((it) => (
                          <div key={it.id} style={{ display: 'grid', gridTemplateColumns: '92px 1fr 22px', gap: '4px', alignItems: 'center' }}>
                            <input
                              type="text"
                              value={it.label || ''}
                              placeholder="Label"
                              onChange={(e) => applyConfigChange((p) => ({
                                ...p,
                                metaFields: { ...p.metaFields, items: p.metaFields.items.map((x) => (x.id === it.id ? { ...x, label: e.target.value } : x)) }
                              }))}
                              style={{ ...inputBaseStyle, padding: '4px 6px', fontSize: '11px', fontWeight: 700 }}
                            />
                            <input
                              type="text"
                              value={it.value || ''}
                              placeholder="Value or {{date}}"
                              onChange={(e) => applyConfigChange((p) => ({
                                ...p,
                                metaFields: { ...p.metaFields, items: p.metaFields.items.map((x) => (x.id === it.id ? { ...x, value: e.target.value } : x)) }
                              }))}
                              style={{ ...inputBaseStyle, padding: '4px 6px', fontSize: '11px' }}
                            />
                            <button type="button" onClick={() => applyConfigChange((p) => ({ ...p, metaFields: { ...p.metaFields, items: p.metaFields.items.filter((x) => x.id !== it.id) } }))} style={{ background: 'none', border: 'none', color: 'var(--danger)', cursor: 'pointer', padding: '2px', boxShadow: 'none' }}>
                              <Trash2 size={12} />
                            </button>
                          </div>
                        ))}
                        <button type="button" className="button secondary" onClick={() => applyConfigChange((p) => ({ ...p, metaFields: { ...p.metaFields, items: [...(p.metaFields?.items || []), { id: `m_${Date.now()}`, label: 'Field', value: '' }] } }))} style={{ padding: '4px 8px', fontSize: '11px' }}>
                          + Add Metadata Field
                        </button>
                      </div>
                    )}
                  </div>

                  {/* Rich Narrative Blocks */}
                  <div style={cardSectionStyle}>
                    <label style={{ display: 'flex', alignItems: 'center', gap: '8px', cursor: 'pointer', fontSize: '12.5px', fontWeight: 800 }}>
                      <input type="checkbox" checked={Boolean(config.narrative?.showIntro)} onChange={(e) => applyConfigChange((p) => ({ ...p, narrative: { ...(p.narrative || {}), showIntro: e.target.checked } }))} style={{ accentColor: 'var(--accent)' }} />
                      Intro / Executive Summary
                    </label>
                    {config.narrative?.showIntro && (
                      <div style={{ display: 'flex', flexDirection: 'column', gap: '6px' }}>
                        <input
                          type="text"
                          value={config.narrative.introTitle || ''}
                          placeholder="Section Title"
                          onChange={(e) => applyConfigChange((p) => ({ ...p, narrative: { ...p.narrative, introTitle: e.target.value } }))}
                          style={{ ...inputBaseStyle, fontWeight: 700, padding: '4px 7px' }}
                        />
                        <div style={{ display: 'flex', gap: '4px', flexWrap: 'wrap' }}>
                          {[
                            { lbl: '+ Heading', txt: '\n## Heading' },
                            { lbl: '+ Bold', txt: ' **bold**' },
                            { lbl: '+ Bullet', txt: '\n- Point' },
                            { lbl: '+ Count', txt: ' {{count}}' }
                          ].map((b) => (
                            <button
                              key={b.lbl}
                              type="button"
                              onClick={() => applyConfigChange((p) => ({ ...p, narrative: { ...p.narrative, introText: `${p.narrative?.introText || ''}${b.txt}` } }))}
                              style={{ padding: '2px 6px', fontSize: '10px', fontWeight: 700, borderRadius: '4px', border: '1px solid var(--line)', background: 'var(--panel)', color: 'var(--ink)', cursor: 'pointer', boxShadow: 'none' }}
                            >
                              {b.lbl}
                            </button>
                          ))}
                        </div>
                        <textarea
                          rows={3}
                          value={config.narrative.introText || ''}
                          placeholder="Add context above the table. Supports ## Heading, - Bullet, **bold**, *italic*, {{count}}, {{date}}."
                          onChange={(e) => applyConfigChange((p) => ({ ...p, narrative: { ...p.narrative, introText: e.target.value } }))}
                          style={{ ...inputBaseStyle, fontSize: '11.5px', resize: 'vertical' }}
                        />
                        <label style={{ display: 'flex', alignItems: 'center', gap: '6px', fontSize: '11.5px', fontWeight: 600, cursor: 'pointer' }}>
                          <input type="checkbox" checked={Boolean(config.narrative.introBoxed)} onChange={(e) => applyConfigChange((p) => ({ ...p, narrative: { ...p.narrative, introBoxed: e.target.checked } }))} style={{ accentColor: 'var(--accent)' }} />
                          Display as boxed callout
                        </label>
                      </div>
                    )}

                    <div style={{ borderTop: '1px solid var(--line)', paddingTop: '8px', display: 'flex', flexDirection: 'column', gap: '6px' }}>
                      <label style={{ display: 'flex', alignItems: 'center', gap: '8px', cursor: 'pointer', fontSize: '12px', fontWeight: 700 }}>
                        <input type="checkbox" checked={Boolean(config.narrative?.showOutro)} onChange={(e) => applyConfigChange((p) => ({ ...p, narrative: { ...(p.narrative || {}), showOutro: e.target.checked } }))} style={{ accentColor: 'var(--accent)' }} />
                        Closing Notes / Remarks
                      </label>
                      {config.narrative?.showOutro && (
                        <>
                          <input
                            type="text"
                            value={config.narrative.outroTitle || ''}
                            placeholder="Closing Title"
                            onChange={(e) => applyConfigChange((p) => ({ ...p, narrative: { ...p.narrative, outroTitle: e.target.value } }))}
                            style={{ ...inputBaseStyle, fontWeight: 700, padding: '4px 7px' }}
                          />
                          <textarea
                            rows={3}
                            value={config.narrative.outroText || ''}
                            placeholder="Add disclaimers, instructions, or remarks below the table..."
                            onChange={(e) => applyConfigChange((p) => ({ ...p, narrative: { ...p.narrative, outroText: e.target.value } }))}
                            style={{ ...inputBaseStyle, fontSize: '11.5px', resize: 'vertical' }}
                          />
                          <label style={{ display: 'flex', alignItems: 'center', gap: '6px', fontSize: '11.5px', fontWeight: 600, cursor: 'pointer' }}>
                            <input type="checkbox" checked={Boolean(config.narrative.outroBoxed)} onChange={(e) => applyConfigChange((p) => ({ ...p, narrative: { ...p.narrative, outroBoxed: e.target.checked } }))} style={{ accentColor: 'var(--accent)' }} />
                            Display as boxed callout
                          </label>
                        </>
                      )}
                    </div>
                  </div>

                  {/* Diagonal Watermark */}
                  <div style={cardSectionStyle}>
                    <label style={{ display: 'flex', alignItems: 'center', gap: '8px', cursor: 'pointer', fontSize: '12.5px', fontWeight: 800 }}>
                      <input type="checkbox" checked={Boolean(config.watermark?.show)} onChange={(e) => applyConfigChange((p) => ({ ...p, watermark: { ...(p.watermark || { text: 'CONFIDENTIAL', opacity: 0.12, color: '#64748b' }), show: e.target.checked } }))} style={{ accentColor: 'var(--accent)' }} />
                      Document Watermark (PDF &amp; Preview)
                    </label>
                    {config.watermark?.show && (
                      <div style={{ display: 'flex', flexDirection: 'column', gap: '6px' }}>
                        <div style={{ display: 'flex', gap: '4px', flexWrap: 'wrap' }}>
                          {['CONFIDENTIAL', 'DRAFT', 'APPROVED', 'OFFICIAL'].map((preset) => (
                            <button
                              key={preset}
                              type="button"
                              onClick={() => applyConfigChange((p) => ({ ...p, watermark: { ...p.watermark, text: preset } }))}
                              style={{
                                padding: '2px 6px', fontSize: '10px', fontWeight: 700, borderRadius: '4px', border: '1px solid var(--line)', cursor: 'pointer', boxShadow: 'none',
                                background: config.watermark?.text === preset ? 'var(--accent)' : 'var(--panel)',
                                color: config.watermark?.text === preset ? '#fff' : 'var(--ink)'
                              }}
                            >
                              {preset}
                            </button>
                          ))}
                        </div>
                        <div style={{ display: 'flex', gap: '6px', alignItems: 'center' }}>
                          <input
                            type="text"
                            value={config.watermark.text || ''}
                            onChange={(e) => applyConfigChange((p) => ({ ...p, watermark: { ...p.watermark, text: e.target.value } }))}
                            placeholder="Watermark text..."
                            style={{ ...inputBaseStyle, flex: 1, padding: '4px 7px' }}
                          />
                          <input
                            type="color"
                            value={config.watermark.color || '#64748b'}
                            onChange={(e) => applyConfigChange((p) => ({ ...p, watermark: { ...p.watermark, color: e.target.value } }))}
                            style={{ width: '26px', height: '24px', border: 'none', background: 'transparent', cursor: 'pointer', padding: 0 }}
                          />
                        </div>
                        <div style={{ display: 'flex', justifyContent: 'space-between', alignItems: 'center' }}>
                          <span style={{ fontSize: '10.5px', color: 'var(--muted)', fontWeight: 600 }}>Opacity</span>
                          <div style={{ display: 'flex', alignItems: 'center', gap: '6px' }}>
                            <input
                              type="range"
                              min={5}
                              max={30}
                              value={Math.round((config.watermark.opacity ?? 0.12) * 100)}
                              onChange={(e) => applyConfigChange((p) => ({ ...p, watermark: { ...p.watermark, opacity: parseInt(e.target.value, 10) / 100 } }))}
                              style={{ width: '90px' }}
                            />
                            <span style={{ fontSize: '10.5px', fontWeight: 700, color: 'var(--muted)' }}>{Math.round((config.watermark.opacity ?? 0.12) * 100)}%</span>
                          </div>
                        </div>
                      </div>
                    )}
                  </div>

                  {/* KPI Cards */}
                  <div style={cardSectionStyle}>
                    <label style={{ display: 'flex', alignItems: 'center', gap: '8px', cursor: 'pointer', fontSize: '12.5px', fontWeight: 800 }}>
                      <input type="checkbox" checked={Boolean(config.kpiCards?.show)} onChange={(e) => applyConfigChange((p) => ({ ...p, kpiCards: { ...(p.kpiCards || {}), show: e.target.checked } }))} style={{ accentColor: 'var(--accent)' }} />
                      Show KPI Summary Strip
                    </label>
                    {config.kpiCards?.show && (
                      <div style={{ fontSize: '11px', color: 'var(--muted)', lineHeight: 1.4 }}>
                        Automatically displays Total Records, Group Count, and up to 2 summed numeric columns in Preview, PDF &amp; Excel.
                      </div>
                    )}
                  </div>

                  {/* Footer */}
                  <div style={cardSectionStyle}>
                    <label style={{ display: 'flex', alignItems: 'center', gap: '8px', cursor: 'pointer', fontSize: '12.5px', fontWeight: 800 }}>
                      <input type="checkbox" checked={config.footer?.show !== false} onChange={(e) => applyConfigChange((p) => ({ ...p, footer: { ...(p.footer || {}), show: e.target.checked } }))} style={{ accentColor: 'var(--accent)' }} />
                      Repeating Page Footer
                    </label>
                    {config.footer?.show !== false && (
                      <div style={{ display: 'flex', flexDirection: 'column', gap: '6px' }}>
                        <input
                          type="text"
                          value={config.footer?.leftText || ''}
                          onChange={(e) => applyConfigChange((p) => ({ ...p, footer: { ...p.footer, leftText: e.target.value } }))}
                          placeholder="Left footer note (supports {{date}}, {{group}})"
                          style={inputBaseStyle}
                        />
                        <div style={{ display: 'flex', gap: '12px', fontSize: '11.5px', fontWeight: 600 }}>
                          <label style={{ display: 'inline-flex', alignItems: 'center', gap: '5px', cursor: 'pointer' }}>
                            <input type="checkbox" checked={config.footer?.showDate !== false} onChange={(e) => applyConfigChange((p) => ({ ...p, footer: { ...p.footer, showDate: e.target.checked } }))} style={{ accentColor: 'var(--accent)' }} />
                            Timestamp
                          </label>
                          <label style={{ display: 'inline-flex', alignItems: 'center', gap: '5px', cursor: 'pointer' }}>
                            <input type="checkbox" checked={config.footer?.showPageNumbers !== false} onChange={(e) => applyConfigChange((p) => ({ ...p, footer: { ...p.footer, showPageNumbers: e.target.checked } }))} style={{ accentColor: 'var(--accent)' }} />
                            Page X of Y
                          </label>
                        </div>
                      </div>
                    )}
                  </div>

                  {/* Signature Block */}
                  <div style={cardSectionStyle}>
                    <label style={{ display: 'flex', alignItems: 'center', gap: '8px', cursor: 'pointer', fontSize: '12.5px', fontWeight: 800 }}>
                      <input type="checkbox" checked={Boolean(config.signatures?.show)} onChange={(e) => applyConfigChange((p) => ({ ...p, signatures: { ...(p.signatures || { labels: ['Prepared By', 'Verified By', 'Approved By'] }), show: e.target.checked } }))} style={{ accentColor: 'var(--accent)' }} />
                      Show Signature Block
                    </label>
                    {config.signatures?.show && (
                      <div style={{ display: 'flex', flexDirection: 'column', gap: '6px' }}>
                        {(config.signatures.labels || []).map((lbl, i) => (
                          <div key={i} style={{ display: 'flex', gap: '5px' }}>
                            <input
                              type="text"
                              value={lbl}
                              onChange={(e) => applyConfigChange((p) => {
                                const next = [...(p.signatures.labels || [])];
                                next[i] = e.target.value;
                                return { ...p, signatures: { ...p.signatures, labels: next } };
                              })}
                              style={{ ...inputBaseStyle, padding: '4px 7px', fontSize: '12px' }}
                            />
                            <button type="button" onClick={() => applyConfigChange((p) => ({ ...p, signatures: { ...p.signatures, labels: p.signatures.labels.filter((_, idx) => idx !== i) } }))} style={{ background: 'none', border: 'none', color: 'var(--danger)', cursor: 'pointer', padding: '2px', boxShadow: 'none' }}>
                              <Trash2 size={12} />
                            </button>
                          </div>
                        ))}
                        {(config.signatures.labels || []).length < 4 && (
                          <button type="button" className="button secondary" onClick={() => applyConfigChange((p) => ({ ...p, signatures: { ...p.signatures, labels: [...(p.signatures.labels || []), 'Signature'] } }))} style={{ padding: '4px 8px', fontSize: '11px' }}>
                            + Add Signatory
                          </button>
                        )}
                      </div>
                    )}
                  </div>
                </>
              )}

              {/* ============ TAB 5: GROUP & SPLIT ============ */}
              {activeTab === 'group' && (
                <>
                  <div style={cardSectionStyle}>
                    <div>
                      <label style={labelStyle}>Group Records By</label>
                      <select
                        value={config.groupBy || 'none'}
                        onChange={(e) => {
                          applyConfigChange((p) => ({ ...p, groupBy: e.target.value }));
                          setActiveGroupIndex(0);
                        }}
                        style={inputBaseStyle}
                      >
                        <option value="none">No Grouping (Single Table)</option>
                        {availableFields.map((c) => <option key={c} value={c}>Group by: {c}</option>)}
                      </select>
                    </div>

                    {config.groupBy && config.groupBy !== 'none' && (
                      <>
                        <div>
                          <label style={labelStyle}>Group Order</label>
                          <select value={config.groupSort || 'asc'} onChange={(e) => applyConfigChange((p) => ({ ...p, groupSort: e.target.value }))} style={inputBaseStyle}>
                            <option value="asc">Alphabetical (A → Z)</option>
                            <option value="desc">Reverse (Z → A)</option>
                            <option value="count_desc">Largest Groups First</option>
                          </select>
                        </div>

                        <label style={{ display: 'flex', alignItems: 'center', gap: '7px', fontSize: '12px', fontWeight: 600, cursor: 'pointer' }}>
                          <input type="checkbox" checked={config.showGroupBanner !== false} onChange={(e) => applyConfigChange((p) => ({ ...p, showGroupBanner: e.target.checked }))} style={{ accentColor: 'var(--accent)' }} />
                          Show Group Header Banner
                        </label>

                        <label style={{ display: 'flex', alignItems: 'center', gap: '7px', fontSize: '12px', fontWeight: 600, cursor: 'pointer' }}>
                          <input type="checkbox" checked={config.pageBreakPerGroup !== false} onChange={(e) => applyConfigChange((p) => ({ ...p, pageBreakPerGroup: e.target.checked }))} style={{ accentColor: 'var(--accent)' }} />
                          PDF: Start new page per group
                        </label>
                      </>
                    )}
                  </div>

                  <div style={cardSectionStyle}>
                    <label style={labelStyle}>Excel (.xlsx) Export Layout</label>
                    <select
                      value={config.excelGroupMode || 'separate_sheets'}
                      onChange={(e) => applyConfigChange((p) => ({ ...p, excelGroupMode: e.target.value }))}
                      style={inputBaseStyle}
                    >
                      <option value="separate_sheets">Separate Tab per Group (+ Overview)</option>
                      <option value="single_sheet">Single Stacked Sheet w/ Subtotals</option>
                      <option value="active_group">Active Group Only</option>
                    </select>

                    {config.groupBy !== 'none' && config.excelGroupMode === 'separate_sheets' && (
                      <label style={{ display: 'flex', alignItems: 'center', gap: '7px', fontSize: '12px', fontWeight: 600, cursor: 'pointer' }}>
                        <input type="checkbox" checked={config.includeSummarySheet !== false} onChange={(e) => applyConfigChange((p) => ({ ...p, includeSummarySheet: e.target.checked }))} style={{ accentColor: 'var(--accent)' }} />
                        Include Overview Summary_Index tab
                      </label>
                    )}
                  </div>

                  <div style={cardSectionStyle}>
                    <label style={{ display: 'flex', alignItems: 'center', gap: '7px', fontSize: '12px', fontWeight: 600, cursor: 'pointer' }}>
                      <input type="checkbox" checked={config.showTotalCount !== false} onChange={(e) => applyConfigChange((p) => ({ ...p, showTotalCount: e.target.checked }))} style={{ accentColor: 'var(--accent)' }} />
                      Show Total Record Count below table
                    </label>
                  </div>
                </>
              )}
            </div>
          </aside>
        )}

        {/* RIGHT LIVE CANVAS */}
        <section style={{ flex: 1, minWidth: 0, display: 'flex', flexDirection: 'column', overflow: 'hidden', background: 'var(--bg)' }}>
          {/* Multi-Section Report Pack Bar */}
          <ReportSectionsBar
            sections={config.sections || []}
            activeSectionIdx={safeSectionIdx}
            sectionResults={packResults}
            looksLikeEnrolmentData={enrolmentSchema.looksLikeEnrolmentData}
            onSelectSection={(idx) => { setActiveSectionIdx(idx); setActiveGroupIndex(0); }}
            onEnterPackMode={handleEnterPackMode}
            onAutoBuildEnrolmentPack={handleAutoBuildEnrolmentPack}
            onAddSection={handleAddSection}
            onUpdateSection={handleUpdateSection}
            onDuplicateSection={handleDuplicateSection}
            onMoveSection={handleMoveSection}
            onDeleteSection={handleDeleteSection}
            onExitPackMode={handleExitPackMode}
          />

          {/* Sticky Preview & Export Toolbar */}
          <div
            style={{
              display: 'flex',
              alignItems: 'center',
              justifyContent: 'space-between',
              gap: '10px',
              padding: '8px 16px',
              background: 'var(--panel)',
              borderBottom: '1px solid var(--line)',
              flexShrink: 0,
              flexWrap: 'wrap'
            }}
          >
            {/* Left: Preview Mode, Quick Search & Group Nav */}
            <div style={{ display: 'flex', alignItems: 'center', gap: '8px', flexWrap: 'wrap' }}>
              <div style={{ display: 'inline-flex', padding: '2px', background: 'var(--bg)', border: '1px solid var(--line)', borderRadius: '7px', gap: '2px' }}>
                <button
                  type="button"
                  onClick={() => setPreviewMode('paper')}
                  style={{
                    display: 'inline-flex', alignItems: 'center', gap: '4px', padding: '4px 9px', borderRadius: '5px', border: 'none', fontSize: '11.5px', fontWeight: 700, cursor: 'pointer',
                    background: previewMode === 'paper' ? 'var(--accent)' : 'transparent',
                    color: previewMode === 'paper' ? '#fff' : 'var(--ink)', boxShadow: 'none'
                  }}
                >
                  <FileText size={12} /> Print
                </button>
                <button
                  type="button"
                  onClick={() => setPreviewMode('grid')}
                  style={{
                    display: 'inline-flex', alignItems: 'center', gap: '4px', padding: '4px 9px', borderRadius: '5px', border: 'none', fontSize: '11.5px', fontWeight: 700, cursor: 'pointer',
                    background: previewMode === 'grid' ? 'var(--accent)' : 'transparent',
                    color: previewMode === 'grid' ? '#fff' : 'var(--ink)', boxShadow: 'none'
                  }}
                >
                  <Table2 size={12} /> Grid
                </button>
              </div>

              <div style={{ position: 'relative', display: 'inline-flex', alignItems: 'center' }}>
                <Search size={13} style={{ position: 'absolute', left: '8px', color: 'var(--muted)', pointerEvents: 'none' }} />
                <input
                  type="text"
                  value={previewSearch}
                  onChange={(e) => setPreviewSearch(e.target.value)}
                  placeholder="Search preview..."
                  style={{ ...inputBaseStyle, width: '150px', padding: '4px 22px 4px 26px', fontSize: '11.5px' }}
                />
                {previewSearch && (
                  <button type="button" onClick={() => setPreviewSearch('')} style={{ position: 'absolute', right: '4px', background: 'none', border: 'none', color: 'var(--muted)', cursor: 'pointer', padding: '2px', boxShadow: 'none' }}>
                    <X size={12} />
                  </button>
                )}
              </div>

              {isGrouped && processedData.groupKeys.length > 0 && (
                <div style={{ display: 'inline-flex', alignItems: 'center', gap: '4px' }}>
                  <button type="button" className="button secondary" disabled={safeGroupIdx <= 0} onClick={() => setActiveGroupIndex((i) => Math.max(0, i - 1))} style={{ padding: '4px 6px' }}>
                    <ChevronLeft size={14} />
                  </button>
                  <select
                    value={safeGroupIdx}
                    onChange={(e) => setActiveGroupIndex(parseInt(e.target.value, 10) || 0)}
                    style={{ ...inputBaseStyle, width: 'auto', maxWidth: '190px', padding: '4px 8px', fontSize: '11.5px', fontWeight: 700 }}
                  >
                    {processedData.groupKeys.map((g, i) => (
                      <option key={g} value={i}>{g} ({processedData.groups[g].length})</option>
                    ))}
                  </select>
                  <button type="button" className="button secondary" disabled={safeGroupIdx >= processedData.groupKeys.length - 1} onClick={() => setActiveGroupIndex((i) => Math.min(processedData.groupKeys.length - 1, i + 1))} style={{ padding: '4px 6px' }}>
                    <ChevronRight size={14} />
                  </button>
                </div>
              )}

              <span style={{ fontSize: '11px', fontWeight: 700, color: 'var(--muted)' }}>
                {previewRows.length.toLocaleString()} / {processedData.totalSourceRows.toLocaleString()} rows · {visibleCols.length} cols
              </span>
            </div>

            {/* Right: Export Actions */}
            <div style={{ display: 'flex', alignItems: 'center', gap: '6px', flexWrap: 'wrap', position: 'relative' }}>
              <button
                type="button"
                className="button"
                disabled={isExporting}
                onClick={handleExportXlsx}
                style={{ padding: '6px 11px', fontSize: '12px', fontWeight: 700, background: '#107c41', borderColor: '#107c41', display: 'inline-flex', alignItems: 'center', gap: '5px' }}
                title={isPackMode ? 'Download all pack sections as separate styled Excel tabs in one workbook' : 'Download styled Excel workbook (.xlsx) with formulas, merged headers, freeze panes & print titles'}
              >
                <FileSpreadsheet size={14} /> {isPackMode ? `Excel Pack (${packResults.length})` : 'Excel (.xlsx)'}
              </button>

              <button
                type="button"
                className="button"
                disabled={isExporting}
                onClick={() => handleExportPdf(isPackMode ? 'pack' : (isGrouped ? 'active' : 'all'))}
                style={{ padding: '6px 11px', fontSize: '12px', fontWeight: 700, display: 'inline-flex', alignItems: 'center', gap: '5px' }}
                title="Download formatted vector PDF"
              >
                <Download size={14} /> {isPackMode ? `PDF Pack (${packResults.length})` : (isGrouped ? 'Page PDF' : 'PDF')}
              </button>

              {isPackMode && (
                <button
                  type="button"
                  className="button secondary"
                  disabled={isExporting}
                  onClick={() => handleExportPdf('all')}
                  style={{ padding: '6px 10px', fontSize: '12px', fontWeight: 700, display: 'inline-flex', alignItems: 'center', gap: '4px' }}
                >
                  <FileText size={13} /> Section PDF
                </button>
              )}

              {!isPackMode && isGrouped && (
                <button
                  type="button"
                  className="button secondary"
                  disabled={isExporting}
                  onClick={() => handleExportPdf('all')}
                  style={{ padding: '6px 10px', fontSize: '12px', fontWeight: 700, display: 'inline-flex', alignItems: 'center', gap: '4px' }}
                >
                  <FileText size={13} /> Master PDF
                </button>
              )}

              <button type="button" className="button secondary" onClick={handleExportCsv} style={{ padding: '6px 9px', fontSize: '12px', display: 'inline-flex', alignItems: 'center', gap: '4px' }}>
                CSV
              </button>

              <div style={{ position: 'relative' }}>
                <button
                  type="button"
                  className="button secondary"
                  disabled={isExporting}
                  onClick={() => setShowZipMenu((o) => !o)}
                  style={{ padding: '6px 9px', fontSize: '12px', display: 'inline-flex', alignItems: 'center', gap: '4px' }}
                >
                  <Archive size={13} /> ZIP <ChevronDown size={11} />
                </button>
                {showZipMenu && (
                  <div style={{ position: 'absolute', right: 0, top: '100%', marginTop: '4px', width: '175px', background: 'var(--panel)', border: '1px solid var(--line)', borderRadius: '8px', boxShadow: '0 10px 28px rgba(0,0,0,0.2)', zIndex: 40, padding: '4px', display: 'flex', flexDirection: 'column', gap: '2px' }}>
                    <button type="button" onClick={() => handleExportZip('pdf')} style={{ textAlign: 'left', padding: '7px 10px', border: 'none', background: 'transparent', color: 'var(--ink)', fontSize: '12px', fontWeight: 600, borderRadius: '5px', cursor: 'pointer', boxShadow: 'none' }}>Group PDFs (.zip)</button>
                    <button type="button" onClick={() => handleExportZip('xlsx')} style={{ textAlign: 'left', padding: '7px 10px', border: 'none', background: 'transparent', color: 'var(--ink)', fontSize: '12px', fontWeight: 600, borderRadius: '5px', cursor: 'pointer', boxShadow: 'none' }}>Group Excels (.zip)</button>
                    <button type="button" onClick={() => handleExportZip('both')} style={{ textAlign: 'left', padding: '7px 10px', border: 'none', background: 'transparent', color: 'var(--ink)', fontSize: '12px', fontWeight: 600, borderRadius: '5px', cursor: 'pointer', boxShadow: 'none' }}>PDF + Excel (.zip)</button>
                  </div>
                )}
              </div>

              <button type="button" className="button secondary" onClick={() => window.print()} title="Print" style={{ padding: '6px 9px', fontSize: '12px', display: 'inline-flex', alignItems: 'center', gap: '4px' }}>
                <Printer size={13} />
              </button>
            </div>
          </div>

          {/* Scrollable Live Preview Area */}
          <div style={{ flex: 1, overflow: 'auto', padding: previewMode === 'paper' ? '22px' : '16px' }}>
            {usingSampleData && (
              <div style={{ maxWidth: `${paperMaxWidth}px`, margin: '0 auto 12px', padding: '7px 12px', borderRadius: '8px', background: 'var(--accent-soft)', border: '1px solid var(--line)', fontSize: '12px', color: 'var(--ink)', display: 'flex', justifyContent: 'space-between', alignItems: 'center', gap: '8px', flexWrap: 'wrap' }}>
                <span>Previewing <strong>sample data</strong>. Upload an Excel, CSV, TSV, or ZIP file to build your real report.</span>
                <button type="button" className="button" onClick={() => dataFileInputRef.current?.click()} style={{ padding: '4px 10px', fontSize: '11.5px' }}>
                  <UploadCloud size={12} /> Upload File
                </button>
              </div>
            )}

            {previewMode === 'paper' ? (
              <div
                className="print-container"
                style={{
                  position: 'relative',
                  overflow: 'hidden',
                  background: '#ffffff',
                  color: '#0f172a',
                  maxWidth: `${paperMaxWidth}px`,
                  minHeight: '680px',
                  margin: '0 auto',
                  padding: config.margins === 'compact' ? '24px 26px' : config.margins === 'wide' ? '44px 48px' : '32px 38px',
                  borderRadius: '6px',
                  boxShadow: '0 8px 30px rgba(15, 23, 42, 0.12)',
                  border: '1px solid #e2e8f0',
                  display: 'flex',
                  flexDirection: 'column',
                  gap: '12px'
                }}
              >
                {/* Diagonal Watermark Overlay */}
                {config.watermark?.show && String(config.watermark.text || '').trim() && (
                  <div
                    aria-hidden="true"
                    style={{
                      position: 'absolute',
                      inset: 0,
                      display: 'flex',
                      alignItems: 'center',
                      justifyContent: 'center',
                      pointerEvents: 'none',
                      zIndex: 0
                    }}
                  >
                    <span
                      style={{
                        transform: 'rotate(-40deg)',
                        fontSize: '58px',
                        fontWeight: 900,
                        letterSpacing: '0.1em',
                        color: config.watermark.color || '#64748b',
                        opacity: config.watermark.opacity ?? 0.12,
                        userSelect: 'none',
                        whiteSpace: 'nowrap'
                      }}
                    >
                      {String(config.watermark.text).toUpperCase()}
                    </span>
                  </div>
                )}

                {/* Paper Header Block (Dual Logo + Letterhead Styles) */}
                {(() => {
                  const hStyle = config.headerStyle || (config.showHeaderDivider === false ? 'none' : 'accent_line');
                  const accent = config.tableTheme?.accentColor || '#0284c7';
                  const hasPrimary = Boolean(config.logo?.show && config.logo?.src);
                  const hasSecondary = Boolean(config.secondaryLogo?.show && config.secondaryLogo?.src);
                  const isCenterStacked = hasPrimary && !hasSecondary && (config.logo?.position === 'center' || config.logo?.position === 'top');

                  return (
                    <div
                      style={{
                        position: 'relative',
                        zIndex: 1,
                        display: 'flex',
                        alignItems: 'center',
                        flexDirection: isCenterStacked
                          ? 'column'
                          : (hasPrimary && !hasSecondary && config.logo?.position === 'right' ? 'row-reverse' : 'row'),
                        gap: '14px',
                        padding: hStyle === 'banner_box' ? '14px 16px' : (hStyle === 'none' ? '0' : '0 0 10px 0'),
                        background: hStyle === 'banner_box' ? '#f1f5f9' : 'transparent',
                        borderRadius: hStyle === 'banner_box' ? '6px' : 0,
                        borderTop: hStyle === 'banner_box' ? `4px solid ${accent}` : 'none',
                        border: hStyle === 'banner_box' ? '1px solid #cbd5e1' : 'none',
                        borderBottom: hStyle === 'accent_line'
                          ? `2.5px solid ${accent}`
                          : hStyle === 'double_rule'
                            ? `4px double ${accent}`
                            : hStyle === 'banner_box'
                              ? '1px solid #cbd5e1'
                              : 'none'
                      }}
                    >
                      {hasPrimary && (
                        <img
                          src={config.logo.src}
                          alt="Primary logo"
                          style={{ height: `${(config.logo.width || 16) * 3}px`, width: `${(config.logo.width || 16) * 3}px`, objectFit: 'contain', flexShrink: 0 }}
                        />
                      )}
                      <div style={{ flex: 1, width: '100%' }}>
                        {(config.headersList || []).map((h, i) => (
                          <div
                            key={h.id || i}
                            style={{
                              fontSize: `${h.size || 11}pt`,
                              fontWeight: h.bold ? 800 : 400,
                              fontStyle: h.italic ? 'italic' : 'normal',
                              color: h.color || '#0f172a',
                              textAlign: h.align || 'center',
                              lineHeight: 1.32,
                              marginBottom: '2px'
                            }}
                          >
                            {resolveTokens(h.text || '', tokenCtx)}
                          </div>
                        ))}
                      </div>
                      {hasSecondary && (
                        <img
                          src={config.secondaryLogo.src}
                          alt="Secondary logo"
                          style={{ height: `${(config.secondaryLogo.width || 16) * 3}px`, width: `${(config.secondaryLogo.width || 16) * 3}px`, objectFit: 'contain', flexShrink: 0 }}
                        />
                      )}
                    </div>
                  );
                })()}

                {/* Metadata Key-Value Info Strip */}
                {config.metaFields?.show && (config.metaFields.items || []).some((it) => it && (it.label || it.value)) && (
                  <div
                    style={{
                      position: 'relative',
                      zIndex: 1,
                      display: 'grid',
                      gridTemplateColumns: 'repeat(2, minmax(0, 1fr))',
                      gap: '4px 16px',
                      padding: '8px 12px',
                      background: '#f8fafc',
                      border: '1px solid #cbd5e1',
                      borderRadius: '4px',
                      fontSize: '10.5px'
                    }}
                  >
                    {(config.metaFields.items || []).filter((it) => it && (it.label || it.value)).map((it) => (
                      <div key={it.id}>
                        {it.label && <strong style={{ color: '#475569' }}>{it.label}: </strong>}
                        <span style={{ color: '#0f172a' }}>{resolveTokens(it.value || '', tokenCtx)}</span>
                      </div>
                    ))}
                  </div>
                )}

                {/* Intro Narrative */}
                {config.narrative?.showIntro && (config.narrative.introTitle || config.narrative.introText) && (
                  <div
                    style={{
                      position: 'relative',
                      zIndex: 1,
                      padding: config.narrative.introBoxed ? '10px 14px' : '2px 0',
                      background: config.narrative.introBoxed ? '#f8fafc' : 'transparent',
                      border: config.narrative.introBoxed ? '1px solid #cbd5e1' : 'none',
                      borderLeft: config.narrative.introBoxed ? `3.5px solid ${config.tableTheme?.accentColor || '#0284c7'}` : 'none',
                      borderRadius: config.narrative.introBoxed ? '5px' : 0,
                      fontSize: '11px',
                      lineHeight: 1.5,
                      color: '#334155'
                    }}
                  >
                    {config.narrative.introTitle && (
                      <div style={{ fontWeight: 800, fontSize: '11.5px', color: '#0f172a', marginBottom: '4px' }}>
                        {resolveTokens(config.narrative.introTitle, tokenCtx)}
                      </div>
                    )}
                    {parseRichTextBlocks(resolveTokens(config.narrative.introText || '', tokenCtx)).map((blk, bi) => (
                      <div
                        key={bi}
                        style={{
                          fontWeight: blk.type === 'heading' ? 800 : 400,
                          fontSize: blk.type === 'heading' ? '11.5px' : '10.8px',
                          paddingLeft: blk.type === 'bullet' ? '12px' : 0,
                          marginBottom: '2px'
                        }}
                      >
                        {blk.type === 'bullet' && '• '}
                        {blk.runs.map((run, ri) => (
                          <span key={ri} style={{ fontWeight: run.bold ? 700 : undefined, fontStyle: run.italic ? 'italic' : undefined }}>
                            {run.text}
                          </span>
                        ))}
                      </div>
                    ))}
                  </div>
                )}

                {/* KPI Summary Cards */}
                {kpiItems.length > 0 && (
                  <div style={{ position: 'relative', zIndex: 1, display: 'grid', gridTemplateColumns: `repeat(${Math.min(4, kpiItems.length)}, minmax(0, 1fr))`, gap: '10px' }}>
                    {kpiItems.map((k) => (
                      <div
                        key={k.id}
                        style={{
                          padding: '9px 12px',
                          background: '#f8fafc',
                          border: '1px solid #cbd5e1',
                          borderLeft: `3.5px solid ${config.tableTheme?.accentColor || '#0284c7'}`,
                          borderRadius: '5px'
                        }}
                      >
                        <div style={{ fontSize: '9.5px', fontWeight: 700, color: '#64748b', textTransform: 'uppercase', letterSpacing: '0.03em' }}>{k.label}</div>
                        <div style={{ fontSize: '16px', fontWeight: 800, color: '#0f172a', marginTop: '2px', fontVariantNumeric: 'tabular-nums' }}>{k.formatted}</div>
                      </div>
                    ))}
                  </div>
                )}

                {/* Group Banner */}
                {isGrouped && config.showGroupBanner !== false && (
                  <div
                    style={{
                      position: 'relative',
                      zIndex: 1,
                      display: 'flex',
                      justifyContent: 'space-between',
                      alignItems: 'center',
                      padding: '6px 12px',
                      background: '#f1f5f9',
                      borderLeft: `4px solid ${config.tableTheme?.accentColor || '#0284c7'}`,
                      borderRadius: '4px',
                      fontSize: '12px',
                      fontWeight: 800,
                      color: '#0f172a'
                    }}
                  >
                    <span>{processedData.groupCol}: {activeGroupKey}</span>
                    <span style={{ fontWeight: 600, fontSize: '11px', color: '#475569' }}>{previewRows.length} record{previewRows.length === 1 ? '' : 's'}</span>
                  </div>
                )}

                {/* Data Table */}
                <div style={{ position: 'relative', zIndex: 1, overflowX: 'auto' }}>
                  <table style={{ width: '100%', borderCollapse: 'collapse', fontSize: `${config.tableTheme?.fontSize || 8.5}pt`, fontVariantNumeric: 'tabular-nums' }}>
                    <thead>
                      <tr style={{ background: config.tableTheme?.headerBg || '#0f172a', color: config.tableTheme?.headerColor || '#ffffff' }}>
                        {visibleCols.map((col) => (
                          <th
                            key={col.id}
                            style={{
                              padding: densityObj.previewPadding,
                              textAlign: 'center',
                              fontWeight: 700,
                              border: config.tableTheme?.borderStyle === 'minimal' ? 'none' : `1px solid ${config.tableTheme?.borderColor || '#cbd5e1'}`,
                              whiteSpace: 'nowrap'
                            }}
                          >
                            {col.label}
                          </th>
                        ))}
                      </tr>
                    </thead>
                    <tbody>
                      {previewRows.slice(0, PREVIEW_ROW_CAP).map((row, rIdx) => {
                        const zebraBg = config.tableTheme?.zebra !== false && rIdx % 2 === 1 ? (config.tableTheme?.zebraBg || '#f8fafc') : '#ffffff';
                        return (
                          <tr key={rIdx} style={{ background: zebraBg }}>
                            {visibleCols.map((col) => {
                              const res = resolveCellValue(row, col, rIdx);
                              const hit = evaluateConditionalRules(res, col, effectiveRenderConfig.conditionalRules);
                              const bStyle = config.tableTheme?.borderStyle || 'grid';
                              return (
                                <td
                                  key={col.id}
                                  style={{
                                    padding: densityObj.previewPadding,
                                    textAlign: col.align || 'left',
                                    fontWeight: hit?.bold || col.bold ? 700 : 400,
                                    background: hit?.bg || undefined,
                                    color: hit?.color || '#0f172a',
                                    border: bStyle === 'grid' ? `1px solid ${config.tableTheme?.borderColor || '#cbd5e1'}` : 'none',
                                    borderBottom: bStyle === 'horizontal' ? `1px solid ${config.tableTheme?.borderColor || '#cbd5e1'}` : (bStyle === 'grid' ? `1px solid ${config.tableTheme?.borderColor || '#cbd5e1'}` : 'none')
                                  }}
                                >
                                  {res.formatted}
                                </td>
                              );
                            })}
                          </tr>
                        );
                      })}

                      {summaryRow.hasSummaryRow && (
                        <tr style={{ background: '#e2e8f0', fontWeight: 800, borderTop: '2px solid #64748b', borderBottom: '2px solid #64748b' }}>
                          {summaryRow.cells.map((cell, i) => (
                            <td
                              key={visibleCols[i].id}
                              style={{
                                padding: densityObj.previewPadding,
                                textAlign: cell.agg === 'label' ? 'left' : (visibleCols[i].align || 'right'),
                                color: '#0f172a',
                                border: config.tableTheme?.borderStyle === 'grid' ? '1px solid #94a3b8' : 'none'
                              }}
                            >
                              {cell.formatted}
                            </td>
                          ))}
                        </tr>
                      )}
                    </tbody>
                  </table>
                </div>

                {/* Record Count */}
                {config.showTotalCount !== false && (
                  <div style={{ position: 'relative', zIndex: 1, display: 'flex', justifyContent: 'space-between', alignItems: 'center', fontSize: '11px', color: '#475569', fontWeight: 600 }}>
                    <span>
                      {previewRows.length > PREVIEW_ROW_CAP
                        ? `Showing first ${PREVIEW_ROW_CAP} of ${previewRows.length.toLocaleString()} rows in preview — all ${previewRows.length.toLocaleString()} rows are included in PDF/Excel exports.`
                        : ''}
                    </span>
                    <span>Total Records: {previewRows.length.toLocaleString()}{isGrouped ? ` (${activeGroupKey})` : ''}</span>
                  </div>
                )}

                {/* Closing Narrative / Remarks */}
                {config.narrative?.showOutro && (config.narrative.outroTitle || config.narrative.outroText) && (
                  <div
                    style={{
                      position: 'relative',
                      zIndex: 1,
                      padding: config.narrative.outroBoxed ? '10px 14px' : '4px 0',
                      background: config.narrative.outroBoxed ? '#f8fafc' : 'transparent',
                      border: config.narrative.outroBoxed ? '1px solid #cbd5e1' : 'none',
                      borderLeft: config.narrative.outroBoxed ? `3.5px solid ${config.tableTheme?.accentColor || '#0284c7'}` : 'none',
                      borderRadius: config.narrative.outroBoxed ? '5px' : 0,
                      fontSize: '10.8px',
                      lineHeight: 1.5,
                      color: '#334155'
                    }}
                  >
                    {config.narrative.outroTitle && (
                      <div style={{ fontWeight: 800, fontSize: '11px', color: '#0f172a', marginBottom: '3px' }}>
                        {resolveTokens(config.narrative.outroTitle, tokenCtx)}
                      </div>
                    )}
                    {parseRichTextBlocks(resolveTokens(config.narrative.outroText || '', tokenCtx)).map((blk, bi) => (
                      <div key={bi} style={{ paddingLeft: blk.type === 'bullet' ? '12px' : 0, marginBottom: '2px' }}>
                        {blk.type === 'bullet' && '• '}
                        {blk.runs.map((run, ri) => (
                          <span key={ri} style={{ fontWeight: run.bold ? 700 : undefined, fontStyle: run.italic ? 'italic' : undefined }}>
                            {run.text}
                          </span>
                        ))}
                      </div>
                    ))}
                  </div>
                )}

                {/* Signatures */}
                {config.signatures?.show && (config.signatures.labels || []).length > 0 && (
                  <div style={{ position: 'relative', zIndex: 1, display: 'grid', gridTemplateColumns: `repeat(${config.signatures.labels.length}, 1fr)`, gap: '28px', marginTop: '30px', paddingTop: '12px' }}>
                    {config.signatures.labels.map((lbl, idx) => (
                      <div key={idx} style={{ textAlign: 'center', borderTop: '1px solid #64748b', paddingTop: '6px', fontSize: '11px', fontWeight: 700, color: '#334155' }}>
                        {lbl}
                      </div>
                    ))}
                  </div>
                )}

                {/* Footer */}
                {config.footer?.show !== false && (
                  <div style={{ position: 'relative', zIndex: 1, marginTop: 'auto', paddingTop: '10px', borderTop: '1px solid #cbd5e1', display: 'flex', justifyContent: 'space-between', fontSize: '10px', color: '#64748b' }}>
                    <span>{resolveTokens(config.footer?.leftText || '', tokenCtx)}</span>
                    <span>{config.footer?.showDate !== false ? `Generated: ${tokenCtx.date} ${tokenCtx.time}` : ''}</span>
                    <span>{config.footer?.showPageNumbers !== false ? `Page ${safeGroupIdx + 1} of ${processedData.groupKeys.length}` : ''}</span>
                  </div>
                )}
              </div>
            ) : (
              /* Full-width Rich Data Editor Grid View */
              <div className="card" style={{ padding: 0, overflow: 'hidden', border: '1px solid var(--line)', display: 'flex', flexDirection: 'column' }}>
                {/* Rich Data Edit Toolbar */}
                <div style={{ padding: '8px 12px', background: 'var(--surface-subtle)', borderBottom: '1px solid var(--line)', display: 'flex', alignItems: 'center', justifyContent: 'space-between', gap: '8px', flexWrap: 'wrap' }}>
                  <div style={{ display: 'flex', alignItems: 'center', gap: '6px', flexWrap: 'wrap' }}>
                    <button type="button" className="button" onClick={handleAddRow} style={{ padding: '4px 10px', fontSize: '11.5px', display: 'inline-flex', alignItems: 'center', gap: '4px' }}>
                      <Plus size={12} /> Add Row
                    </button>
                    <button
                      type="button"
                      className="button secondary"
                      onClick={() => setShowFindReplace((o) => !o)}
                      style={{ padding: '4px 9px', fontSize: '11.5px', display: 'inline-flex', alignItems: 'center', gap: '4px', borderColor: showFindReplace ? 'var(--accent)' : undefined, color: showFindReplace ? 'var(--accent)' : undefined }}
                    >
                      <Search size={12} /> Find &amp; Replace
                    </button>
                    <div style={{ position: 'relative' }}>
                      <button
                        type="button"
                        className="button secondary"
                        onClick={() => setShowBulkClean((o) => !o)}
                        style={{ padding: '4px 9px', fontSize: '11.5px', display: 'inline-flex', alignItems: 'center', gap: '4px' }}
                      >
                        <Wand2 size={12} /> Bulk Clean <ChevronDown size={11} />
                      </button>
                      {showBulkClean && (
                        <div style={{ position: 'absolute', left: 0, top: '100%', marginTop: '4px', width: '250px', padding: '10px', background: 'var(--panel)', border: '1px solid var(--line)', borderRadius: '9px', boxShadow: '0 12px 30px rgba(0,0,0,0.22)', zIndex: 40, display: 'flex', flexDirection: 'column', gap: '7px' }}>
                          <select value={bulkCol} onChange={(e) => setBulkCol(e.target.value)} style={{ ...inputBaseStyle, fontSize: '11.5px', padding: '4px 6px' }}>
                            <option value="__ALL__">All Columns</option>
                            {activeDataset.columns.map((c) => <option key={c} value={c}>{c}</option>)}
                          </select>
                          <div style={{ display: 'grid', gridTemplateColumns: '1fr 1fr', gap: '4px' }}>
                            <button type="button" className="button secondary" onClick={() => handleRunBulkTransform('trim')} style={{ padding: '5px', fontSize: '11px' }}><Eraser size={11} /> Trim Spaces</button>
                            <button type="button" className="button secondary" onClick={() => handleRunBulkTransform('upper')} style={{ padding: '5px', fontSize: '11px' }}>UPPERCASE</button>
                            <button type="button" className="button secondary" onClick={() => handleRunBulkTransform('lower')} style={{ padding: '5px', fontSize: '11px' }}>lowercase</button>
                            <button type="button" className="button secondary" onClick={() => handleRunBulkTransform('title')} style={{ padding: '5px', fontSize: '11px' }}>Title Case</button>
                          </div>
                          <div style={{ display: 'flex', gap: '4px', borderTop: '1px solid var(--line)', paddingTop: '6px' }}>
                            <input type="text" value={bulkFillValue} onChange={(e) => setBulkFillValue(e.target.value)} placeholder="Fill blanks with..." style={{ ...inputBaseStyle, flex: 1, padding: '4px 6px', fontSize: '11px' }} />
                            <button type="button" className="button" onClick={() => handleRunBulkTransform('fill_blank')} style={{ padding: '4px 8px', fontSize: '11px' }}>Fill</button>
                          </div>
                        </div>
                      )}
                    </div>
                  </div>
                  <div style={{ display: 'flex', alignItems: 'center', gap: '6px', fontSize: '11px', color: 'var(--muted)' }}>
                    <span>Click any data cell to edit inline</span>
                    <button type="button" className="button secondary" disabled={dataHistory.length === 0} onClick={handleUndoDataEdit} style={{ padding: '3px 8px', fontSize: '11px', display: 'inline-flex', alignItems: 'center', gap: '3px' }}>
                      <Undo2 size={11} /> Undo Edit
                    </button>
                    {hasDataEdits && (
                      <button type="button" className="button secondary" onClick={onRevertDataset} style={{ padding: '3px 8px', fontSize: '11px', display: 'inline-flex', alignItems: 'center', gap: '3px', color: '#f59e0b' }}>
                        <RotateCcw size={11} /> Revert Excel
                      </button>
                    )}
                  </div>
                </div>

                {/* Find & Replace Bar */}
                {showFindReplace && (
                  <div style={{ padding: '8px 12px', background: 'var(--panel)', borderBottom: '1px solid var(--line)', display: 'flex', alignItems: 'center', gap: '6px', flexWrap: 'wrap' }}>
                    <input type="text" value={findText} onChange={(e) => setFindText(e.target.value)} placeholder="Find..." style={{ ...inputBaseStyle, width: '150px', padding: '4px 8px', fontSize: '11.5px' }} />
                    <input type="text" value={replaceText} onChange={(e) => setReplaceText(e.target.value)} placeholder="Replace with..." style={{ ...inputBaseStyle, width: '150px', padding: '4px 8px', fontSize: '11.5px' }} />
                    <select value={findCol} onChange={(e) => setFindCol(e.target.value)} style={{ ...inputBaseStyle, width: '140px', padding: '4px 6px', fontSize: '11.5px' }}>
                      <option value="__ALL__">All Columns</option>
                      {activeDataset.columns.map((c) => <option key={c} value={c}>{c}</option>)}
                    </select>
                    <label style={{ display: 'inline-flex', alignItems: 'center', gap: '4px', fontSize: '11px', cursor: 'pointer' }}>
                      <input type="checkbox" checked={findMatchCase} onChange={(e) => setFindMatchCase(e.target.checked)} style={{ accentColor: 'var(--accent)' }} /> Case
                    </label>
                    <label style={{ display: 'inline-flex', alignItems: 'center', gap: '4px', fontSize: '11px', cursor: 'pointer' }}>
                      <input type="checkbox" checked={findWholeCell} onChange={(e) => setFindWholeCell(e.target.checked)} style={{ accentColor: 'var(--accent)' }} /> Exact Cell
                    </label>
                    <button type="button" className="button" onClick={handleRunFindReplace} style={{ padding: '4px 10px', fontSize: '11.5px' }}>Replace All</button>
                  </div>
                )}

                <div style={{ overflow: 'auto', maxHeight: 'calc(100vh - 280px)' }}>
                  <table style={{ width: '100%', borderCollapse: 'collapse', fontSize: '12.5px', fontVariantNumeric: 'tabular-nums' }}>
                    <thead>
                      <tr style={{ position: 'sticky', top: 0, zIndex: 2, background: config.tableTheme?.headerBg || '#0f172a', color: config.tableTheme?.headerColor || '#ffffff' }}>
                        {visibleCols.map((col) => (
                          <th key={col.id} style={{ padding: '9px 10px', textAlign: 'center', fontWeight: 700, whiteSpace: 'nowrap', borderRight: '1px solid rgba(255,255,255,0.12)' }}>
                            {col.label}{col.kind !== 'field' && col.kind !== 'slNo' ? ' ƒ' : ''}
                          </th>
                        ))}
                        <th style={{ padding: '9px 8px', textAlign: 'center', fontWeight: 700, width: '64px' }}>Row</th>
                      </tr>
                    </thead>
                    <tbody>
                      {previewRows.slice(0, 200).map((row, rIdx) => (
                        <tr key={rIdx} style={{ borderBottom: '1px solid var(--line)', background: rIdx % 2 === 1 ? 'var(--surface-subtle)' : 'var(--panel)' }}>
                          {visibleCols.map((col) => {
                            const res = resolveCellValue(row, col, rIdx);
                            const hit = evaluateConditionalRules(res, col, effectiveRenderConfig.conditionalRules);
                            const isEditable = col.kind === 'field' && col.field && !effectiveRenderConfig.pivot?.enabled;
                            const isEditingThis = editingCell && editingCell.rowObj === row && editingCell.field === col.field;
                            return (
                              <td
                                key={col.id}
                                onClick={() => {
                                  if (!isEditable || isEditingThis) return;
                                  setEditingCell({ rowObj: row, field: col.field, value: String(row[col.field] ?? '') });
                                }}
                                title={isEditable ? 'Click to edit cell' : undefined}
                                style={{
                                  padding: isEditingThis ? '2px 4px' : '7px 10px',
                                  textAlign: col.align || 'left',
                                  fontWeight: hit?.bold || col.bold ? 700 : 400,
                                  background: hit?.bg || undefined,
                                  color: hit?.color || 'var(--ink)',
                                  borderRight: '1px solid var(--line)',
                                  cursor: isEditable ? 'text' : 'default'
                                }}
                              >
                                {isEditingThis ? (
                                  <input
                                    autoFocus
                                    type="text"
                                    value={editingCell.value}
                                    onChange={(e) => setEditingCell((c) => ({ ...c, value: e.target.value }))}
                                    onBlur={handleCommitInlineCell}
                                    onKeyDown={(e) => {
                                      if (e.key === 'Enter') handleCommitInlineCell();
                                      if (e.key === 'Escape') setEditingCell(null);
                                    }}
                                    style={{ ...inputBaseStyle, padding: '4px 6px', fontSize: '12px', border: '1.5px solid var(--accent)' }}
                                  />
                                ) : (
                                  res.formatted
                                )}
                              </td>
                            );
                          })}
                          <td style={{ padding: '4px 6px', textAlign: 'center', whiteSpace: 'nowrap' }}>
                            <button type="button" onClick={() => handleDuplicateRow(row)} title="Duplicate row" style={{ background: 'none', border: 'none', color: 'var(--muted)', cursor: 'pointer', padding: '2px 3px', boxShadow: 'none' }}>
                              <Copy size={12} />
                            </button>
                            <button type="button" onClick={() => handleDeleteRow(row)} title="Delete row" style={{ background: 'none', border: 'none', color: 'var(--danger)', cursor: 'pointer', padding: '2px 3px', boxShadow: 'none' }}>
                              <Trash2 size={12} />
                            </button>
                          </td>
                        </tr>
                      ))}
                      {summaryRow.hasSummaryRow && (
                        <tr style={{ position: 'sticky', bottom: 0, background: 'var(--accent-soft)', fontWeight: 800, borderTop: '2px solid var(--accent)' }}>
                          {summaryRow.cells.map((cell, i) => (
                            <td key={visibleCols[i].id} style={{ padding: '8px 10px', textAlign: cell.agg === 'label' ? 'left' : (visibleCols[i].align || 'right'), color: 'var(--ink)' }}>
                              {cell.formatted}
                            </td>
                          ))}
                          <td />
                        </tr>
                      )}
                    </tbody>
                  </table>
                </div>
                {previewRows.length > 200 && (
                  <div style={{ padding: '8px 14px', fontSize: '11.5px', color: 'var(--muted)', borderTop: '1px solid var(--line)', background: 'var(--surface-subtle)' }}>
                    Showing top 200 of {previewRows.length.toLocaleString()} rows in grid preview. All rows are exported to Excel, PDF &amp; CSV.
                  </div>
                )}
              </div>
            )}
          </div>
        </section>
      </div>

      {/* Save Template to Supabase Cloud Modal */}
      {showSaveModal && (
        <div
          style={{ position: 'fixed', inset: 0, background: 'rgba(15,23,42,0.55)', zIndex: 1000, display: 'flex', alignItems: 'center', justifyContent: 'center', padding: '20px' }}
          onClick={() => setShowSaveModal(false)}
        >
          <form
            onSubmit={handleSaveModalSubmit}
            onClick={(e) => e.stopPropagation()}
            style={{ background: 'var(--panel)', color: 'var(--ink)', border: '1px solid var(--line)', borderRadius: '12px', maxWidth: '480px', width: '100%', padding: '22px', boxShadow: '0 20px 50px rgba(0,0,0,0.3)', display: 'flex', flexDirection: 'column', gap: '12px' }}
          >
            <div>
              <h3 style={{ margin: 0, fontSize: '17px', fontWeight: 800, display: 'flex', alignItems: 'center', gap: '8px' }}>
                <Cloud size={18} color={cloudConnected ? '#10b981' : 'var(--accent)'} />
                Save Report Template
              </h3>
              <p style={{ margin: '4px 0 0', fontSize: '12px', color: 'var(--muted)' }}>
                {cloudConnected
                  ? 'Saves your layout, logos, letterhead, narratives, filters, and styling to Supabase Cloud so you can reuse it anytime.'
                  : 'Currently offline/signed out — will save to your encrypted local cache.'}
              </p>
            </div>

            <div>
              <label style={labelStyle}>Template Name *</label>
              <input
                autoFocus
                type="text"
                required
                value={saveFormName}
                onChange={(e) => setSaveFormName(e.target.value)}
                placeholder="e.g. Monthly Department Summary"
                style={inputBaseStyle}
              />
              {cloudTemplates.some((t) => String(t.name || '').trim().toLowerCase() === saveFormName.trim().toLowerCase()) && (
                <div style={{ marginTop: '4px', fontSize: '11px', color: '#f59e0b', fontWeight: 600 }}>
                  A template with this name already exists — saving will update it.
                </div>
              )}
            </div>

            <div>
              <label style={labelStyle}>Category</label>
              <select value={saveFormCategory} onChange={(e) => setSaveFormCategory(e.target.value)} style={inputBaseStyle}>
                {TEMPLATE_CATEGORIES.map((cat) => <option key={cat} value={cat}>{cat}</option>)}
              </select>
            </div>

            <div>
              <label style={labelStyle}>Description (optional)</label>
              <textarea
                rows={2}
                value={saveFormDesc}
                onChange={(e) => setSaveFormDesc(e.target.value)}
                placeholder="Short note about when to use this template..."
                style={{ ...inputBaseStyle, resize: 'vertical' }}
              />
            </div>

            <div style={{ display: 'flex', justifyContent: 'flex-end', gap: '8px', marginTop: '4px' }}>
              <button type="button" className="button secondary" onClick={() => setShowSaveModal(false)}>Cancel</button>
              <button type="submit" className="button" disabled={isSavingCloud} style={{ display: 'inline-flex', alignItems: 'center', gap: '5px' }}>
                <Save size={13} /> {isSavingCloud ? 'Saving...' : (cloudConnected ? 'Save to Supabase' : 'Save Template')}
              </button>
            </div>
          </form>
        </div>
      )}

      {/* Paste TSV / CSV Modal */}
      {showPasteModal && (
        <div
          style={{ position: 'fixed', inset: 0, background: 'rgba(15,23,42,0.55)', zIndex: 1000, display: 'flex', alignItems: 'center', justifyContent: 'center', padding: '20px' }}
          onClick={() => setShowPasteModal(false)}
        >
          <div
            onClick={(e) => e.stopPropagation()}
            style={{ background: 'var(--panel)', color: 'var(--ink)', border: '1px solid var(--line)', borderRadius: '12px', maxWidth: '720px', width: '100%', padding: '22px', boxShadow: '0 20px 50px rgba(0,0,0,0.3)' }}
          >
            <h3 style={{ margin: '0 0 6px', fontSize: '17px', fontWeight: 800, display: 'flex', alignItems: 'center', gap: '8px' }}>
              <LayoutTemplate size={18} color="var(--accent)" /> Paste Tabular Data (TSV / CSV)
            </h3>
            <p style={{ margin: '0 0 12px', fontSize: '12.5px', color: 'var(--muted)' }}>
              Copy cells directly from Excel or Google Sheets and paste below (include the header row).
            </p>
            <textarea
              rows={11}
              value={pastedText}
              onChange={(e) => setPastedText(e.target.value)}
              placeholder={'Name\tDepartment\tAmount\nAarav\tOperations\t12000'}
              style={{ ...inputBaseStyle, fontFamily: 'monospace', fontSize: '12px', resize: 'vertical', marginBottom: '14px' }}
            />
            <div style={{ display: 'flex', justifyContent: 'flex-end', gap: '8px' }}>
              <button type="button" className="button secondary" onClick={() => setShowPasteModal(false)}>Cancel</button>
              <button type="button" className="button" onClick={handlePasteSubmit}>Load Data</button>
            </div>
          </div>
        </div>
      )}
    </div>
  );
};

export default TemplatePage;
