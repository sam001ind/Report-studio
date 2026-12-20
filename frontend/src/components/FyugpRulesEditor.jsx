import { useState, useRef } from 'react';
import {
  Save,
  RotateCcw,
  Download,
  Upload,
  Plus,
  Trash2,
  ArrowUp,
  ArrowDown,
  CheckCircle2,
  AlertCircle,
  X,
  SlidersHorizontal,
  Tag,
  GraduationCap,
  GitBranch,
  Sparkles
} from 'lucide-react';
import {
  DEFAULT_BASE_RULES,
  STREAM_COLOR_PALETTES,
  loadFyugpRulesConfig,
  saveFyugpRulesConfig,
  resetFyugpRulesConfig,
  sanitizeFyugpRulesConfig
} from '../data/fyugpRulesConfig';
import { detectProgrammeStream } from '../utils/fyugpAuditHelpers';

const editorStyles = {
  container: {
    display: 'flex',
    flexDirection: 'column',
    gap: '14px',
    color: 'var(--ink)',
    fontFamily: 'var(--font-family, Inter, sans-serif)'
  },
  btn: {
    backgroundColor: 'var(--panel)',
    color: 'var(--ink)',
    border: '1px solid var(--line)',
    padding: '7px 12px',
    borderRadius: '8px',
    cursor: 'pointer',
    fontSize: '12px',
    fontWeight: 600,
    display: 'inline-flex',
    alignItems: 'center',
    gap: '6px'
  },
  primaryBtn: {
    backgroundColor: 'var(--accent)',
    color: '#ffffff',
    border: '1px solid var(--accent)',
    padding: '7px 14px',
    borderRadius: '8px',
    cursor: 'pointer',
    fontSize: '12px',
    fontWeight: 700,
    display: 'inline-flex',
    alignItems: 'center',
    gap: '6px'
  },
  dangerBtn: {
    backgroundColor: '#dc2626',
    color: '#ffffff',
    border: '1px solid #dc2626',
    padding: '7px 12px',
    borderRadius: '8px',
    cursor: 'pointer',
    fontSize: '12px',
    fontWeight: 700,
    display: 'inline-flex',
    alignItems: 'center',
    gap: '6px'
  },
  input: {
    width: '100%',
    padding: '7px 10px',
    borderRadius: '8px',
    border: '1px solid var(--line)',
    backgroundColor: 'var(--bg)',
    color: 'var(--ink)',
    fontSize: '12.5px',
    boxSizing: 'border-box'
  },
  card: {
    border: '1px solid var(--line)',
    borderRadius: '12px',
    padding: '14px',
    backgroundColor: 'var(--panel)'
  },
  sectionTitle: {
    margin: '0 0 10px 0',
    fontSize: '13px',
    fontWeight: 800,
    color: 'var(--ink)'
  },
  fieldGrid: {
    display: 'grid',
    gridTemplateColumns: 'repeat(auto-fill, minmax(210px, 1fr))',
    gap: '10px'
  },
  fieldLabel: {
    display: 'block',
    fontSize: '11px',
    fontWeight: 700,
    color: 'var(--muted)',
    marginBottom: '4px'
  }
};

const TABS = [
  { key: 'streams', label: 'Stream Detection', icon: Tag },
  { key: 'credits', label: 'Credits & Exit Rules', icon: GraduationCap },
  { key: 'pathways', label: 'Pathway Thresholds', icon: GitBranch },
  { key: 'kks', label: 'KKS (MDC 3) Rules', icon: Sparkles }
];

const splitCsvList = (text = '', { upper = false } = {}) =>
  String(text || '')
    .split(/[\n,;]+/)
    .map((s) => (upper ? s.trim().toUpperCase() : s.trim()))
    .filter(Boolean);

const FyugpRulesEditor = ({ onSaved, onClose }) => {
  const importInputRef = useRef(null);
  const [draft, setDraft] = useState(() => loadFyugpRulesConfig());
  const [activeTab, setActiveTab] = useState('streams');
  const [ruleScope, setRuleScope] = useState('BASE'); // 'BASE' or stream.id
  const [isDirty, setIsDirty] = useState(false);
  const [status, setStatus] = useState(null); // { type: 'success' | 'error', text }
  const [confirmReset, setConfirmReset] = useState(false);

  // Add new stream form state
  const [newStreamId, setNewStreamId] = useState('');
  const [newStreamLabel, setNewStreamLabel] = useState('');
  const [newStreamKeywords, setNewStreamKeywords] = useState('');
  const [newStreamColor, setNewStreamColor] = useState('emerald');

  // Live stream tester
  const [testTerm, setTestTerm] = useState(
    'Bachelor of Science in Botany(with Credits)-Regular-FYUGP-2024-Botany-BSc Year I SEMESTER I'
  );

  const updateDraft = (updater) => {
    setDraft((prev) => {
      const next = typeof updater === 'function' ? updater(prev) : updater;
      return next;
    });
    setIsDirty(true);
    setStatus(null);
    setConfirmReset(false);
  };

  // Helper to read effective value for the active ruleScope ('BASE' or stream override)
  const isStreamScope = ruleScope !== 'BASE';
  const currentOverride = isStreamScope ? (draft.streamOverrides?.[ruleScope] || {}) : {};
  const hasStreamOverride = isStreamScope && Object.keys(currentOverride).length > 0;

  const getRuleValue = (key) => {
    if (isStreamScope && currentOverride[key] !== undefined) {
      return currentOverride[key];
    }
    return draft.baseRules?.[key] ?? DEFAULT_BASE_RULES[key];
  };

  const getFoundationValue = (cat) => {
    if (isStreamScope && currentOverride.FOUNDATION_BREAKDOWN?.[cat] !== undefined) {
      return currentOverride.FOUNDATION_BREAKDOWN[cat];
    }
    return draft.baseRules?.FOUNDATION_BREAKDOWN?.[cat] ?? DEFAULT_BASE_RULES.FOUNDATION_BREAKDOWN[cat];
  };

  const isRuleOverridden = (key) => isStreamScope && currentOverride[key] !== undefined;
  const isFoundationOverridden = (cat) =>
    isStreamScope && currentOverride.FOUNDATION_BREAKDOWN?.[cat] !== undefined;

  const setRuleValue = (key, rawValue, { isBoolean = false } = {}) => {
    const val = isBoolean ? Boolean(rawValue) : rawValue === '' ? '' : Number(rawValue);
    updateDraft((prev) => {
      if (!isStreamScope) {
        return {
          ...prev,
          baseRules: {
            ...prev.baseRules,
            [key]: val
          }
        };
      }
      const prevOverrides = prev.streamOverrides || {};
      const nextStreamOverride = { ...(prevOverrides[ruleScope] || {}) };
      if (val === '' || val === undefined) {
        delete nextStreamOverride[key];
      } else {
        nextStreamOverride[key] = val;
      }
      const nextOverrides = { ...prevOverrides };
      if (Object.keys(nextStreamOverride).length === 0) {
        delete nextOverrides[ruleScope];
      } else {
        nextOverrides[ruleScope] = nextStreamOverride;
      }
      return { ...prev, streamOverrides: nextOverrides };
    });
  };

  const setFoundationValue = (cat, rawValue) => {
    const val = rawValue === '' ? '' : Number(rawValue);
    updateDraft((prev) => {
      if (!isStreamScope) {
        return {
          ...prev,
          baseRules: {
            ...prev.baseRules,
            FOUNDATION_BREAKDOWN: {
              ...prev.baseRules.FOUNDATION_BREAKDOWN,
              [cat]: val
            }
          }
        };
      }
      const prevOverrides = prev.streamOverrides || {};
      const prevStream = prevOverrides[ruleScope] || {};
      const nextFb = { ...(prevStream.FOUNDATION_BREAKDOWN || {}) };
      if (val === '' || val === undefined) {
        delete nextFb[cat];
      } else {
        nextFb[cat] = val;
      }
      const nextStream = { ...prevStream };
      if (Object.keys(nextFb).length === 0) {
        delete nextStream.FOUNDATION_BREAKDOWN;
      } else {
        nextStream.FOUNDATION_BREAKDOWN = nextFb;
      }
      const nextOverrides = { ...prevOverrides };
      if (Object.keys(nextStream).length === 0) {
        delete nextOverrides[ruleScope];
      } else {
        nextOverrides[ruleScope] = nextStream;
      }
      return { ...prev, streamOverrides: nextOverrides };
    });
  };

  const clearCurrentStreamOverride = () => {
    if (!isStreamScope) return;
    updateDraft((prev) => {
      const nextOverrides = { ...(prev.streamOverrides || {}) };
      delete nextOverrides[ruleScope];
      return { ...prev, streamOverrides: nextOverrides };
    });
  };

  const moveStream = (idx, delta) => {
    const target = idx + delta;
    if (target < 0 || target >= draft.streams.length) return;
    updateDraft((prev) => {
      const list = [...prev.streams];
      const [item] = list.splice(idx, 1);
      list.splice(target, 0, item);
      return { ...prev, streams: list };
    });
  };

  const updateStreamField = (idx, field, value) => {
    updateDraft((prev) => {
      const list = prev.streams.map((s, i) => (i === idx ? { ...s, [field]: value } : s));
      return { ...prev, streams: list };
    });
  };

  const removeStream = (idx) => {
    if (draft.streams.length <= 1) return;
    const removed = draft.streams[idx];
    updateDraft((prev) => {
      const list = prev.streams.filter((_, i) => i !== idx);
      const nextOverrides = { ...(prev.streamOverrides || {}) };
      if (removed?.id) delete nextOverrides[removed.id];
      return { ...prev, streams: list, streamOverrides: nextOverrides };
    });
    if (removed?.id === ruleScope) setRuleScope('BASE');
  };

  const handleAddStream = () => {
    const cleanId = String(newStreamId || '')
      .trim()
      .toUpperCase()
      .replace(/[^A-Z0-9_-]/g, '');
    if (cleanId.length < 2) {
      setStatus({ type: 'error', text: 'Stream code must be at least 2 characters (e.g. BVOC, PG).' });
      return;
    }
    if (draft.streams.some((s) => s.id === cleanId)) {
      setStatus({ type: 'error', text: `Stream "${cleanId}" already exists.` });
      return;
    }
    const kws = splitCsvList(newStreamKeywords || cleanId, { upper: true });
    updateDraft((prev) => ({
      ...prev,
      streams: [
        ...prev.streams,
        {
          id: cleanId,
          label: newStreamLabel.trim() || cleanId,
          keywords: kws.length > 0 ? kws : [cleanId],
          color: STREAM_COLOR_PALETTES[newStreamColor] ? newStreamColor : 'emerald',
          enabled: true
        }
      ]
    }));
    setNewStreamId('');
    setNewStreamLabel('');
    setNewStreamKeywords('');
    setStatus({ type: 'success', text: `Added stream "${cleanId}". Click "Save & Apply Rules" to activate.` });
  };

  const handleSave = () => {
    const saved = saveFyugpRulesConfig(draft);
    setDraft(saved);
    setIsDirty(false);
    setStatus({ type: 'success', text: 'Rules saved and applied live across the portal.' });
    if (typeof onSaved === 'function') {
      onSaved(saved);
    }
  };

  const handleResetDefaults = () => {
    const restored = resetFyugpRulesConfig();
    setDraft(restored);
    setRuleScope('BASE');
    setIsDirty(false);
    setConfirmReset(false);
    setStatus({ type: 'success', text: 'Restored default Kannur University FYUGP / FYIMP / SLL rules.' });
    if (typeof onSaved === 'function') {
      onSaved(restored);
    }
  };

  const handleExportJson = () => {
    const clean = sanitizeFyugpRulesConfig(draft);
    const blob = new Blob([JSON.stringify(clean, null, 2)], { type: 'application/json' });
    const url = URL.createObjectURL(blob);
    const a = document.createElement('a');
    a.href = url;
    a.download = `fyugp_stream_audit_rules_${new Date().toISOString().slice(0, 10)}.json`;
    document.body.appendChild(a);
    a.click();
    document.body.removeChild(a);
    URL.revokeObjectURL(url);
    setStatus({ type: 'success', text: 'Exported rules configuration JSON file.' });
  };

  const handleImportJson = async (file) => {
    if (!file) return;
    try {
      const text = await file.text();
      const parsed = JSON.parse(text);
      const sanitized = sanitizeFyugpRulesConfig(parsed);
      setDraft(sanitized);
      setIsDirty(true);
      setStatus({ type: 'success', text: `Imported "${file.name}". Review and click "Save & Apply Rules".` });
    } catch (err) {
      setStatus({ type: 'error', text: err?.message || 'Invalid rules JSON file.' });
    } finally {
      if (importInputRef.current) importInputRef.current.value = '';
    }
  };

  const liveTestResult = detectProgrammeStream(testTerm, draft);
  const liveTestPalette = (() => {
    const m = draft.streams.find((s) => s.id === liveTestResult.tag);
    return STREAM_COLOR_PALETTES[m?.color || 'slate'] || STREAM_COLOR_PALETTES.slate;
  })();

  const renderNumberField = (key, label, { step = 1, hint = '' } = {}) => {
    const overridden = isRuleOverridden(key);
    return (
      <div key={key}>
        <label style={editorStyles.fieldLabel}>
          {label}
          {overridden && (
            <span style={{ color: '#0d9488', marginLeft: '5px', fontWeight: 800 }}>• Custom</span>
          )}
        </label>
        <input
          type="number"
          step={step}
          value={getRuleValue(key)}
          onChange={(e) => setRuleValue(key, e.target.value)}
          style={{
            ...editorStyles.input,
            borderColor: overridden ? '#0d9488' : 'var(--line)'
          }}
        />
        {hint && (
          <div style={{ fontSize: '10.5px', color: 'var(--muted)', marginTop: '2px' }}>{hint}</div>
        )}
      </div>
    );
  };

  const renderScopeBar = () => (
    <div style={{
      display: 'flex',
      justifyContent: 'space-between',
      alignItems: 'center',
      gap: '8px',
      flexWrap: 'wrap',
      padding: '10px 12px',
      borderRadius: '10px',
      border: '1px solid var(--line)',
      backgroundColor: 'var(--bg)'
    }}>
      <div style={{ display: 'flex', gap: '6px', flexWrap: 'wrap', alignItems: 'center' }}>
        <span style={{ fontSize: '11.5px', fontWeight: 700, color: 'var(--muted)', marginRight: '2px' }}>
          Editing Rules For:
        </span>
        <button
          type="button"
          onClick={() => setRuleScope('BASE')}
          style={{
            ...editorStyles.btn,
            padding: '4px 10px',
            fontSize: '11.5px',
            borderRadius: '999px',
            borderColor: ruleScope === 'BASE' ? 'var(--accent)' : 'var(--line)',
            backgroundColor: ruleScope === 'BASE' ? 'var(--accent-soft)' : 'var(--panel)',
            color: ruleScope === 'BASE' ? 'var(--accent-glow, var(--accent))' : 'var(--ink)'
          }}
        >
          Base Rules (All Streams)
        </button>
        {draft.streams.map((s) => {
          const active = ruleScope === s.id;
          const hasOv = draft.streamOverrides?.[s.id] && Object.keys(draft.streamOverrides[s.id]).length > 0;
          const p = STREAM_COLOR_PALETTES[s.color] || STREAM_COLOR_PALETTES.slate;
          return (
            <button
              key={s.id}
              type="button"
              onClick={() => setRuleScope(s.id)}
              style={{
                ...editorStyles.btn,
                padding: '4px 10px',
                fontSize: '11.5px',
                borderRadius: '999px',
                borderColor: active ? p.border : 'var(--line)',
                backgroundColor: active ? p.bg : 'var(--panel)',
                color: active ? p.color : 'var(--ink)'
              }}
            >
              {s.id}
              {hasOv && <span style={{ width: '6px', height: '6px', borderRadius: '50%', backgroundColor: '#0d9488' }} />}
            </button>
          );
        })}
      </div>

      {isStreamScope && hasStreamOverride && (
        <button
          type="button"
          style={{ ...editorStyles.btn, padding: '4px 9px', fontSize: '11px', color: '#dc2626' }}
          onClick={clearCurrentStreamOverride}
        >
          Reset {ruleScope} Overrides
        </button>
      )}
    </div>
  );

  return (
    <div style={editorStyles.container}>
      <input
        ref={importInputRef}
        type="file"
        accept=".json,application/json"
        onChange={(e) => handleImportJson(e.target.files?.[0])}
        style={{ display: 'none' }}
      />

      {/* Header Action Bar */}
      <div style={{ display: 'flex', justifyContent: 'space-between', alignItems: 'center', flexWrap: 'wrap', gap: '10px' }}>
        <div style={{ display: 'flex', alignItems: 'center', gap: '9px' }}>
          <div style={{
            width: '34px',
            height: '34px',
            borderRadius: '9px',
            backgroundColor: 'var(--accent-soft)',
            color: 'var(--accent-glow, var(--accent))',
            display: 'flex',
            alignItems: 'center',
            justifyContent: 'center'
          }}>
            <SlidersHorizontal size={17} />
          </div>
          <div>
            <h3 style={{ margin: 0, fontSize: '15px', fontWeight: 800 }}>
              Configurable FYUGP / FYIMP / SLL Rules
            </h3>
            <p style={{ margin: '2px 0 0 0', fontSize: '11.5px', color: 'var(--muted)' }}>
              Customize stream keywords, priority, credit targets, pathway thresholds, per-stream overrides, and KKS rules.
            </p>
          </div>
        </div>

        <div style={{ display: 'flex', gap: '6px', flexWrap: 'wrap', alignItems: 'center' }}>
          <button type="button" style={editorStyles.btn} onClick={handleExportJson}>
            <Download size={13} /> Export JSON
          </button>
          <button type="button" style={editorStyles.btn} onClick={() => importInputRef.current?.click()}>
            <Upload size={13} /> Import JSON
          </button>
          {!confirmReset ? (
            <button type="button" style={editorStyles.btn} onClick={() => setConfirmReset(true)}>
              <RotateCcw size={13} /> Reset Defaults
            </button>
          ) : (
            <>
              <button type="button" style={editorStyles.dangerBtn} onClick={handleResetDefaults}>
                Confirm Reset
              </button>
              <button type="button" style={editorStyles.btn} onClick={() => setConfirmReset(false)}>
                Cancel
              </button>
            </>
          )}
          <button
            type="button"
            style={{ ...editorStyles.primaryBtn, opacity: isDirty ? 1 : 0.85 }}
            onClick={handleSave}
          >
            <Save size={13} /> {isDirty ? 'Save & Apply Rules*' : 'Save & Apply Rules'}
          </button>
          {onClose && (
            <button
              type="button"
              onClick={onClose}
              aria-label="Close rules editor"
              style={{ ...editorStyles.btn, padding: '6px' }}
            >
              <X size={16} />
            </button>
          )}
        </div>
      </div>

      {/* Status alert */}
      {status && (
        <div
          role="status"
          style={{
            display: 'flex',
            alignItems: 'center',
            gap: '8px',
            padding: '9px 12px',
            borderRadius: '9px',
            fontSize: '12px',
            fontWeight: 600,
            backgroundColor: status.type === 'error' ? 'rgba(239, 68, 68, 0.1)' : 'rgba(16, 185, 129, 0.12)',
            border: `1px solid ${status.type === 'error' ? 'rgba(239, 68, 68, 0.3)' : 'rgba(16, 185, 129, 0.3)'}`,
            color: status.type === 'error' ? '#dc2626' : '#059669'
          }}
        >
          {status.type === 'error' ? <AlertCircle size={15} /> : <CheckCircle2 size={15} />}
          <span>{status.text}</span>
        </div>
      )}

      {/* Sub-tabs */}
      <div style={{ display: 'flex', gap: '6px', flexWrap: 'wrap', borderBottom: '1px solid var(--line)', paddingBottom: '10px' }}>
        {TABS.map((tab) => {
          const Icon = tab.icon;
          const active = activeTab === tab.key;
          return (
            <button
              key={tab.key}
              type="button"
              onClick={() => setActiveTab(tab.key)}
              style={{
                ...editorStyles.btn,
                padding: '6px 12px',
                fontSize: '12px',
                borderColor: active ? 'var(--accent)' : 'var(--line)',
                backgroundColor: active ? 'var(--accent-soft)' : 'var(--panel)',
                color: active ? 'var(--accent-glow, var(--accent))' : 'var(--muted)'
              }}
            >
              <Icon size={13} /> {tab.label}
            </button>
          );
        })}
      </div>

      {/* Tab 1: Stream Detection */}
      {activeTab === 'streams' && (
        <div style={{ display: 'flex', flexDirection: 'column', gap: '12px' }}>
          <div style={editorStyles.card}>
            <h4 style={editorStyles.sectionTitle}>
              Stream Priority &amp; Keyword Rules (Top Match Wins Primary Tag)
            </h4>
            <p style={{ margin: '0 0 12px 0', fontSize: '11.5px', color: 'var(--muted)' }}>
              When a <strong>Program Term Name</strong> matches multiple streams (e.g. an SLL-FYUGP student), the higher-ranked enabled stream becomes the primary tag and all matching tags are kept.
            </p>

            <div style={{ display: 'flex', flexDirection: 'column', gap: '9px' }}>
              {draft.streams.map((stream, idx) => {
                const pal = STREAM_COLOR_PALETTES[stream.color] || STREAM_COLOR_PALETTES.slate;
                return (
                  <div
                    key={stream.id}
                    style={{
                      border: `1px solid ${stream.enabled ? pal.border : 'var(--line)'}`,
                      backgroundColor: 'var(--bg)',
                      borderRadius: '10px',
                      padding: '10px 12px',
                      display: 'grid',
                      gridTemplateColumns: 'auto 1fr 1.6fr auto auto',
                      gap: '10px',
                      alignItems: 'center',
                      opacity: stream.enabled ? 1 : 0.6
                    }}
                  >
                    <div style={{ display: 'flex', flexDirection: 'column', gap: '4px', alignItems: 'center' }}>
                      <span style={{
                        padding: '3px 8px',
                        borderRadius: '999px',
                        fontSize: '11px',
                        fontWeight: 800,
                        backgroundColor: pal.bg,
                        border: `1px solid ${pal.border}`,
                        color: pal.color
                      }}>
                        #{idx + 1} {stream.id}
                      </span>
                      <label style={{ fontSize: '10.5px', color: 'var(--muted)', display: 'inline-flex', alignItems: 'center', gap: '4px', cursor: 'pointer' }}>
                        <input
                          type="checkbox"
                          checked={stream.enabled !== false}
                          onChange={(e) => updateStreamField(idx, 'enabled', e.target.checked)}
                        />
                        Active
                      </label>
                    </div>

                    <div>
                      <label style={editorStyles.fieldLabel}>Display Label</label>
                      <input
                        type="text"
                        value={stream.label}
                        onChange={(e) => updateStreamField(idx, 'label', e.target.value)}
                        style={editorStyles.input}
                      />
                    </div>

                    <div>
                      <label style={editorStyles.fieldLabel}>Match Keywords (comma-separated)</label>
                      <input
                        type="text"
                        value={Array.isArray(stream.keywords) ? stream.keywords.join(', ') : ''}
                        onChange={(e) => updateStreamField(idx, 'keywords', splitCsvList(e.target.value, { upper: true }))}
                        style={editorStyles.input}
                      />
                    </div>

                    <div>
                      <label style={editorStyles.fieldLabel}>Badge Color</label>
                      <select
                        value={stream.color}
                        onChange={(e) => updateStreamField(idx, 'color', e.target.value)}
                        style={{ ...editorStyles.input, width: '112px' }}
                      >
                        {Object.entries(STREAM_COLOR_PALETTES).map(([k, v]) => (
                          <option key={k} value={k}>{v.label}</option>
                        ))}
                      </select>
                    </div>

                    <div style={{ display: 'flex', gap: '4px', alignItems: 'center' }}>
                      <button
                        type="button"
                        disabled={idx === 0}
                        onClick={() => moveStream(idx, -1)}
                        title="Move priority up"
                        style={{ ...editorStyles.btn, padding: '5px', opacity: idx === 0 ? 0.4 : 1 }}
                      >
                        <ArrowUp size={13} />
                      </button>
                      <button
                        type="button"
                        disabled={idx === draft.streams.length - 1}
                        onClick={() => moveStream(idx, 1)}
                        title="Move priority down"
                        style={{ ...editorStyles.btn, padding: '5px', opacity: idx === draft.streams.length - 1 ? 0.4 : 1 }}
                      >
                        <ArrowDown size={13} />
                      </button>
                      <button
                        type="button"
                        disabled={draft.streams.length <= 1}
                        onClick={() => removeStream(idx)}
                        title="Remove stream"
                        style={{ ...editorStyles.btn, padding: '5px', color: '#dc2626', opacity: draft.streams.length <= 1 ? 0.4 : 1 }}
                      >
                        <Trash2 size={13} />
                      </button>
                    </div>
                  </div>
                );
              })}
            </div>

            {/* Add new custom stream */}
            <div style={{ marginTop: '14px', paddingTop: '12px', borderTop: '1px dashed var(--line)' }}>
              <div style={{ fontSize: '12px', fontWeight: 700, marginBottom: '8px' }}>+ Add Custom Programme Stream</div>
              <div style={{ display: 'grid', gridTemplateColumns: '120px 1fr 1.4fr 120px auto', gap: '8px', alignItems: 'end' }}>
                <div>
                  <label style={editorStyles.fieldLabel}>Code</label>
                  <input
                    type="text"
                    placeholder="e.g. BVOC"
                    value={newStreamId}
                    onChange={(e) => setNewStreamId(e.target.value)}
                    style={editorStyles.input}
                  />
                </div>
                <div>
                  <label style={editorStyles.fieldLabel}>Display Label</label>
                  <input
                    type="text"
                    placeholder="B.Voc Programme"
                    value={newStreamLabel}
                    onChange={(e) => setNewStreamLabel(e.target.value)}
                    style={editorStyles.input}
                  />
                </div>
                <div>
                  <label style={editorStyles.fieldLabel}>Keywords (comma-separated)</label>
                  <input
                    type="text"
                    placeholder="BVOC, B.VOC, VOCATIONAL"
                    value={newStreamKeywords}
                    onChange={(e) => setNewStreamKeywords(e.target.value)}
                    style={editorStyles.input}
                  />
                </div>
                <div>
                  <label style={editorStyles.fieldLabel}>Color</label>
                  <select
                    value={newStreamColor}
                    onChange={(e) => setNewStreamColor(e.target.value)}
                    style={editorStyles.input}
                  >
                    {Object.entries(STREAM_COLOR_PALETTES).map(([k, v]) => (
                      <option key={k} value={k}>{v.label}</option>
                    ))}
                  </select>
                </div>
                <button type="button" style={editorStyles.primaryBtn} onClick={handleAddStream}>
                  <Plus size={13} /> Add
                </button>
              </div>
            </div>
          </div>

          {/* Live Stream Tester */}
          <div style={editorStyles.card}>
            <h4 style={editorStyles.sectionTitle}>Live Stream Detection Tester</h4>
            <input
              type="text"
              value={testTerm}
              onChange={(e) => setTestTerm(e.target.value)}
              placeholder="Paste any Program Term Name to test live matching..."
              style={editorStyles.input}
            />
            <div style={{ marginTop: '9px', display: 'flex', gap: '10px', flexWrap: 'wrap', alignItems: 'center', fontSize: '12px' }}>
              <span style={{ color: 'var(--muted)' }}>Detected Primary Tag:</span>
              <span style={{
                padding: '3px 10px',
                borderRadius: '999px',
                fontWeight: 800,
                backgroundColor: liveTestPalette.bg,
                border: `1px solid ${liveTestPalette.border}`,
                color: liveTestPalette.color
              }}>
                {liveTestResult.tag}
              </span>
              <span style={{ color: 'var(--muted)' }}>
                All Matching Tags: <strong>{liveTestResult.tags.length > 0 ? liveTestResult.tags.join(', ') : 'None (Other)'}</strong>
              </span>
              {liveTestResult.admissionYearFromTerm && (
                <span style={{ color: 'var(--muted)' }}>
                  Admission Year: <strong>{liveTestResult.admissionYearFromTerm}</strong>
                </span>
              )}
            </div>
          </div>
        </div>
      )}

      {/* Tab 2: Credits & Exit Rules */}
      {activeTab === 'credits' && (
        <div style={{ display: 'flex', flexDirection: 'column', gap: '12px' }}>
          {renderScopeBar()}
          <div style={editorStyles.card}>
            <h4 style={editorStyles.sectionTitle}>3-Year &amp; 4-Year Exit Credit Targets</h4>
            <div style={editorStyles.fieldGrid}>
              {renderNumberField('EXIT_3YR_MIN_CREDITS', '3-Yr Exit Min Credits')}
              {renderNumberField('EXIT_3YR_MAX_CREDITS', '3-Yr Exit Max Extra Credits')}
              {renderNumberField('EXIT_4YR_MIN_CREDITS', '4-Yr Exit Min Credits')}
              {renderNumberField('EXIT_4YR_SEM78_CREDITS', 'Sem 7–8 Min Credits')}
              {renderNumberField('EXIT_4YR_MAX_CREDITS', '4-Yr Exit Max Extra Credits')}
              {renderNumberField('MAX_YEARS_DURATION', 'Max Duration (Years)')}
              {renderNumberField('FAST_TRACK_SEMESTERS', 'Fast-Track Exit (Semesters)')}
            </div>
          </div>

          <div style={editorStyles.card}>
            <h4 style={editorStyles.sectionTitle}>Course Credit Weights &amp; Internship</h4>
            <div style={editorStyles.fieldGrid}>
              {renderNumberField('FOUNDATION_COURSE_CREDITS', 'Foundation Course Credits (AEC/MDC/VAC/SEC)', { step: 0.5 })}
              {renderNumberField('DISCIPLINE_COURSE_CREDITS', 'Discipline Course Credits (DSC/DSE)', { step: 0.5 })}
              {renderNumberField('INTERNSHIP_CREDITS', 'Internship Credits')}
              {renderNumberField('INTERNSHIP_MAX_MARKS', 'Internship Max Marks')}
              <div style={{ display: 'flex', alignItems: 'center', paddingTop: '18px' }}>
                <label style={{ display: 'inline-flex', alignItems: 'center', gap: '7px', fontSize: '12px', fontWeight: 700, cursor: 'pointer' }}>
                  <input
                    type="checkbox"
                    checked={getRuleValue('INTERNSHIP_REQUIRED') !== false}
                    onChange={(e) => setRuleValue('INTERNSHIP_REQUIRED', e.target.checked, { isBoolean: true })}
                  />
                  Internship Mandatory for Exit
                  {isRuleOverridden('INTERNSHIP_REQUIRED') && (
                    <span style={{ color: '#0d9488', fontWeight: 800 }}>• Custom</span>
                  )}
                </label>
              </div>
            </div>
          </div>

          <div style={editorStyles.card}>
            <h4 style={editorStyles.sectionTitle}>General Foundation Minimum Credits</h4>
            <div style={editorStyles.fieldGrid}>
              {renderNumberField('FOUNDATION_TOTAL_CREDITS', 'Foundation Total Min Credits')}
              {['AEC', 'MDC', 'VAC', 'SEC'].map((cat) => {
                const ov = isFoundationOverridden(cat);
                return (
                  <div key={cat}>
                    <label style={editorStyles.fieldLabel}>
                      {cat} Min Credits
                      {ov && <span style={{ color: '#0d9488', marginLeft: '5px', fontWeight: 800 }}>• Custom</span>}
                    </label>
                    <input
                      type="number"
                      value={getFoundationValue(cat)}
                      onChange={(e) => setFoundationValue(cat, e.target.value)}
                      style={{ ...editorStyles.input, borderColor: ov ? '#0d9488' : 'var(--line)' }}
                    />
                  </div>
                );
              })}
            </div>
          </div>

          <div style={editorStyles.card}>
            <h4 style={editorStyles.sectionTitle}>4th-Year Honours with Research Gate (Clause 3.10)</h4>
            <div style={editorStyles.fieldGrid}>
              {renderNumberField('RESEARCH_MIN_PERCENT', 'Min Cumulative % (Sem 1–6)', { step: 0.5 })}
              {renderNumberField('RESEARCH_MIN_CGPA', 'Min Estimated CGPA', { step: 0.1 })}
            </div>
          </div>
        </div>
      )}

      {/* Tab 3: Pathway Thresholds */}
      {activeTab === 'pathways' && (
        <div style={{ display: 'flex', flexDirection: 'column', gap: '12px' }}>
          {renderScopeBar()}
          <div style={editorStyles.card}>
            <h4 style={editorStyles.sectionTitle}>Completed 3-Year Discipline Pathway Thresholds</h4>
            <div style={editorStyles.fieldGrid}>
              {renderNumberField('DISCIPLINE_3YR_MIN_CREDITS', 'Total Discipline Min Credits')}
              {renderNumberField('MULTIDISC_MIN_CREDITS_WITH_INTERNSHIP', 'Multidisciplinary (+ Internship) Min')}
              {renderNumberField('MAJOR_MIN_CREDITS', 'Major Min Credits')}
              {renderNumberField('MAJOR_LEVEL_300_PLUS_MIN_COURSES', 'Single Major L300+ Min Courses')}
              {renderNumberField('SINGLE_MAJOR_OTHER_DISCIPLINES_CREDITS', 'Single Major Other Disciplines Cr')}
              {renderNumberField('MINOR_MIN_CREDITS', 'Minor Min Credits')}
              {renderNumberField('MULTI_DISC_EACH_MINOR_CREDITS', 'Multi-Discipline Each Minor Cr')}
              {renderNumberField('DOUBLE_MAJOR_B_MIN_CREDITS', 'Double Major B Min Credits')}
              {renderNumberField('DOUBLE_MAJOR_B_HONOURS_BRIDGE_CREDITS', 'Major B Honours Bridge Cr (Cl. 14.4)')}
            </div>
          </div>

          <div style={editorStyles.card}>
            <h4 style={editorStyles.sectionTitle}>In-Progress Pathway Detection Thresholds (Sem 1–5)</h4>
            <p style={{ margin: '0 0 10px 0', fontSize: '11.5px', color: 'var(--muted)' }}>
              Controls how students who have not yet reached 92 discipline credits are grouped into current in-progress pathways.
            </p>
            <div style={editorStyles.fieldGrid}>
              {renderNumberField('IN_PROGRESS_DOUBLE_MAJOR_MIN_B', 'Double Major: Min Major B Credits')}
              {renderNumberField('IN_PROGRESS_DOUBLE_MAJOR_RATIO_MIN_B', 'Double Major Ratio Check: Min B Cr')}
              {renderNumberField('IN_PROGRESS_DOUBLE_MAJOR_RATIO', 'Double Major Ratio (B / A)', { step: 0.05, hint: 'e.g. 0.7 = 70% of Major A' })}
              {renderNumberField('IN_PROGRESS_MULTI_DISC_MIN_EACH_MINOR', 'Major + Multi-Disc: Min Each Minor Cr')}
              {renderNumberField('IN_PROGRESS_MINOR_MIN_B', 'Major + Minor: Min Minor Credits')}
              {renderNumberField('IN_PROGRESS_BALANCED_MULTIDISC_MAX_GAP', 'Balanced Multidisc Max Cr Gap', { hint: 'Max gap between Top 3 subjects' })}
            </div>
          </div>
        </div>
      )}

      {/* Tab 4: KKS (MDC 3) Rules */}
      {activeTab === 'kks' && (
        <div style={{ display: 'flex', flexDirection: 'column', gap: '12px' }}>
          {renderScopeBar()}
          <div style={editorStyles.card}>
            <div style={{ display: 'flex', justifyContent: 'space-between', alignItems: 'center', flexWrap: 'wrap', gap: '8px', marginBottom: '12px' }}>
              <h4 style={{ ...editorStyles.sectionTitle, margin: 0 }}>Kerala Knowledge System (MDC 3) Rules</h4>
              <label style={{ display: 'inline-flex', alignItems: 'center', gap: '7px', fontSize: '12px', fontWeight: 700, cursor: 'pointer' }}>
                <input
                  type="checkbox"
                  checked={getRuleValue('KKS_REQUIRED') !== false}
                  onChange={(e) => setRuleValue('KKS_REQUIRED', e.target.checked, { isBoolean: true })}
                />
                KKS Mandatory for 3-Year Exit ({ruleScope === 'BASE' ? 'All Streams' : ruleScope})
                {isRuleOverridden('KKS_REQUIRED') && (
                  <span style={{ color: '#0d9488', fontWeight: 800 }}>• Custom</span>
                )}
              </label>
            </div>

            <div style={{ display: 'flex', flexDirection: 'column', gap: '12px' }}>
              <div style={{ maxWidth: '220px' }}>
                <label style={editorStyles.fieldLabel}>Language MDC KKS Semester (0 = disable)</label>
                <input
                  type="number"
                  min={0}
                  max={8}
                  value={draft.kks?.semesterNumber ?? 3}
                  onChange={(e) =>
                    updateDraft((prev) => ({
                      ...prev,
                      kks: { ...prev.kks, semesterNumber: Number(e.target.value) || 0 }
                    }))
                  }
                  style={editorStyles.input}
                />
              </div>

              <div>
                <label style={editorStyles.fieldLabel}>Language Subject Codes (comma-separated)</label>
                <textarea
                  rows={2}
                  value={(draft.kks?.languageSubjectCodes || []).join(', ')}
                  onChange={(e) =>
                    updateDraft((prev) => ({
                      ...prev,
                      kks: {
                        ...prev.kks,
                        languageSubjectCodes: splitCsvList(e.target.value, { upper: true })
                      }
                    }))
                  }
                  style={{ ...editorStyles.input, resize: 'vertical' }}
                />
              </div>

              <div>
                <label style={editorStyles.fieldLabel}>Explicit Approved KKS Course Codes (comma or newline separated)</label>
                <textarea
                  rows={2}
                  value={(draft.kks?.explicitCourseCodes || []).join(', ')}
                  onChange={(e) =>
                    updateDraft((prev) => ({
                      ...prev,
                      kks: {
                        ...prev.kks,
                        explicitCourseCodes: splitCsvList(e.target.value, { upper: true })
                      }
                    }))
                  }
                  style={{ ...editorStyles.input, resize: 'vertical' }}
                />
              </div>

              <div>
                <label style={editorStyles.fieldLabel}>KKS Title Keywords (comma-separated)</label>
                <textarea
                  rows={2}
                  value={(draft.kks?.titleKeywords || []).join(', ')}
                  onChange={(e) =>
                    updateDraft((prev) => ({
                      ...prev,
                      kks: {
                        ...prev.kks,
                        titleKeywords: splitCsvList(e.target.value, { upper: false })
                      }
                    }))
                  }
                  style={{ ...editorStyles.input, resize: 'vertical' }}
                />
              </div>
            </div>
          </div>
        </div>
      )}
    </div>
  );
};

export default FyugpRulesEditor;
