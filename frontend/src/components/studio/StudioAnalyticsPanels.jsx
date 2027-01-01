import { useState, useRef } from 'react';
import {
  Sparkles,
  Plus,
  Trash2,
  ChevronDown,
  ChevronRight,
  ChevronLeft,
  Grid3x3,
  Link2,
  Upload,
  Download,
  Pencil,
  Layers,
  Copy,
  Eye,
  EyeOff,
  X,
  Zap,
  CheckCircle2,
  AlertTriangle
} from 'lucide-react';
import {
  DERIVED_FIELD_RECIPES,
  buildDerivedFieldFromRecipe,
  generateLookupTemplateRows
} from '../../utils/reportStudioAnalytics';
import { exportLookupTemplateXlsx } from '../../utils/reportStudioExport';
import { toast } from '../ui/feedback';
import useEscapeKey from '../../utils/useEscapeKey';

const labelStyle = {
  display: 'block',
  fontSize: '10.5px',
  fontWeight: 700,
  color: 'var(--muted)',
  marginBottom: '3px',
  textTransform: 'uppercase',
  letterSpacing: '0.025em'
};

const inputStyle = {
  width: '100%',
  fontSize: '12px',
  padding: '5px 8px',
  borderRadius: '6px',
  border: '1px solid var(--line)',
  background: 'var(--bg)',
  color: 'var(--ink)',
  boxSizing: 'border-box'
};

const cardStyle = {
  padding: '11px',
  borderRadius: '9px',
  border: '1px solid var(--line)',
  background: 'var(--bg)',
  display: 'flex',
  flexDirection: 'column',
  gap: '8px'
};

const RULE_OPS = [
  { value: 'equals', label: '=' },
  { value: 'not_equals', label: '≠' },
  { value: 'contains', label: 'Contains' },
  { value: 'not_contains', label: 'Not Contains' },
  { value: 'starts_with', label: 'Starts With' },
  { value: 'regex', label: 'Regex' },
  { value: 'is_blank', label: 'Blank' },
  { value: 'not_blank', label: 'Not Blank' },
  { value: 'gt', label: '>' },
  { value: 'gte', label: '≥' },
  { value: 'lt', label: '<' },
  { value: 'lte', label: '≤' }
];

const uid = (p) => `${p}_${Date.now()}_${Math.random().toString(36).slice(2, 6)}`;

// ---------------------------------------------------------------------------
// 1. DERIVED / CLASSIFICATION FIELDS PANEL
// ---------------------------------------------------------------------------

export const DerivedFieldsPanel = ({
  derivedFields = [],
  sourceColumns = [],
  onChange
}) => {
  const [open, setOpen] = useState(derivedFields.length > 0);
  const [expandedId, setExpandedId] = useState(null);

  const addRecipe = (recipeId) => {
    const field = buildDerivedFieldFromRecipe(recipeId, sourceColumns, { homeState: 'Kerala', homeCountry: 'India' });
    // Ensure unique name
    const existing = new Set(derivedFields.map((d) => String(d.name || '').toLowerCase()));
    let nextName = field.name;
    let n = 2;
    while (existing.has(nextName.toLowerCase())) {
      nextName = `${field.name} ${n}`;
      n += 1;
    }
    field.name = nextName;
    onChange([...derivedFields, field]);
    setExpandedId(field.id);
    setOpen(true);
    toast.success(`Added derived field "${field.name}".`);
  };

  const updateField = (id, patch) => {
    onChange(derivedFields.map((f) => (f.id === id ? { ...f, ...patch } : f)));
  };

  const removeField = (id) => {
    onChange(derivedFields.filter((f) => f.id !== id));
    if (expandedId === id) setExpandedId(null);
  };

  return (
    <div style={cardStyle}>
      <button
        type="button"
        onClick={() => setOpen((o) => !o)}
        style={{
          display: 'flex',
          alignItems: 'center',
          justifyContent: 'space-between',
          background: 'none',
          border: 'none',
          padding: 0,
          cursor: 'pointer',
          color: 'var(--ink)',
          boxShadow: 'none',
          width: '100%'
        }}
      >
        <span style={{ fontSize: '12px', fontWeight: 800, display: 'inline-flex', alignItems: 'center', gap: '6px' }}>
          <Sparkles size={13} color="var(--accent)" /> Derived Fields ({derivedFields.length})
        </span>
        {open ? <ChevronDown size={14} color="var(--muted)" /> : <ChevronRight size={14} color="var(--muted)" />}
      </button>

      {open && (
        <div style={{ display: 'flex', flexDirection: 'column', gap: '8px' }}>
          <div style={{ fontSize: '10.5px', color: 'var(--muted)', lineHeight: 1.35 }}>
            Create reusable classification columns (e.g. Domicile, Year of Study, PwD, Score Bands) before filtering or pivoting.
          </div>

          {/* Recipe Quick-Add Pills */}
          <div style={{ display: 'flex', flexWrap: 'wrap', gap: '4px' }}>
            {DERIVED_FIELD_RECIPES.map((rec) => (
              <button
                key={rec.id}
                type="button"
                onClick={() => addRecipe(rec.id)}
                title={rec.label}
                style={{
                  padding: '3px 7px',
                  fontSize: '10.5px',
                  fontWeight: 700,
                  borderRadius: '999px',
                  border: '1px solid var(--line)',
                  background: 'var(--accent-soft)',
                  color: 'var(--accent)',
                  cursor: 'pointer',
                  boxShadow: 'none'
                }}
              >
                + {rec.shortLabel}
              </button>
            ))}
          </div>

          {/* Configured Derived Fields */}
          {derivedFields.map((df) => {
            const isExp = expandedId === df.id;
            return (
              <div
                key={df.id}
                style={{
                  borderRadius: '7px',
                  border: '1px solid var(--line)',
                  background: 'var(--panel)',
                  overflow: 'hidden'
                }}
              >
                <div
                  style={{ display: 'flex', alignItems: 'center', gap: '6px', padding: '6px 8px', cursor: 'pointer' }}
                  onClick={() => setExpandedId(isExp ? null : df.id)}
                >
                  <input
                    type="checkbox"
                    checked={df.enabled !== false}
                    onClick={(e) => e.stopPropagation()}
                    onChange={(e) => updateField(df.id, { enabled: e.target.checked })}
                    style={{ accentColor: 'var(--accent)' }}
                  />
                  <div style={{ flex: 1, minWidth: 0 }}>
                    <div style={{ fontSize: '11.5px', fontWeight: 700, color: 'var(--ink)', overflow: 'hidden', textOverflow: 'ellipsis', whiteSpace: 'nowrap' }}>
                      {df.name}
                    </div>
                    <div style={{ fontSize: '9.5px', color: 'var(--muted)' }}>
                      {df.mode === 'regex_extract' ? 'Regex Extract' : df.mode === 'bucket' ? 'Numeric Buckets' : df.mode === 'coalesce' ? 'First Non-Blank' : `IF/ELSE (${(df.rules || []).length} rules)`}
                    </div>
                  </div>
                  <button
                    type="button"
                    onClick={(e) => { e.stopPropagation(); removeField(df.id); }}
                    style={{ background: 'none', border: 'none', color: 'var(--danger)', cursor: 'pointer', padding: '2px', boxShadow: 'none' }}
                  >
                    <Trash2 size={12} />
                  </button>
                </div>

                {isExp && (
                  <div style={{ padding: '8px', borderTop: '1px solid var(--line)', display: 'flex', flexDirection: 'column', gap: '7px', background: 'var(--bg)' }}>
                    <div style={{ display: 'grid', gridTemplateColumns: '1fr 120px', gap: '6px' }}>
                      <div>
                        <label style={labelStyle}>Output Column Name</label>
                        <input
                          type="text"
                          value={df.name || ''}
                          onChange={(e) => updateField(df.id, { name: e.target.value })}
                          style={{ ...inputStyle, fontWeight: 700, background: 'var(--panel)' }}
                        />
                      </div>
                      <div>
                        <label style={labelStyle}>Mode</label>
                        <select
                          value={df.mode || 'rules'}
                          onChange={(e) => updateField(df.id, { mode: e.target.value })}
                          style={{ ...inputStyle, background: 'var(--panel)' }}
                        >
                          <option value="rules">IF / ELSE</option>
                          <option value="regex_extract">Regex</option>
                          <option value="coalesce">Coalesce</option>
                          <option value="bucket">Buckets</option>
                        </select>
                      </div>
                    </div>

                    {/* Home State quick helper for Domicile */}
                    {df.homeState !== undefined && df.mode === 'rules' && (
                      <div style={{ display: 'grid', gridTemplateColumns: '1fr 1fr', gap: '6px' }}>
                        <div>
                          <label style={labelStyle}>Home State</label>
                          <input
                            type="text"
                            value={df.homeState || 'Kerala'}
                            onChange={(e) => {
                              const nextHome = e.target.value;
                              const rebuilt = buildDerivedFieldFromRecipe('domicile', sourceColumns, {
                                homeState: nextHome,
                                homeCountry: df.homeCountry || 'India'
                              });
                              updateField(df.id, { homeState: nextHome, rules: rebuilt.rules });
                            }}
                            style={{ ...inputStyle, background: 'var(--panel)' }}
                          />
                        </div>
                        <div>
                          <label style={labelStyle}>Home Country</label>
                          <input
                            type="text"
                            value={df.homeCountry || 'India'}
                            onChange={(e) => {
                              const nextCountry = e.target.value;
                              const rebuilt = buildDerivedFieldFromRecipe('domicile', sourceColumns, {
                                homeState: df.homeState || 'Kerala',
                                homeCountry: nextCountry
                              });
                              updateField(df.id, { homeCountry: nextCountry, rules: rebuilt.rules });
                            }}
                            style={{ ...inputStyle, background: 'var(--panel)' }}
                          />
                        </div>
                      </div>
                    )}

                    {/* REGEX EXTRACT */}
                    {df.mode === 'regex_extract' && (
                      <div style={{ display: 'flex', flexDirection: 'column', gap: '6px' }}>
                        <div style={{ display: 'grid', gridTemplateColumns: '1fr 1fr', gap: '5px' }}>
                          <div>
                            <label style={labelStyle}>Source Col</label>
                            <select value={df.sourceCol || ''} onChange={(e) => updateField(df.id, { sourceCol: e.target.value })} style={{ ...inputStyle, background: 'var(--panel)' }}>
                              {sourceColumns.map((c) => <option key={c} value={c}>{c}</option>)}
                            </select>
                          </div>
                          <div>
                            <label style={labelStyle}>Fallback Col</label>
                            <select value={df.fallbackCol || ''} onChange={(e) => updateField(df.id, { fallbackCol: e.target.value })} style={{ ...inputStyle, background: 'var(--panel)' }}>
                              <option value="">(None)</option>
                              {sourceColumns.map((c) => <option key={c} value={c}>{c}</option>)}
                            </select>
                          </div>
                        </div>
                        <div>
                          <label style={labelStyle}>Regex Pattern</label>
                          <input type="text" value={df.pattern || ''} onChange={(e) => updateField(df.id, { pattern: e.target.value })} style={{ ...inputStyle, fontFamily: 'monospace', fontSize: '11px', background: 'var(--panel)' }} />
                        </div>
                        <div style={{ display: 'grid', gridTemplateColumns: '1fr 1fr 1fr', gap: '5px', alignItems: 'end' }}>
                          <div>
                            <label style={labelStyle}>Prefix</label>
                            <input type="text" value={df.prefix || ''} onChange={(e) => updateField(df.id, { prefix: e.target.value })} style={{ ...inputStyle, background: 'var(--panel)' }} />
                          </div>
                          <div>
                            <label style={labelStyle}>Default</label>
                            <input type="text" value={df.defaultValue || ''} onChange={(e) => updateField(df.id, { defaultValue: e.target.value })} style={{ ...inputStyle, background: 'var(--panel)' }} />
                          </div>
                          <label style={{ display: 'inline-flex', alignItems: 'center', gap: '4px', fontSize: '10.5px', fontWeight: 700, paddingBottom: '6px', cursor: 'pointer' }}>
                            <input type="checkbox" checked={Boolean(df.normalizeRoman)} onChange={(e) => updateField(df.id, { normalizeRoman: e.target.checked })} style={{ accentColor: 'var(--accent)' }} />
                            I–V
                          </label>
                        </div>
                      </div>
                    )}

                    {/* NUMERIC BUCKETS */}
                    {df.mode === 'bucket' && (
                      <div style={{ display: 'flex', flexDirection: 'column', gap: '5px' }}>
                        <div>
                          <label style={labelStyle}>Numeric Column</label>
                          <select value={df.sourceCol || ''} onChange={(e) => updateField(df.id, { sourceCol: e.target.value })} style={{ ...inputStyle, background: 'var(--panel)' }}>
                            {sourceColumns.map((c) => <option key={c} value={c}>{c}</option>)}
                          </select>
                        </div>
                        {(df.bins || []).map((bn, bIdx) => (
                          <div key={bn.id || bIdx} style={{ display: 'grid', gridTemplateColumns: '55px 55px 1fr 22px', gap: '4px', alignItems: 'center' }}>
                            <input type="text" placeholder="Min" value={bn.min ?? ''} onChange={(e) => {
                              const bins = [...(df.bins || [])];
                              bins[bIdx] = { ...bn, min: e.target.value };
                              updateField(df.id, { bins });
                            }} style={{ ...inputStyle, padding: '3px 5px', fontSize: '11px', background: 'var(--panel)' }} />
                            <input type="text" placeholder="Max" value={bn.max ?? ''} onChange={(e) => {
                              const bins = [...(df.bins || [])];
                              bins[bIdx] = { ...bn, max: e.target.value };
                              updateField(df.id, { bins });
                            }} style={{ ...inputStyle, padding: '3px 5px', fontSize: '11px', background: 'var(--panel)' }} />
                            <input type="text" placeholder="Band Label" value={bn.label || ''} onChange={(e) => {
                              const bins = [...(df.bins || [])];
                              bins[bIdx] = { ...bn, label: e.target.value };
                              updateField(df.id, { bins });
                            }} style={{ ...inputStyle, padding: '3px 5px', fontSize: '11px', background: 'var(--panel)' }} />
                            <button type="button" onClick={() => updateField(df.id, { bins: df.bins.filter((_, i) => i !== bIdx) })} style={{ background: 'none', border: 'none', color: 'var(--danger)', cursor: 'pointer', padding: 0, boxShadow: 'none' }}><Trash2 size={11} /></button>
                          </div>
                        ))}
                        <button type="button" className="button secondary" onClick={() => updateField(df.id, { bins: [...(df.bins || []), { id: uid('bn'), label: 'New Band', min: '', max: '' }] })} style={{ padding: '3px 6px', fontSize: '10.5px' }}>+ Add Band</button>
                      </div>
                    )}

                    {/* COALESCE */}
                    {df.mode === 'coalesce' && (
                      <div style={{ display: 'flex', flexDirection: 'column', gap: '5px' }}>
                        <label style={labelStyle}>First Non-Blank From</label>
                        {(df.sourceCols || ['']).map((sc, sIdx) => (
                          <div key={sIdx} style={{ display: 'flex', gap: '4px' }}>
                            <select value={sc} onChange={(e) => {
                              const arr = [...(df.sourceCols || [])];
                              arr[sIdx] = e.target.value;
                              updateField(df.id, { sourceCols: arr });
                            }} style={{ ...inputStyle, flex: 1, padding: '4px', fontSize: '11px', background: 'var(--panel)' }}>
                              {sourceColumns.map((c) => <option key={c} value={c}>{c}</option>)}
                            </select>
                            <button type="button" onClick={() => updateField(df.id, { sourceCols: (df.sourceCols || []).filter((_, i) => i !== sIdx) })} style={{ background: 'none', border: 'none', color: 'var(--danger)', cursor: 'pointer', boxShadow: 'none' }}><Trash2 size={11} /></button>
                          </div>
                        ))}
                        <button type="button" className="button secondary" onClick={() => updateField(df.id, { sourceCols: [...(df.sourceCols || []), sourceColumns[0] || ''] })} style={{ padding: '3px 6px', fontSize: '10.5px' }}>+ Fallback Column</button>
                      </div>
                    )}

                    {/* RULES (IF / ELSE-IF) */}
                    {df.mode === 'rules' && (
                      <div style={{ display: 'flex', flexDirection: 'column', gap: '5px' }}>
                        {(df.rules || []).map((rule, rIdx) => (
                          <div key={rule.id || rIdx} style={{ padding: '6px', borderRadius: '6px', border: '1px solid var(--line)', background: 'var(--panel)', display: 'flex', flexDirection: 'column', gap: '4px' }}>
                            <div style={{ display: 'flex', justifyContent: 'space-between', alignItems: 'center', gap: '4px' }}>
                              <span style={{ fontSize: '9.5px', fontWeight: 800, color: 'var(--accent)' }}>
                                {rIdx === 0 ? 'IF' : 'ELSE IF'} →
                              </span>
                              <input
                                type="text"
                                value={rule.output ?? ''}
                                placeholder="Output label"
                                onChange={(e) => {
                                  const rules = [...df.rules];
                                  rules[rIdx] = { ...rule, output: e.target.value };
                                  updateField(df.id, { rules });
                                }}
                                style={{ ...inputStyle, flex: 1, padding: '2px 5px', fontSize: '11px', fontWeight: 700 }}
                              />
                              <button type="button" onClick={() => updateField(df.id, { rules: df.rules.filter((_, i) => i !== rIdx) })} style={{ background: 'none', border: 'none', color: 'var(--danger)', cursor: 'pointer', padding: '1px', boxShadow: 'none' }}><Trash2 size={11} /></button>
                            </div>
                            {(rule.conditions || []).map((c, cIdx) => (
                              <div key={cIdx} style={{ display: 'grid', gridTemplateColumns: '1fr 72px 1fr 16px', gap: '3px', alignItems: 'center' }}>
                                <select value={c.col || ''} onChange={(e) => {
                                  const rules = [...df.rules];
                                  const conds = [...rule.conditions];
                                  conds[cIdx] = { ...c, col: e.target.value };
                                  rules[rIdx] = { ...rule, conditions: conds };
                                  updateField(df.id, { rules });
                                }} style={{ ...inputStyle, padding: '2px 3px', fontSize: '10px' }}>
                                  {sourceColumns.map((col) => <option key={col} value={col}>{col}</option>)}
                                </select>
                                <select value={c.op || 'equals'} onChange={(e) => {
                                  const rules = [...df.rules];
                                  const conds = [...rule.conditions];
                                  conds[cIdx] = { ...c, op: e.target.value };
                                  rules[rIdx] = { ...rule, conditions: conds };
                                  updateField(df.id, { rules });
                                }} style={{ ...inputStyle, padding: '2px', fontSize: '10px' }}>
                                  {RULE_OPS.map((op) => <option key={op.value} value={op.value}>{op.label}</option>)}
                                </select>
                                <input
                                  type="text"
                                  disabled={c.op === 'is_blank' || c.op === 'not_blank'}
                                  value={c.val ?? ''}
                                  placeholder="Value"
                                  onChange={(e) => {
                                    const rules = [...df.rules];
                                    const conds = [...rule.conditions];
                                    conds[cIdx] = { ...c, val: e.target.value };
                                    rules[rIdx] = { ...rule, conditions: conds };
                                    updateField(df.id, { rules });
                                  }}
                                  style={{ ...inputStyle, padding: '2px 4px', fontSize: '10px' }}
                                />
                                <button type="button" onClick={() => {
                                  const rules = [...df.rules];
                                  rules[rIdx] = { ...rule, conditions: rule.conditions.filter((_, i) => i !== cIdx) };
                                  updateField(df.id, { rules });
                                }} style={{ background: 'none', border: 'none', color: 'var(--muted)', cursor: 'pointer', padding: 0, boxShadow: 'none' }}><X size={10} /></button>
                              </div>
                            ))}
                            <button type="button" onClick={() => {
                              const rules = [...df.rules];
                              rules[rIdx] = { ...rule, conditions: [...(rule.conditions || []), { col: sourceColumns[0] || '', op: 'equals', val: '' }] };
                              updateField(df.id, { rules });
                            }} style={{ alignSelf: 'flex-start', background: 'none', border: 'none', color: 'var(--accent)', fontSize: '10px', fontWeight: 700, cursor: 'pointer', padding: 0, boxShadow: 'none' }}>
                              + Condition
                            </button>
                          </div>
                        ))}
                        <div style={{ display: 'flex', gap: '5px', alignItems: 'center' }}>
                          <button type="button" className="button secondary" onClick={() => updateField(df.id, { rules: [...(df.rules || []), { id: uid('dr'), logic: 'AND', conditions: [{ col: sourceColumns[0] || '', op: 'equals', val: '' }], output: '' }] })} style={{ padding: '3px 7px', fontSize: '10.5px' }}>
                            + Rule Branch
                          </button>
                          <input
                            type="text"
                            value={df.defaultValue ?? ''}
                            placeholder="Else default..."
                            onChange={(e) => updateField(df.id, { defaultValue: e.target.value })}
                            style={{ ...inputStyle, flex: 1, padding: '3px 6px', fontSize: '11px', background: 'var(--panel)' }}
                          />
                        </div>
                      </div>
                    )}
                  </div>
                )}
              </div>
            );
          })}
        </div>
      )}
    </div>
  );
};

// ---------------------------------------------------------------------------
// 2. ADVANCED 2D CROSS-TAB & MULTI-BREAKDOWN PIVOT PANEL
// ---------------------------------------------------------------------------

export const AdvancedPivotPanel = ({
  pivot = {},
  sourceColumns = [],
  onChange
}) => {
  const rowCols = Array.isArray(pivot.rowCols) && pivot.rowCols.length > 0
    ? pivot.rowCols
    : (pivot.groupCol ? [pivot.groupCol] : []);
  const colPivotFields = Array.isArray(pivot.colPivotFields) ? pivot.colPivotFields : [];
  const mode = pivot.mode === 'crosstab' ? 'crosstab' : 'summary';

  const patch = (updates) => onChange({ ...pivot, ...updates });

  const setRowCols = (next) => patch({ rowCols: next, groupCol: next[0] || '' });

  return (
    <div style={cardStyle}>
      <label style={{ display: 'flex', alignItems: 'center', gap: '8px', cursor: 'pointer', fontSize: '12px', fontWeight: 800 }}>
        <input
          type="checkbox"
          checked={Boolean(pivot.enabled)}
          onChange={(e) => {
            const on = e.target.checked;
            const initialRow = rowCols.length > 0 ? rowCols : [sourceColumns[0] || ''].filter(Boolean);
            patch({ enabled: on, rowCols: initialRow, groupCol: initialRow[0] || '', mode: pivot.mode || 'summary' });
          }}
          style={{ accentColor: 'var(--accent)' }}
        />
        <Grid3x3 size={13} color="var(--accent)" /> Pivot &amp; 2D Cross-Tab Matrix
      </label>

      {pivot.enabled && (
        <div style={{ display: 'flex', flexDirection: 'column', gap: '9px' }}>
          {/* Mode Toggle */}
          <div style={{ display: 'grid', gridTemplateColumns: '1fr 1fr', gap: '4px', padding: '2px', background: 'var(--panel)', borderRadius: '7px', border: '1px solid var(--line)' }}>
            {[
              { id: 'summary', label: 'Row Summary' },
              { id: 'crosstab', label: '2D Cross-Tab' }
            ].map((m) => (
              <button
                key={m.id}
                type="button"
                onClick={() => {
                  const updates = { mode: m.id };
                  if (m.id === 'crosstab' && colPivotFields.length === 0 && sourceColumns.length > 1) {
                    updates.colPivotFields = [{ id: uid('cp'), col: sourceColumns[1] || sourceColumns[0], prefix: '', maxCategories: 12, includeOthers: true, sortBy: 'alpha' }];
                  }
                  patch(updates);
                }}
                style={{
                  padding: '5px',
                  fontSize: '11px',
                  fontWeight: 700,
                  borderRadius: '5px',
                  border: 'none',
                  cursor: 'pointer',
                  background: mode === m.id ? 'var(--accent)' : 'transparent',
                  color: mode === m.id ? '#fff' : 'var(--ink)',
                  boxShadow: 'none'
                }}
              >
                {m.label}
              </button>
            ))}
          </div>

          {/* Row Dimensions (1–3 levels) */}
          <div style={{ display: 'flex', flexDirection: 'column', gap: '4px' }}>
            <div style={{ display: 'flex', justifyContent: 'space-between', alignItems: 'center' }}>
              <span style={labelStyle}>Row Dimensions ({rowCols.length})</span>
              {rowCols.length < 3 && (
                <button
                  type="button"
                  onClick={() => setRowCols([...rowCols, sourceColumns[0] || ''])}
                  style={{ background: 'none', border: 'none', color: 'var(--accent)', fontSize: '10.5px', fontWeight: 700, cursor: 'pointer', padding: 0, boxShadow: 'none' }}
                >
                  + Add Row Dim
                </button>
              )}
            </div>
            {rowCols.map((rc, idx) => (
              <div key={idx} style={{ display: 'flex', gap: '4px', alignItems: 'center' }}>
                <select
                  value={rc}
                  onChange={(e) => {
                    const next = [...rowCols];
                    next[idx] = e.target.value;
                    setRowCols(next);
                  }}
                  style={{ ...inputStyle, flex: 1, background: 'var(--panel)' }}
                >
                  {sourceColumns.map((c) => <option key={c} value={c}>{c}</option>)}
                </select>
                {rowCols.length > 1 && (
                  <button type="button" onClick={() => setRowCols(rowCols.filter((_, i) => i !== idx))} style={{ background: 'none', border: 'none', color: 'var(--danger)', cursor: 'pointer', padding: '2px', boxShadow: 'none' }}>
                    <Trash2 size={12} />
                  </button>
                )}
              </div>
            ))}
          </div>

          {/* Column Pivot Breakdowns (Cross-Tab mode) */}
          {mode === 'crosstab' && (
            <div style={{ display: 'flex', flexDirection: 'column', gap: '5px', padding: '8px', borderRadius: '7px', background: 'var(--panel)', border: '1px solid var(--line)' }}>
              <div style={{ display: 'flex', justifyContent: 'space-between', alignItems: 'center' }}>
                <span style={labelStyle}>Column Breakdowns ({colPivotFields.length})</span>
                <button
                  type="button"
                  onClick={() => patch({
                    colPivotFields: [...colPivotFields, { id: uid('cp'), col: sourceColumns[0] || '', prefix: '', maxCategories: 10, includeOthers: true, sortBy: 'alpha' }]
                  })}
                  style={{ background: 'none', border: 'none', color: 'var(--accent)', fontSize: '10.5px', fontWeight: 700, cursor: 'pointer', padding: 0, boxShadow: 'none' }}
                >
                  + Breakdown
                </button>
              </div>
              {colPivotFields.map((bf, idx) => (
                <div key={bf.id || idx} style={{ display: 'flex', flexDirection: 'column', gap: '4px', padding: '6px', borderRadius: '6px', background: 'var(--bg)', border: '1px solid var(--line)' }}>
                  <div style={{ display: 'flex', gap: '4px', alignItems: 'center' }}>
                    <select
                      value={bf.col || ''}
                      onChange={(e) => {
                        const next = [...colPivotFields];
                        next[idx] = { ...bf, col: e.target.value };
                        patch({ colPivotFields: next });
                      }}
                      style={{ ...inputStyle, flex: 1, padding: '4px', fontSize: '11px', background: 'var(--panel)' }}
                    >
                      {sourceColumns.map((c) => <option key={c} value={c}>{c}</option>)}
                    </select>
                    <button type="button" onClick={() => patch({ colPivotFields: colPivotFields.filter((_, i) => i !== idx) })} style={{ background: 'none', border: 'none', color: 'var(--danger)', cursor: 'pointer', padding: '1px', boxShadow: 'none' }}>
                      <Trash2 size={11} />
                    </button>
                  </div>
                  <div style={{ display: 'grid', gridTemplateColumns: '1fr 56px', gap: '4px' }}>
                    <input
                      type="text"
                      placeholder="Label prefix (optional)"
                      value={bf.prefix || ''}
                      onChange={(e) => {
                        const next = [...colPivotFields];
                        next[idx] = { ...bf, prefix: e.target.value };
                        patch({ colPivotFields: next });
                      }}
                      style={{ ...inputStyle, padding: '3px 5px', fontSize: '10.5px', background: 'var(--panel)' }}
                    />
                    <input
                      type="number"
                      min={2}
                      max={40}
                      title="Max categories before grouping into Other"
                      value={bf.maxCategories || 12}
                      onChange={(e) => {
                        const next = [...colPivotFields];
                        next[idx] = { ...bf, maxCategories: parseInt(e.target.value, 10) || 12 };
                        patch({ colPivotFields: next });
                      }}
                      style={{ ...inputStyle, padding: '3px 4px', fontSize: '10.5px', textAlign: 'center', background: 'var(--panel)' }}
                    />
                  </div>
                </div>
              ))}

              {colPivotFields.length >= 2 && (
                <label style={{ display: 'inline-flex', alignItems: 'center', gap: '6px', fontSize: '11px', fontWeight: 700, cursor: 'pointer', marginTop: '2px' }}>
                  <input
                    type="checkbox"
                    checked={Boolean(pivot.nestedColPivot)}
                    onChange={(e) => patch({ nestedColPivot: e.target.checked })}
                    style={{ accentColor: 'var(--accent)' }}
                  />
                  Nested Matrix (Col 1 × Col 2)
                </label>
              )}

              {/* Cell Value Metric */}
              <div style={{ display: 'grid', gridTemplateColumns: pivot.valueAgg && pivot.valueAgg !== 'count' ? '115px 1fr' : '1fr', gap: '4px', marginTop: '2px' }}>
                <div>
                  <label style={labelStyle}>Cell Value</label>
                  <select value={pivot.valueAgg || 'count'} onChange={(e) => patch({ valueAgg: e.target.value })} style={{ ...inputStyle, padding: '4px', fontSize: '11px', background: 'var(--panel)' }}>
                    <option value="count">Record Count</option>
                    <option value="count_distinct">Unique Count</option>
                    <option value="sum">SUM</option>
                    <option value="avg">AVG</option>
                    <option value="min">MIN</option>
                    <option value="max">MAX</option>
                  </select>
                </div>
                {pivot.valueAgg && pivot.valueAgg !== 'count' && (
                  <div>
                    <label style={labelStyle}>Value Column</label>
                    <select value={pivot.valueCol || sourceColumns[0] || ''} onChange={(e) => patch({ valueCol: e.target.value })} style={{ ...inputStyle, padding: '4px', fontSize: '11px', background: 'var(--panel)' }}>
                      {sourceColumns.map((c) => <option key={c} value={c}>{c}</option>)}
                    </select>
                  </div>
                )}
              </div>

              <div style={{ display: 'flex', gap: '10px', flexWrap: 'wrap', fontSize: '11px', fontWeight: 600 }}>
                <label style={{ display: 'inline-flex', alignItems: 'center', gap: '4px', cursor: 'pointer' }}>
                  <input type="checkbox" checked={pivot.includeRowTotal !== false} onChange={(e) => patch({ includeRowTotal: e.target.checked })} style={{ accentColor: 'var(--accent)' }} />
                  Row Total
                </label>
                <label style={{ display: 'inline-flex', alignItems: 'center', gap: '4px', cursor: 'pointer' }}>
                  <input type="checkbox" checked={Boolean(pivot.includeRowPct)} onChange={(e) => patch({ includeRowPct: e.target.checked })} style={{ accentColor: 'var(--accent)' }} />
                  % Share
                </label>
                <label style={{ display: 'inline-flex', alignItems: 'center', gap: '4px', cursor: 'pointer' }}>
                  <input type="checkbox" checked={pivot.includeOthers !== false} onChange={(e) => patch({ includeOthers: e.target.checked })} style={{ accentColor: 'var(--accent)' }} />
                  &quot;Other&quot; Rollup
                </label>
              </div>
            </div>
          )}

          {/* Extra Summary Metrics */}
          <div style={{ display: 'flex', flexDirection: 'column', gap: '4px' }}>
            <div style={{ display: 'flex', justifyContent: 'space-between', alignItems: 'center' }}>
              <span style={{ fontSize: '10.5px', fontWeight: 700, color: 'var(--muted)' }}>EXTRA METRICS ({(pivot.metrics || []).length})</span>
              <button
                type="button"
                className="button secondary"
                onClick={() => patch({
                  metrics: [...(pivot.metrics || []), { id: uid('pm'), col: sourceColumns[0] || '', agg: 'sum', label: '' }]
                })}
                style={{ padding: '2px 7px', fontSize: '10.5px' }}
              >
                + Metric
              </button>
            </div>
            {(pivot.metrics || []).map((m) => (
              <div key={m.id} style={{ display: 'flex', gap: '4px', alignItems: 'center' }}>
                <select
                  value={m.agg}
                  onChange={(e) => patch({ metrics: pivot.metrics.map((x) => (x.id === m.id ? { ...x, agg: e.target.value } : x)) })}
                  style={{ ...inputStyle, width: '78px', padding: '4px', fontSize: '10.5px', background: 'var(--panel)' }}
                >
                  <option value="sum">SUM</option>
                  <option value="avg">AVG</option>
                  <option value="count">COUNT</option>
                  <option value="count_distinct">UNIQ</option>
                  <option value="min">MIN</option>
                  <option value="max">MAX</option>
                </select>
                <select
                  value={m.col}
                  onChange={(e) => patch({ metrics: pivot.metrics.map((x) => (x.id === m.id ? { ...x, col: e.target.value } : x)) })}
                  style={{ ...inputStyle, flex: 1, padding: '4px', fontSize: '10.5px', background: 'var(--panel)' }}
                >
                  {sourceColumns.map((c) => <option key={c} value={c}>{c}</option>)}
                </select>
                <button
                  type="button"
                  onClick={() => patch({ metrics: pivot.metrics.filter((x) => x.id !== m.id) })}
                  style={{ background: 'none', border: 'none', color: 'var(--danger)', cursor: 'pointer', padding: '2px', boxShadow: 'none' }}
                >
                  <Trash2 size={12} />
                </button>
              </div>
            ))}
          </div>
        </div>
      )}
    </div>
  );
};

// ---------------------------------------------------------------------------
// 3. SECONDARY LOOKUP JOIN & INLINE EDITOR MODAL
// ---------------------------------------------------------------------------

const LookupEditorModal = ({ open, onClose, title, columns = [], rows = [], onSave }) => {
  const [draftCols, setDraftCols] = useState(columns.length > 0 ? columns : ['Program', 'Approved Intake']);
  const [draftRows, setDraftRows] = useState(rows.map((r) => ({ ...r })));

  useEscapeKey(open, onClose);

  if (!open) return null;

  const updateCell = (rIdx, col, val) => {
    setDraftRows((prev) => prev.map((r, i) => (i === rIdx ? { ...r, [col]: val } : r)));
  };

  const addRow = () => {
    const obj = {};
    draftCols.forEach((c) => { obj[c] = ''; });
    setDraftRows((prev) => [...prev, obj]);
  };

  return (
    <div
      style={{ position: 'fixed', inset: 0, background: 'rgba(15,23,42,0.58)', zIndex: 1050, display: 'flex', alignItems: 'center', justifyContent: 'center', padding: '20px' }}
      onClick={onClose}
    >
      <div
        onClick={(e) => e.stopPropagation()}
        style={{ background: 'var(--panel)', color: 'var(--ink)', border: '1px solid var(--line)', borderRadius: '12px', maxWidth: '860px', width: '100%', maxHeight: '85vh', display: 'flex', flexDirection: 'column', overflow: 'hidden', boxShadow: '0 20px 50px rgba(0,0,0,0.3)' }}
      >
        <div style={{ padding: '14px 18px', borderBottom: '1px solid var(--line)', display: 'flex', justifyContent: 'space-between', alignItems: 'center' }}>
          <div>
            <h3 style={{ margin: 0, fontSize: '16px', fontWeight: 800 }}>Edit {title || 'Lookup Master'}</h3>
            <p style={{ margin: '2px 0 0', fontSize: '11.5px', color: 'var(--muted)' }}>
              Enter sanctioned seats, targets, or budgets directly below ({draftRows.length} rows).
            </p>
          </div>
          <button type="button" onClick={onClose} style={{ background: 'none', border: 'none', color: 'var(--muted)', cursor: 'pointer', boxShadow: 'none' }}><X size={18} /></button>
        </div>

        <div style={{ flex: 1, overflow: 'auto', padding: '12px 18px' }}>
          <table style={{ width: '100%', borderCollapse: 'collapse', fontSize: '12px' }}>
            <thead>
              <tr style={{ background: 'var(--surface-subtle)' }}>
                <th style={{ padding: '6px', border: '1px solid var(--line)', width: '36px' }}>#</th>
                {draftCols.map((c) => (
                  <th key={c} style={{ padding: '6px 8px', border: '1px solid var(--line)', textAlign: 'left', fontWeight: 700 }}>{c}</th>
                ))}
                <th style={{ padding: '6px', border: '1px solid var(--line)', width: '36px' }} />
              </tr>
            </thead>
            <tbody>
              {draftRows.map((row, rIdx) => (
                <tr key={rIdx}>
                  <td style={{ padding: '4px', border: '1px solid var(--line)', textAlign: 'center', color: 'var(--muted)' }}>{rIdx + 1}</td>
                  {draftCols.map((c) => (
                    <td key={c} style={{ padding: '2px', border: '1px solid var(--line)' }}>
                      <input
                        type="text"
                        value={row[c] ?? ''}
                        onChange={(e) => updateCell(rIdx, c, e.target.value)}
                        style={{ width: '100%', border: 'none', background: 'transparent', color: 'var(--ink)', padding: '4px 6px', fontSize: '12px', outline: 'none' }}
                      />
                    </td>
                  ))}
                  <td style={{ padding: '2px', border: '1px solid var(--line)', textAlign: 'center' }}>
                    <button type="button" onClick={() => setDraftRows((p) => p.filter((_, i) => i !== rIdx))} style={{ background: 'none', border: 'none', color: 'var(--danger)', cursor: 'pointer', boxShadow: 'none' }}><Trash2 size={12} /></button>
                  </td>
                </tr>
              ))}
            </tbody>
          </table>
          <div style={{ marginTop: '10px', display: 'flex', gap: '8px' }}>
            <button type="button" className="button secondary" onClick={addRow} style={{ fontSize: '11.5px', padding: '5px 10px' }}>+ Add Row</button>
            <button
              type="button"
              className="button secondary"
              onClick={() => {
                const colName = window.prompt('New lookup column name:', 'Year of Study');
                if (colName && colName.trim() && !draftCols.includes(colName.trim())) {
                  setDraftCols((p) => [...p, colName.trim()]);
                }
              }}
              style={{ fontSize: '11.5px', padding: '5px 10px' }}
            >
              + Add Column
            </button>
          </div>
        </div>

        <div style={{ padding: '12px 18px', borderTop: '1px solid var(--line)', display: 'flex', justifyContent: 'flex-end', gap: '8px' }}>
          <button type="button" className="button secondary" onClick={onClose}>Cancel</button>
          <button
            type="button"
            className="button"
            onClick={() => {
              onSave({ columns: draftCols, rows: draftRows });
              onClose();
            }}
          >
            Apply Lookup Data
          </button>
        </div>
      </div>
    </div>
  );
};

export const LookupJoinPanel = ({
  lookupJoin = {},
  sourceColumns = [],
  sourceRows = [],
  lookupDataset = { fileName: '', columns: [], rows: [] },
  matchStats = null,
  onChange,
  onUploadLookupFile,
  onUpdateLookupDataset,
  onClearLookupDataset
}) => {
  const fileRef = useRef(null);
  const [editorOpen, setEditorOpen] = useState(false);

  const patch = (updates) => onChange({ ...lookupJoin, ...updates });

  const activeLookupCols = lookupDataset.columns?.length > 0
    ? lookupDataset.columns
    : (lookupJoin.inlineColumns?.length > 0 ? lookupJoin.inlineColumns : ['Program', 'Year of Study', 'Approved Intake']);
  const activeLookupRows = lookupDataset.rows?.length > 0
    ? lookupDataset.rows
    : (lookupJoin.inlineRows || []);
  const keyMappings = Array.isArray(lookupJoin.keyMappings) ? lookupJoin.keyMappings : [];
  const bringCols = Array.isArray(lookupJoin.bringCols) ? lookupJoin.bringCols : [];
  const varianceMetrics = Array.isArray(lookupJoin.varianceMetrics) ? lookupJoin.varianceMetrics : [];

  const handleDownloadTemplate = async () => {
    const keyCols = keyMappings.map((k) => k.sourceCol).filter(Boolean);
    const colsToUse = keyCols.length > 0 ? keyCols : [sourceColumns[0] || 'Key'];
    const targetCols = bringCols.map((b) => b.lookupCol).filter(Boolean);
    const extraCols = targetCols.length > 0 ? targetCols : ['Approved Intake'];
    const tpl = generateLookupTemplateRows(sourceRows, colsToUse, extraCols);
    await exportLookupTemplateXlsx(tpl.columns, tpl.rows, `${lookupJoin.tableName || 'Intake_Master'}_Template`);
    toast.success(`Downloaded pre-populated template with ${tpl.rows.length} unique keys.`);
  };

  const handleOpenInlineEditor = () => {
    if (activeLookupRows.length === 0 && keyMappings.length > 0) {
      const keyCols = keyMappings.map((k) => k.sourceCol).filter(Boolean);
      const targetCols = bringCols.map((b) => b.lookupCol).filter(Boolean);
      const tpl = generateLookupTemplateRows(sourceRows, keyCols, targetCols.length > 0 ? targetCols : ['Approved Intake']);
      onUpdateLookupDataset({ fileName: 'Inline_Lookup_Master', columns: tpl.columns, rows: tpl.rows });
    }
    setEditorOpen(true);
  };

  const addVariance = (kind, label) => {
    const actualGuess = sourceColumns.find((c) => /^total$/i.test(c) || /record count/i.test(c)) || sourceColumns[0] || '';
    const targetGuess = bringCols[0]?.label || bringCols[0]?.lookupCol || 'Approved Intake';
    patch({
      varianceMetrics: [...varianceMetrics, { id: uid('vm'), label, kind, actualCol: actualGuess, targetCol: targetGuess }]
    });
  };

  return (
    <div style={cardStyle}>
      <label style={{ display: 'flex', alignItems: 'center', gap: '8px', cursor: 'pointer', fontSize: '12px', fontWeight: 800 }}>
        <input
          type="checkbox"
          checked={Boolean(lookupJoin.enabled)}
          onChange={(e) => patch({ enabled: e.target.checked })}
          style={{ accentColor: 'var(--accent)' }}
        />
        <Link2 size={13} color="var(--accent)" /> Lookup Join &amp; Capacity Variance
      </label>

      {lookupJoin.enabled && (
        <div style={{ display: 'flex', flexDirection: 'column', gap: '8px' }}>
          {/* Source actions */}
          <div style={{ display: 'flex', gap: '4px', flexWrap: 'wrap' }}>
            <input
              ref={fileRef}
              type="file"
              accept=".xlsx,.xls,.csv,.tsv,.ods"
              style={{ display: 'none' }}
              onChange={(e) => {
                const f = e.target.files?.[0];
                if (f) onUploadLookupFile?.(f);
                e.target.value = '';
              }}
            />
            <button type="button" className="button" onClick={() => fileRef.current?.click()} style={{ flex: 1, padding: '5px 7px', fontSize: '10.5px', display: 'inline-flex', justifyContent: 'center', alignItems: 'center', gap: '4px' }}>
              <Upload size={11} /> Upload Master
            </button>
            <button type="button" className="button secondary" onClick={handleDownloadTemplate} style={{ flex: 1, padding: '5px 7px', fontSize: '10.5px', display: 'inline-flex', justifyContent: 'center', alignItems: 'center', gap: '4px' }} title="Download Excel pre-filled with unique keys from your report">
              <Download size={11} /> Template
            </button>
            <button type="button" className="button secondary" onClick={handleOpenInlineEditor} style={{ padding: '5px 7px', fontSize: '10.5px', display: 'inline-flex', alignItems: 'center', gap: '3px' }} title="Edit lookup rows inline">
              <Pencil size={11} />
            </button>
            {activeLookupRows.length > 0 && (
              <button type="button" onClick={onClearLookupDataset} title="Clear lookup table" style={{ background: 'none', border: '1px solid var(--line)', borderRadius: '6px', color: 'var(--danger)', cursor: 'pointer', padding: '4px 6px', boxShadow: 'none' }}>
                <Trash2 size={11} />
              </button>
            )}
          </div>

          {/* Match status badge */}
          <div style={{
            padding: '5px 8px',
            borderRadius: '6px',
            fontSize: '10.5px',
            fontWeight: 700,
            display: 'flex',
            alignItems: 'center',
            gap: '5px',
            background: activeLookupRows.length === 0 ? 'rgba(245,158,11,0.12)' : (matchStats?.unmatched > 0 ? 'rgba(245,158,11,0.12)' : 'rgba(16,185,129,0.12)'),
            color: activeLookupRows.length === 0 ? '#d97706' : (matchStats?.unmatched > 0 ? '#d97706' : '#059669')
          }}>
            {activeLookupRows.length === 0 ? (
              <>
                <AlertTriangle size={12} /> No master rows yet — click Template or Upload Master.
              </>
            ) : (
              <>
                <CheckCircle2 size={12} /> {lookupDataset.fileName || 'Inline Master'} ({activeLookupRows.length} rows)
                {matchStats && ` · Matched ${matchStats.matched}/${matchStats.matched + matchStats.unmatched}`}
              </>
            )}
          </div>

          {/* Join Stage */}
          <div style={{ display: 'grid', gridTemplateColumns: '1fr 1fr', gap: '6px' }}>
            <div>
              <label style={labelStyle}>Master Label</label>
              <input type="text" value={lookupJoin.tableName || ''} onChange={(e) => patch({ tableName: e.target.value })} style={{ ...inputStyle, background: 'var(--panel)' }} />
            </div>
            <div>
              <label style={labelStyle}>Join Stage</label>
              <select value={lookupJoin.joinStage || 'after_pivot'} onChange={(e) => patch({ joinStage: e.target.value })} style={{ ...inputStyle, background: 'var(--panel)' }}>
                <option value="after_pivot">After Pivot (Recommended)</option>
                <option value="before_pivot">Before Pivot</option>
              </select>
            </div>
          </div>

          {/* Key Mappings */}
          <div>
            <div style={{ display: 'flex', justifyContent: 'space-between', alignItems: 'center' }}>
              <span style={labelStyle}>Join Keys ({keyMappings.length})</span>
              <button type="button" onClick={() => patch({ keyMappings: [...keyMappings, { id: uid('km'), sourceCol: sourceColumns[0] || '', lookupCol: activeLookupCols[0] || '' }] })} style={{ background: 'none', border: 'none', color: 'var(--accent)', fontSize: '10px', fontWeight: 700, cursor: 'pointer', padding: 0, boxShadow: 'none' }}>+ Key Pair</button>
            </div>
            {keyMappings.map((km, idx) => (
              <div key={km.id || idx} style={{ display: 'grid', gridTemplateColumns: '1fr 14px 1fr 18px', gap: '3px', alignItems: 'center', marginTop: '3px' }}>
                <select value={km.sourceCol || ''} onChange={(e) => patch({ keyMappings: keyMappings.map((x, i) => (i === idx ? { ...x, sourceCol: e.target.value } : x)) })} style={{ ...inputStyle, padding: '3px', fontSize: '10.5px', background: 'var(--panel)' }}>
                  {sourceColumns.map((c) => <option key={c} value={c}>{c}</option>)}
                </select>
                <span style={{ textAlign: 'center', fontSize: '10px', color: 'var(--muted)' }}>=</span>
                <select value={km.lookupCol || ''} onChange={(e) => patch({ keyMappings: keyMappings.map((x, i) => (i === idx ? { ...x, lookupCol: e.target.value } : x)) })} style={{ ...inputStyle, padding: '3px', fontSize: '10.5px', background: 'var(--panel)' }}>
                  {activeLookupCols.map((c) => <option key={c} value={c}>{c}</option>)}
                </select>
                <button type="button" onClick={() => patch({ keyMappings: keyMappings.filter((_, i) => i !== idx) })} style={{ background: 'none', border: 'none', color: 'var(--danger)', cursor: 'pointer', padding: 0, boxShadow: 'none' }}><Trash2 size={11} /></button>
              </div>
            ))}
          </div>

          {/* Bring Columns */}
          <div>
            <div style={{ display: 'flex', justifyContent: 'space-between', alignItems: 'center' }}>
              <span style={labelStyle}>Bring Columns ({bringCols.length})</span>
              <button type="button" onClick={() => patch({ bringCols: [...bringCols, { id: uid('bc'), lookupCol: activeLookupCols[activeLookupCols.length - 1] || '', label: activeLookupCols[activeLookupCols.length - 1] || 'Target', agg: 'sum' }] })} style={{ background: 'none', border: 'none', color: 'var(--accent)', fontSize: '10px', fontWeight: 700, cursor: 'pointer', padding: 0, boxShadow: 'none' }}>+ Column</button>
            </div>
            {bringCols.map((bc, idx) => (
              <div key={bc.id || idx} style={{ display: 'grid', gridTemplateColumns: '1fr 1fr 56px 18px', gap: '3px', alignItems: 'center', marginTop: '3px' }}>
                <select value={bc.lookupCol || ''} onChange={(e) => patch({ bringCols: bringCols.map((x, i) => (i === idx ? { ...x, lookupCol: e.target.value, label: x.label || e.target.value } : x)) })} style={{ ...inputStyle, padding: '3px', fontSize: '10.5px', background: 'var(--panel)' }}>
                  {activeLookupCols.map((c) => <option key={c} value={c}>{c}</option>)}
                </select>
                <input type="text" placeholder="Label" value={bc.label || ''} onChange={(e) => patch({ bringCols: bringCols.map((x, i) => (i === idx ? { ...x, label: e.target.value } : x)) })} style={{ ...inputStyle, padding: '3px 4px', fontSize: '10.5px', background: 'var(--panel)' }} />
                <select value={bc.agg || 'sum'} onChange={(e) => patch({ bringCols: bringCols.map((x, i) => (i === idx ? { ...x, agg: e.target.value } : x)) })} style={{ ...inputStyle, padding: '3px', fontSize: '10px', background: 'var(--panel)' }}>
                  <option value="sum">Sum</option>
                  <option value="first">First</option>
                  <option value="avg">Avg</option>
                  <option value="max">Max</option>
                </select>
                <button type="button" onClick={() => patch({ bringCols: bringCols.filter((_, i) => i !== idx) })} style={{ background: 'none', border: 'none', color: 'var(--danger)', cursor: 'pointer', padding: 0, boxShadow: 'none' }}><Trash2 size={11} /></button>
              </div>
            ))}
          </div>

          {/* Variance & Capacity Metrics */}
          <div>
            <span style={labelStyle}>Auto Variance / Capacity Metrics</span>
            <div style={{ display: 'flex', flexWrap: 'wrap', gap: '3px', marginBottom: '4px' }}>
              <button type="button" onClick={() => addVariance('ratio_pct', 'Occupancy %')} style={{ padding: '2px 6px', fontSize: '10px', fontWeight: 700, borderRadius: '999px', border: '1px solid var(--line)', background: 'var(--accent-soft)', color: 'var(--accent)', cursor: 'pointer', boxShadow: 'none' }}>+ Occupancy %</button>
              <button type="button" onClick={() => addVariance('diff_target_minus_actual', 'Vacancy')} style={{ padding: '2px 6px', fontSize: '10px', fontWeight: 700, borderRadius: '999px', border: '1px solid var(--line)', background: 'var(--accent-soft)', color: 'var(--accent)', cursor: 'pointer', boxShadow: 'none' }}>+ Vacancy</button>
              <button type="button" onClick={() => addVariance('diff_actual_minus_target', 'Variance')} style={{ padding: '2px 6px', fontSize: '10px', fontWeight: 700, borderRadius: '999px', border: '1px solid var(--line)', background: 'var(--accent-soft)', color: 'var(--accent)', cursor: 'pointer', boxShadow: 'none' }}>+ Variance</button>
              <button type="button" onClick={() => addVariance('status_band', 'Capacity Status')} style={{ padding: '2px 6px', fontSize: '10px', fontWeight: 700, borderRadius: '999px', border: '1px solid var(--line)', background: 'var(--accent-soft)', color: 'var(--accent)', cursor: 'pointer', boxShadow: 'none' }}>+ Status Band</button>
            </div>
            {varianceMetrics.map((vm, idx) => (
              <div key={vm.id || idx} style={{ display: 'grid', gridTemplateColumns: '1fr 1fr 1fr 18px', gap: '3px', alignItems: 'center', marginTop: '3px' }}>
                <input type="text" value={vm.label || ''} onChange={(e) => patch({ varianceMetrics: varianceMetrics.map((x, i) => (i === idx ? { ...x, label: e.target.value } : x)) })} style={{ ...inputStyle, padding: '3px 4px', fontSize: '10px', background: 'var(--panel)' }} />
                <input type="text" placeholder="Actual col" value={vm.actualCol || ''} onChange={(e) => patch({ varianceMetrics: varianceMetrics.map((x, i) => (i === idx ? { ...x, actualCol: e.target.value } : x)) })} style={{ ...inputStyle, padding: '3px 4px', fontSize: '10px', background: 'var(--panel)' }} />
                <input type="text" placeholder="Target col" value={vm.targetCol || ''} onChange={(e) => patch({ varianceMetrics: varianceMetrics.map((x, i) => (i === idx ? { ...x, targetCol: e.target.value } : x)) })} style={{ ...inputStyle, padding: '3px 4px', fontSize: '10px', background: 'var(--panel)' }} />
                <button type="button" onClick={() => patch({ varianceMetrics: varianceMetrics.filter((_, i) => i !== idx) })} style={{ background: 'none', border: 'none', color: 'var(--danger)', cursor: 'pointer', padding: 0, boxShadow: 'none' }}><Trash2 size={11} /></button>
              </div>
            ))}
          </div>

          {activeLookupRows.length > 0 && activeLookupRows.length <= 500 && (
            <label style={{ display: 'inline-flex', alignItems: 'center', gap: '6px', fontSize: '10.5px', fontWeight: 600, cursor: 'pointer', color: 'var(--muted)' }}>
              <input
                type="checkbox"
                checked={Boolean(lookupJoin.saveInlineInTemplate)}
                onChange={(e) => patch({
                  saveInlineInTemplate: e.target.checked,
                  inlineRows: e.target.checked ? activeLookupRows : [],
                  inlineColumns: e.target.checked ? activeLookupCols : []
                })}
                style={{ accentColor: 'var(--accent)' }}
              />
              Embed master rows inside saved Supabase template (≤500 rows)
            </label>
          )}
        </div>
      )}

      <LookupEditorModal
        open={editorOpen}
        onClose={() => setEditorOpen(false)}
        title={lookupJoin.tableName}
        columns={activeLookupCols}
        rows={activeLookupRows}
        onSave={({ columns, rows }) => {
          onUpdateLookupDataset({ fileName: lookupDataset.fileName || 'Inline_Lookup_Master', columns, rows });
          if (lookupJoin.saveInlineInTemplate && rows.length <= 500) {
            patch({ inlineRows: rows, inlineColumns: columns });
          }
          toast.success(`Updated lookup master (${rows.length} rows).`);
        }}
      />
    </div>
  );
};

// ---------------------------------------------------------------------------
// 4. MULTI-SECTION REPORT PACK BAR
// ---------------------------------------------------------------------------

export const ReportSectionsBar = ({
  sections = [],
  activeSectionIdx = 0,
  sectionResults = [],
  looksLikeEnrolmentData = false,
  onSelectSection,
  onEnterPackMode,
  onAutoBuildEnrolmentPack,
  onAddSection,
  onUpdateSection,
  onDuplicateSection,
  onMoveSection,
  onDeleteSection,
  onExitPackMode
}) => {
  const [editingSecId, setEditingSecId] = useState(null);

  if (sections.length === 0) {
    return (
      <div
        style={{
          display: 'flex',
          alignItems: 'center',
          justifyContent: 'space-between',
          gap: '8px',
          padding: '6px 16px',
          background: 'var(--surface-subtle)',
          borderBottom: '1px solid var(--line)',
          flexShrink: 0,
          flexWrap: 'wrap'
        }}
      >
        <div style={{ display: 'flex', alignItems: 'center', gap: '8px', fontSize: '11.5px', color: 'var(--muted)' }}>
          <Layers size={13} color="var(--accent)" />
          <span><strong>Single-Report Mode</strong> — build multi-table Excel workbooks &amp; PDF packs with one click:</span>
        </div>
        <div style={{ display: 'flex', alignItems: 'center', gap: '6px', flexWrap: 'wrap' }}>
          <button
            type="button"
            className="button secondary"
            onClick={onEnterPackMode}
            style={{ padding: '4px 10px', fontSize: '11px', fontWeight: 700, display: 'inline-flex', alignItems: 'center', gap: '4px' }}
          >
            <Plus size={12} /> Multi-Section Pack
          </button>
          <button
            type="button"
            className="button"
            onClick={onAutoBuildEnrolmentPack}
            style={{
              padding: '4px 11px',
              fontSize: '11px',
              fontWeight: 700,
              display: 'inline-flex',
              alignItems: 'center',
              gap: '4px',
              background: looksLikeEnrolmentData ? '#be123c' : undefined,
              borderColor: looksLikeEnrolmentData ? '#be123c' : undefined
            }}
            title="Auto-builds all 4 Enrolment, Year × Gender, First-Year Admissions, and Category/PwD/Domicile tabs"
          >
            <Zap size={12} /> {looksLikeEnrolmentData ? 'Auto-Build Enrolment & Capacity Pack' : 'Enrolment Pack Preset'}
          </button>
        </div>
      </div>
    );
  }

  const activeSec = sections[activeSectionIdx] || sections[0];

  return (
    <div
      style={{
        display: 'flex',
        flexDirection: 'column',
        gap: '5px',
        padding: '6px 16px',
        background: 'var(--surface-subtle)',
        borderBottom: '1px solid var(--line)',
        flexShrink: 0
      }}
    >
      <div style={{ display: 'flex', alignItems: 'center', gap: '5px', overflowX: 'auto', paddingBottom: '2px' }}>
        <span style={{ fontSize: '10.5px', fontWeight: 800, color: 'var(--accent)', whiteSpace: 'nowrap', marginRight: '4px', display: 'inline-flex', alignItems: 'center', gap: '4px' }}>
          <Layers size={12} /> PACK ({sections.length}):
        </span>

        {sections.map((sec, idx) => {
          const isActive = idx === activeSectionIdx;
          const matchRes = sectionResults.find((r) => r.section?.id === sec.id);
          const rowCnt = matchRes?.processedData?.flatRows?.length;
          return (
            <button
              key={sec.id}
              type="button"
              onClick={() => onSelectSection(idx)}
              style={{
                display: 'inline-flex',
                alignItems: 'center',
                gap: '5px',
                padding: '4px 10px',
                borderRadius: '7px',
                fontSize: '11.5px',
                fontWeight: 700,
                whiteSpace: 'nowrap',
                cursor: 'pointer',
                border: isActive ? '1.5px solid var(--accent)' : '1px solid var(--line)',
                background: isActive ? 'var(--accent)' : 'var(--panel)',
                color: isActive ? '#ffffff' : (sec.enabled === false ? 'var(--muted)' : 'var(--ink)'),
                opacity: sec.enabled === false ? 0.6 : 1,
                boxShadow: 'none'
              }}
            >
              <span>{sec.name || `Section ${idx + 1}`}</span>
              {rowCnt !== undefined && (
                <span style={{ fontSize: '10px', opacity: isActive ? 0.85 : 0.7 }}>({rowCnt})</span>
              )}
            </button>
          );
        })}

        <button
          type="button"
          className="button secondary"
          onClick={onAddSection}
          title="Add new report section / tab"
          style={{ padding: '4px 8px', fontSize: '11px', whiteSpace: 'nowrap', display: 'inline-flex', alignItems: 'center', gap: '3px' }}
        >
          <Plus size={12} /> Add
        </button>

        <button
          type="button"
          className="button secondary"
          onClick={onExitPackMode}
          title="Exit Multi-Section Pack Mode and keep only the active section"
          style={{ padding: '4px 8px', fontSize: '11px', whiteSpace: 'nowrap', marginLeft: 'auto', color: 'var(--muted)' }}
        >
          Exit Pack
        </button>
      </div>

      {/* Inline Active Section Controls */}
      {activeSec && (
        <div style={{ display: 'flex', alignItems: 'center', gap: '6px', flexWrap: 'wrap', fontSize: '11px' }}>
          {editingSecId === activeSec.id ? (
            <>
              <input
                autoFocus
                type="text"
                value={activeSec.name || ''}
                onChange={(e) => onUpdateSection(activeSectionIdx, { name: e.target.value })}
                placeholder="Section title"
                style={{ ...inputStyle, width: '190px', padding: '3px 7px', fontSize: '11px', background: 'var(--panel)' }}
              />
              <input
                type="text"
                value={activeSec.sheetName || ''}
                onChange={(e) => onUpdateSection(activeSectionIdx, { sheetName: e.target.value })}
                placeholder="Excel tab name (≤31 chars)"
                style={{ ...inputStyle, width: '165px', padding: '3px 7px', fontSize: '11px', background: 'var(--panel)' }}
              />
              <input
                type="text"
                value={activeSec.subtitle || ''}
                onChange={(e) => onUpdateSection(activeSectionIdx, { subtitle: e.target.value })}
                placeholder="Section subtitle"
                style={{ ...inputStyle, width: '210px', padding: '3px 7px', fontSize: '11px', background: 'var(--panel)' }}
              />
              <button type="button" className="button" onClick={() => setEditingSecId(null)} style={{ padding: '3px 8px', fontSize: '10.5px' }}>Done</button>
            </>
          ) : (
            <>
              <span style={{ color: 'var(--muted)' }}>
                Tab: <strong style={{ color: 'var(--ink)' }}>{activeSec.sheetName || activeSec.name}</strong>
                {activeSec.subtitle ? ` — ${activeSec.subtitle}` : ''}
              </span>
              <button type="button" onClick={() => setEditingSecId(activeSec.id)} style={{ background: 'none', border: 'none', color: 'var(--accent)', fontSize: '11px', fontWeight: 700, cursor: 'pointer', display: 'inline-flex', alignItems: 'center', gap: '3px', padding: '2px 4px', boxShadow: 'none' }}>
                <Pencil size={11} /> Rename
              </button>
              <button type="button" onClick={() => onUpdateSection(activeSectionIdx, { enabled: activeSec.enabled === false })} style={{ background: 'none', border: 'none', color: 'var(--muted)', fontSize: '11px', cursor: 'pointer', display: 'inline-flex', alignItems: 'center', gap: '3px', padding: '2px 4px', boxShadow: 'none' }}>
                {activeSec.enabled === false ? <Eye size={11} /> : <EyeOff size={11} />}
                {activeSec.enabled === false ? 'Enable' : 'Mute'}
              </button>
              <button type="button" disabled={activeSectionIdx === 0} onClick={() => onMoveSection(activeSectionIdx, -1)} style={{ background: 'none', border: 'none', color: activeSectionIdx === 0 ? 'var(--line)' : 'var(--muted)', cursor: 'pointer', padding: '2px', boxShadow: 'none' }} title="Move left"><ChevronLeft size={13} /></button>
              <button type="button" disabled={activeSectionIdx === sections.length - 1} onClick={() => onMoveSection(activeSectionIdx, 1)} style={{ background: 'none', border: 'none', color: activeSectionIdx === sections.length - 1 ? 'var(--line)' : 'var(--muted)', cursor: 'pointer', padding: '2px', boxShadow: 'none' }} title="Move right"><ChevronRight size={13} /></button>
              <button type="button" onClick={() => onDuplicateSection(activeSectionIdx)} style={{ background: 'none', border: 'none', color: 'var(--muted)', cursor: 'pointer', padding: '2px', boxShadow: 'none' }} title="Duplicate section"><Copy size={12} /></button>
              <button type="button" disabled={sections.length <= 1} onClick={() => onDeleteSection(activeSectionIdx)} style={{ background: 'none', border: 'none', color: sections.length <= 1 ? 'var(--line)' : 'var(--danger)', cursor: 'pointer', padding: '2px', boxShadow: 'none' }} title="Delete section"><Trash2 size={12} /></button>
            </>
          )}
        </div>
      )}
    </div>
  );
};
