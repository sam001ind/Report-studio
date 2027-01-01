import { useMemo, useState } from 'react';
import {
  X,
  Plus,
  Edit2,
  Trash2,
  ArrowUp,
  ArrowDown,
  Check,
  RotateCcw,
  Search,
  Tags,
  Layers,
  Cloud,
  HardDrive,
  CheckSquare,
  Square
} from 'lucide-react';
import { useToolCatalog } from '../context/ToolCatalogContext';
import { CATEGORY_COLOR_PRESETS, hexToTintRgba } from '../utils/categoryConfig';
import useEscapeKey from '../utils/useEscapeKey';

const styles = {
  overlay: {
    position: 'fixed',
    inset: 0,
    backgroundColor: 'rgba(7, 12, 20, 0.68)',
    backdropFilter: 'blur(4px)',
    zIndex: 3200,
    display: 'flex',
    alignItems: 'center',
    justifyContent: 'center',
    padding: '16px'
  },
  modal: {
    backgroundColor: 'var(--panel)',
    border: '1px solid var(--line)',
    borderRadius: '16px',
    width: '900px',
    maxWidth: '96vw',
    maxHeight: '90vh',
    display: 'flex',
    flexDirection: 'column',
    boxShadow: '0 24px 60px rgba(0,0,0,0.35)',
    overflow: 'hidden',
    color: 'var(--ink)'
  },
  header: {
    padding: '16px 20px',
    borderBottom: '1px solid var(--line)',
    display: 'flex',
    justifyContent: 'space-between',
    alignItems: 'center',
    gap: '12px',
    backgroundColor: 'var(--surface-subtle, var(--bg))'
  },
  tabRow: {
    display: 'flex',
    gap: '8px',
    padding: '10px 20px',
    borderBottom: '1px solid var(--line)',
    backgroundColor: 'var(--panel)',
    alignItems: 'center',
    justifyContent: 'space-between',
    flexWrap: 'wrap'
  },
  tabBtn: (active) => ({
    display: 'inline-flex',
    alignItems: 'center',
    gap: '7px',
    padding: '7px 14px',
    borderRadius: '9px',
    border: `1px solid ${active ? 'var(--accent)' : 'var(--line)'}`,
    backgroundColor: active ? 'var(--accent)' : 'var(--surface-subtle, var(--bg))',
    color: active ? '#ffffff' : 'var(--ink)',
    fontSize: '12.5px',
    fontWeight: 700,
    cursor: 'pointer'
  }),
  body: {
    padding: '18px 20px',
    overflowY: 'auto',
    display: 'flex',
    flexDirection: 'column',
    gap: '14px',
    flex: 1
  },
  card: {
    border: '1px solid var(--line)',
    borderRadius: '12px',
    padding: '14px',
    backgroundColor: 'var(--bg)'
  },
  input: {
    padding: '8px 11px',
    borderRadius: '8px',
    border: '1px solid var(--line)',
    backgroundColor: 'var(--panel)',
    color: 'var(--ink)',
    fontSize: '13px',
    boxSizing: 'border-box'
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
    gap: '5px'
  },
  primaryBtn: {
    backgroundColor: 'var(--accent)',
    color: '#ffffff',
    border: '1px solid var(--accent)',
    padding: '8px 14px',
    borderRadius: '8px',
    cursor: 'pointer',
    fontSize: '12.5px',
    fontWeight: 700,
    display: 'inline-flex',
    alignItems: 'center',
    gap: '6px'
  },
  iconBtn: {
    backgroundColor: 'var(--panel)',
    color: 'var(--ink)',
    border: '1px solid var(--line)',
    padding: '6px',
    borderRadius: '7px',
    cursor: 'pointer',
    display: 'inline-flex',
    alignItems: 'center',
    justifyContent: 'center'
  },
  footer: {
    padding: '13px 20px',
    borderTop: '1px solid var(--line)',
    backgroundColor: 'var(--surface-subtle, var(--bg))',
    display: 'flex',
    justifyContent: 'space-between',
    alignItems: 'center',
    gap: '10px',
    flexWrap: 'wrap'
  }
};

const ColorPickerRow = ({ value, onChange }) => (
  <div style={{ display: 'flex', alignItems: 'center', gap: '6px', flexWrap: 'wrap' }}>
    {CATEGORY_COLOR_PRESETS.map((preset) => {
      const selected = value?.toLowerCase() === preset.hex.toLowerCase();
      return (
        <button
          key={preset.hex}
          type="button"
          onClick={() => onChange(preset.hex)}
          title={preset.label}
          style={{
            width: '22px',
            height: '22px',
            borderRadius: '999px',
            backgroundColor: preset.hex,
            border: selected ? '2px solid var(--ink)' : '2px solid transparent',
            boxShadow: selected ? '0 0 0 2px var(--panel) inset' : 'none',
            cursor: 'pointer',
            padding: 0
          }}
        />
      );
    })}
    <input
      type="color"
      value={value}
      onChange={(e) => onChange(e.target.value)}
      title="Custom accent color"
      style={{
        width: '28px',
        height: '24px',
        padding: 0,
        border: '1px solid var(--line)',
        borderRadius: '6px',
        backgroundColor: 'transparent',
        cursor: 'pointer'
      }}
    />
  </div>
);

const CategoryManagerModal = ({ isOpen, onClose, initialTab = 'categories' }) => {
  useEscapeKey(isOpen, onClose);
  const {
    customCategories,
    categoryMeta,
    tools,
    cloudStatus,
    cloudNote,
    addCategory,
    updateCategory,
    reorderCategory,
    removeCategory,
    assignToolCategory,
    bulkAssignToolsCategory,
    resetCategoryDefaults
  } = useToolCatalog();

  const [activeTab, setActiveTab] = useState(initialTab);
  const [feedback, setFeedback] = useState(null); // { type: 'success' | 'error' | 'warning', text }

  // Add category form
  const [newLabel, setNewLabel] = useState('');
  const [newAccent, setNewAccent] = useState(CATEGORY_COLOR_PRESETS[5].hex);

  // Edit category inline state
  const [editingCatId, setEditingCatId] = useState(null);
  const [editLabel, setEditLabel] = useState('');
  const [editAccent, setEditAccent] = useState('#6366f1');

  // Remove category confirmation with target reassignment
  const [deletingCatId, setDeletingCatId] = useState(null);
  const [reassignTargetId, setReassignTargetId] = useState('');

  // Reset confirmation
  const [confirmReset, setConfirmReset] = useState(false);

  // Assign Tools tab state
  const [toolFilterSearch, setToolFilterSearch] = useState('');
  const [toolFilterCat, setToolFilterCat] = useState('all');
  const [selectedToolKeys, setSelectedToolKeys] = useState([]);
  const [bulkTargetCat, setBulkTargetCat] = useState('');

  const toolCountsByCat = useMemo(() => {
    const map = {};
    for (const cat of customCategories) map[cat.id] = 0;
    for (const tool of tools) {
      map[tool.category] = (map[tool.category] || 0) + 1;
    }
    return map;
  }, [customCategories, tools]);

  const filteredTools = useMemo(() => {
    const q = toolFilterSearch.trim().toLowerCase();
    return tools.filter((t) => {
      if (toolFilterCat !== 'all' && t.category !== toolFilterCat) return false;
      if (!q) return true;
      return (
        t.title.toLowerCase().includes(q) ||
        t.description.toLowerCase().includes(q) ||
        (categoryMeta[t.category]?.label || '').toLowerCase().includes(q)
      );
    });
  }, [tools, toolFilterSearch, toolFilterCat, categoryMeta]);

  if (!isOpen) return null;

  const showResultFeedback = (res, successText) => {
    if (!res?.ok) {
      setFeedback({ type: 'error', text: res?.error || 'Operation failed.' });
      return false;
    }
    if (res.cloudWarning && !res.syncedToCloud) {
      setFeedback({ type: 'warning', text: `${successText} (Saved locally; run Supabase SQL migration to share across all staff.)` });
    } else {
      setFeedback({ type: 'success', text: successText });
    }
    return true;
  };

  const handleAddCategory = async (e) => {
    e.preventDefault();
    const res = await addCategory({ label: newLabel, accent: newAccent });
    if (showResultFeedback(res, `Added category "${res.addedCategory?.label || newLabel.trim()}".`)) {
      setNewLabel('');
      setNewAccent(CATEGORY_COLOR_PRESETS[(customCategories.length + 1) % CATEGORY_COLOR_PRESETS.length].hex);
    }
  };

  const startEditCategory = (cat) => {
    setDeletingCatId(null);
    setEditingCatId(cat.id);
    setEditLabel(cat.label);
    setEditAccent(cat.accent);
  };

  const handleSaveEditCategory = async (catId) => {
    const res = await updateCategory(catId, { label: editLabel, accent: editAccent });
    if (showResultFeedback(res, `Updated category "${editLabel.trim()}".`)) {
      setEditingCatId(null);
    }
  };

  const startDeleteCategory = (cat) => {
    setEditingCatId(null);
    const remaining = customCategories.filter((c) => c.id !== cat.id);
    if (remaining.length === 0) {
      setFeedback({ type: 'error', text: 'At least one category must remain.' });
      return;
    }
    const count = toolCountsByCat[cat.id] || 0;
    if (count === 0) {
      handleConfirmDelete(cat.id, remaining[0].id);
      return;
    }
    setDeletingCatId(cat.id);
    setReassignTargetId(remaining[0].id);
  };

  const handleConfirmDelete = async (catId, fallbackId) => {
    const targetName = categoryMeta[fallbackId]?.label || fallbackId;
    const removedName = categoryMeta[catId]?.label || catId;
    const res = await removeCategory(catId, fallbackId);
    if (showResultFeedback(res, `Removed "${removedName}" and moved assigned tools to "${targetName}".`)) {
      setDeletingCatId(null);
    }
  };

  const handleSingleToolCategoryChange = async (tool, nextCatId) => {
    const res = await assignToolCategory(tool.key, nextCatId);
    showResultFeedback(res, `Moved "${tool.title}" to "${categoryMeta[nextCatId]?.label || nextCatId}".`);
  };

  const toggleSelectTool = (toolKey) => {
    setSelectedToolKeys((prev) =>
      prev.includes(toolKey) ? prev.filter((k) => k !== toolKey) : [...prev, toolKey]
    );
  };

  const handleBulkMove = async () => {
    const targetId = bulkTargetCat || customCategories[0]?.id;
    if (!targetId || selectedToolKeys.length === 0) return;
    const count = selectedToolKeys.length;
    const res = await bulkAssignToolsCategory(selectedToolKeys, targetId);
    if (showResultFeedback(res, `Moved ${count} tool${count > 1 ? 's' : ''} to "${categoryMeta[targetId]?.label || targetId}".`)) {
      setSelectedToolKeys([]);
    }
  };

  const handleResetDefaults = async () => {
    const res = await resetCategoryDefaults();
    setConfirmReset(false);
    setEditingCatId(null);
    setDeletingCatId(null);
    setSelectedToolKeys([]);
    showResultFeedback(res, 'Restored default categories and tool assignments.');
  };

  const effectiveBulkTarget =
    bulkTargetCat && customCategories.some((c) => c.id === bulkTargetCat)
      ? bulkTargetCat
      : (customCategories[0]?.id || '');

  return (
    <div style={styles.overlay} onClick={onClose}>
      <div style={styles.modal} onClick={(e) => e.stopPropagation()}>
        {/* Modal Header */}
        <div style={styles.header}>
          <div style={{ display: 'flex', alignItems: 'center', gap: '10px' }}>
            <div style={{
              width: '36px',
              height: '36px',
              borderRadius: '10px',
              backgroundColor: 'var(--accent-soft)',
              color: 'var(--accent-glow, var(--accent))',
              display: 'flex',
              alignItems: 'center',
              justifyContent: 'center'
            }}>
              <Tags size={18} />
            </div>
            <div>
              <h3 style={{ margin: 0, fontSize: '16px', fontWeight: 800 }}>
                Manage Tool Categories &amp; Organization
              </h3>
              <p style={{ margin: '2px 0 0 0', fontSize: '12px', color: 'var(--muted)' }}>
                Create, rename, recolor, reorder, or remove categories and reassign any module.
              </p>
            </div>
          </div>

          <button
            type="button"
            onClick={onClose}
            style={{ background: 'none', border: 'none', color: 'var(--muted)', cursor: 'pointer', padding: '4px' }}
            aria-label="Close Category Manager"
          >
            <X size={19} />
          </button>
        </div>

        {/* Navigation Tabs & Cloud Status */}
        <div style={styles.tabRow}>
          <div data-tool-tabs style={{ display: 'flex', gap: '8px', flexWrap: 'wrap' }}>
            <button
              type="button"
              aria-pressed={activeTab === 'categories'} onClick={() => setActiveTab('categories')}
              style={styles.tabBtn(activeTab === 'categories')}
            >
              <Tags size={14} /> Categories ({customCategories.length})
            </button>
            <button
              type="button"
              aria-pressed={activeTab === 'tools'} onClick={() => setActiveTab('tools')}
              style={styles.tabBtn(activeTab === 'tools')}
            >
              <Layers size={14} /> Assign Tools ({tools.length})
            </button>
          </div>

          <div
            title={cloudNote || (cloudStatus === 'synced' ? 'Categories synced via Supabase portal_settings' : 'Stored in local browser storage')}
            style={{
              display: 'inline-flex',
              alignItems: 'center',
              gap: '5px',
              padding: '4px 10px',
              borderRadius: '999px',
              fontSize: '11px',
              fontWeight: 700,
              backgroundColor: cloudStatus === 'synced' ? 'rgba(16, 185, 129, 0.12)' : 'rgba(245, 158, 11, 0.12)',
              color: cloudStatus === 'synced' ? 'var(--success-ink)' : 'var(--warning-ink)'
            }}
          >
            {cloudStatus === 'synced' ? <Cloud size={12} /> : <HardDrive size={12} />}
            {cloudStatus === 'synced' ? 'Cloud Synced' : (cloudStatus === 'syncing' ? 'Syncing...' : 'Local Active')}
          </div>
        </div>

        {/* Modal Body */}
        <div style={styles.body}>
          {feedback && (
            <div style={{
              padding: '10px 12px',
              borderRadius: '9px',
              fontSize: '12.5px',
              display: 'flex',
              justifyContent: 'space-between',
              alignItems: 'center',
              gap: '8px',
              backgroundColor:
                feedback.type === 'error'
                  ? 'rgba(239, 68, 68, 0.11)'
                  : feedback.type === 'warning'
                    ? 'rgba(245, 158, 11, 0.12)'
                    : 'rgba(16, 185, 129, 0.11)',
              border: `1px solid ${
                feedback.type === 'error'
                  ? 'rgba(239, 68, 68, 0.3)'
                  : feedback.type === 'warning'
                    ? 'rgba(245, 158, 11, 0.3)'
                    : 'rgba(16, 185, 129, 0.3)'
              }`,
              color:
                feedback.type === 'error'
                  ? 'var(--danger-ink)'
                  : feedback.type === 'warning'
                    ? 'var(--warning-ink)'
                    : 'var(--success-ink)'
            }}>
              <span>{feedback.text}</span>
              <button
                type="button"
                onClick={() => setFeedback(null)}
                style={{ background: 'none', border: 'none', color: 'inherit', cursor: 'pointer', padding: '2px' }}
              >
                <X size={14} />
              </button>
            </div>
          )}

          {activeTab === 'categories' ? (
            <>
              {/* Add New Category Card */}
              <form onSubmit={handleAddCategory} style={styles.card}>
                <div style={{ fontSize: '13px', fontWeight: 700, marginBottom: '10px' }}>
                  Add New Category
                </div>
                <div style={{ display: 'flex', gap: '12px', alignItems: 'center', flexWrap: 'wrap' }}>
                  <input
                    type="text"
                    value={newLabel}
                    onChange={(e) => setNewLabel(e.target.value)}
                    placeholder="e.g. Confidential Section, Question Bank..."
                    maxLength={60}
                    style={{ ...styles.input, flex: '1 1 240px' }}
                  />
                  <ColorPickerRow value={newAccent} onChange={setNewAccent} />
                  <button type="submit" style={styles.primaryBtn}>
                    <Plus size={14} /> Add Category
                  </button>
                </div>
                {newLabel.trim() && (
                  <div style={{ marginTop: '10px', display: 'flex', alignItems: 'center', gap: '8px', fontSize: '12px', color: 'var(--muted)' }}>
                    <span>Badge Preview:</span>
                    <span style={{
                      padding: '3px 10px',
                      borderRadius: '999px',
                      fontSize: '11px',
                      fontWeight: 700,
                      backgroundColor: hexToTintRgba(newAccent, 0.14),
                      color: newAccent
                    }}>
                      {newLabel.trim()}
                    </span>
                  </div>
                )}
              </form>

              {/* Existing Categories List */}
              <div style={{ display: 'flex', flexDirection: 'column', gap: '8px' }}>
                {customCategories.map((cat, index) => {
                  const count = toolCountsByCat[cat.id] || 0;
                  const isEditing = editingCatId === cat.id;
                  const isDeleting = deletingCatId === cat.id;
                  const otherCategories = customCategories.filter((c) => c.id !== cat.id);

                  return (
                    <div
                      key={cat.id}
                      style={{
                        ...styles.card,
                        padding: '12px 14px',
                        borderColor: isEditing ? 'var(--accent)' : (isDeleting ? '#dc2626' : 'var(--line)')
                      }}
                    >
                      {isEditing ? (
                        <div style={{ display: 'flex', flexDirection: 'column', gap: '10px' }}>
                          <div style={{ display: 'flex', gap: '10px', alignItems: 'center', flexWrap: 'wrap' }}>
                            <input
                              type="text"
                              value={editLabel}
                              onChange={(e) => setEditLabel(e.target.value)}
                              maxLength={60}
                              style={{ ...styles.input, flex: '1 1 220px' }}
                              autoFocus
                            />
                            <ColorPickerRow value={editAccent} onChange={setEditAccent} />
                            <div style={{ display: 'flex', gap: '6px' }}>
                              <button
                                type="button"
                                style={styles.primaryBtn}
                                onClick={() => handleSaveEditCategory(cat.id)}
                              >
                                <Check size={13} /> Save
                              </button>
                              <button
                                type="button"
                                style={styles.btn}
                                onClick={() => setEditingCatId(null)}
                              >
                                Cancel
                              </button>
                            </div>
                          </div>
                        </div>
                      ) : (
                        <div style={{ display: 'flex', justifyContent: 'space-between', alignItems: 'center', gap: '12px', flexWrap: 'wrap' }}>
                          <div style={{ display: 'flex', alignItems: 'center', gap: '10px' }}>
                            <span style={{
                              width: '14px',
                              height: '14px',
                              borderRadius: '999px',
                              backgroundColor: cat.accent,
                              flexShrink: 0
                            }} />
                            <div>
                              <div style={{ fontWeight: 700, fontSize: '13.5px' }}>{cat.label}</div>
                              <div style={{ fontSize: '11px', color: 'var(--muted)' }}>
                                ID: <code>{cat.id}</code> &bull; {count} assigned {count === 1 ? 'tool' : 'tools'}
                              </div>
                            </div>
                          </div>

                          <div style={{ display: 'flex', alignItems: 'center', gap: '6px' }}>
                            <button
                              type="button"
                              style={{ ...styles.iconBtn, opacity: index === 0 ? 0.4 : 1 }}
                              disabled={index === 0}
                              onClick={() => reorderCategory(cat.id, 'up')}
                              title="Move Up"
                            >
                              <ArrowUp size={14} />
                            </button>
                            <button
                              type="button"
                              style={{ ...styles.iconBtn, opacity: index === customCategories.length - 1 ? 0.4 : 1 }}
                              disabled={index === customCategories.length - 1}
                              onClick={() => reorderCategory(cat.id, 'down')}
                              title="Move Down"
                            >
                              <ArrowDown size={14} />
                            </button>
                            <button
                              type="button"
                              style={styles.btn}
                              onClick={() => {
                                setToolFilterCat(cat.id);
                                setActiveTab('tools');
                              }}
                              title="View or move tools in this category"
                            >
                              {count} Tools
                            </button>
                            <button
                              type="button"
                              style={styles.btn}
                              onClick={() => startEditCategory(cat)}
                              title="Rename or change accent color"
                            >
                              <Edit2 size={13} /> Edit
                            </button>
                            <button
                              type="button"
                              disabled={customCategories.length <= 1}
                              onClick={() => startDeleteCategory(cat)}
                              style={{
                                ...styles.btn,
                                color: customCategories.length <= 1 ? 'var(--muted)' : '#dc2626',
                                opacity: customCategories.length <= 1 ? 0.45 : 1,
                                cursor: customCategories.length <= 1 ? 'not-allowed' : 'pointer'
                              }}
                              title={customCategories.length <= 1 ? 'Cannot delete the last remaining category' : 'Remove category'}
                            >
                              <Trash2 size={13} /> Remove
                            </button>
                          </div>
                        </div>
                      )}

                      {isDeleting && otherCategories.length > 0 && (
                        <div style={{
                          marginTop: '12px',
                          paddingTop: '12px',
                          borderTop: '1px dashed rgba(220, 38, 38, 0.35)',
                          display: 'flex',
                          justifyContent: 'space-between',
                          alignItems: 'center',
                          gap: '10px',
                          flexWrap: 'wrap'
                        }}>
                          <div style={{ fontSize: '12.5px', color: 'var(--ink)' }}>
                            <strong>{count}</strong> {count === 1 ? 'tool is' : 'tools are'} in <strong>{cat.label}</strong>. Move them to:
                          </div>
                          <div style={{ display: 'flex', gap: '8px', alignItems: 'center', flexWrap: 'wrap' }}>
                            <select
                              value={reassignTargetId}
                              onChange={(e) => setReassignTargetId(e.target.value)}
                              style={styles.input}
                            >
                              {otherCategories.map((opt) => (
                                <option key={opt.id} value={opt.id}>{opt.label}</option>
                              ))}
                            </select>
                            <button
                              type="button"
                              onClick={() => handleConfirmDelete(cat.id, reassignTargetId)}
                              style={{
                                ...styles.primaryBtn,
                                backgroundColor: '#dc2626',
                                borderColor: '#dc2626'
                              }}
                            >
                              Move &amp; Remove
                            </button>
                            <button
                              type="button"
                              style={styles.btn}
                              onClick={() => setDeletingCatId(null)}
                            >
                              Cancel
                            </button>
                          </div>
                        </div>
                      )}
                    </div>
                  );
                })}
              </div>
            </>
          ) : (
            <>
              {/* Filter & Bulk Reassign Bar */}
              <div style={{ ...styles.card, display: 'flex', flexDirection: 'column', gap: '10px' }}>
                <div style={{ display: 'flex', gap: '10px', flexWrap: 'wrap', alignItems: 'center' }}>
                  <div style={{ position: 'relative', flex: '1 1 220px' }}>
                    <Search size={14} style={{ position: 'absolute', left: '10px', top: '50%', transform: 'translateY(-50%)', color: 'var(--muted)' }} />
                    <input
                      type="text"
                      value={toolFilterSearch}
                      onChange={(e) => setToolFilterSearch(e.target.value)}
                      placeholder="Search tools..."
                      style={{ ...styles.input, width: '100%', paddingLeft: '32px' }}
                    />
                  </div>
                  <select
                    value={toolFilterCat}
                    onChange={(e) => setToolFilterCat(e.target.value)}
                    style={styles.input}
                  >
                    <option value="all">All Categories ({tools.length})</option>
                    {customCategories.map((c) => (
                      <option key={c.id} value={c.id}>
                        {c.label} ({toolCountsByCat[c.id] || 0})
                      </option>
                    ))}
                  </select>
                  <button
                    type="button"
                    style={styles.btn}
                    onClick={() => {
                      const visibleKeys = filteredTools.map((t) => t.key);
                      const allVisibleSelected =
                        visibleKeys.length > 0 && visibleKeys.every((k) => selectedToolKeys.includes(k));
                      setSelectedToolKeys(
                        allVisibleSelected
                          ? selectedToolKeys.filter((k) => !visibleKeys.includes(k))
                          : Array.from(new Set([...selectedToolKeys, ...visibleKeys]))
                      );
                    }}
                  >
                    {filteredTools.length > 0 && filteredTools.every((t) => selectedToolKeys.includes(t.key))
                      ? 'Unselect Visible'
                      : `Select Visible (${filteredTools.length})`}
                  </button>
                </div>

                {selectedToolKeys.length > 0 && (
                  <div style={{
                    display: 'flex',
                    justifyContent: 'space-between',
                    alignItems: 'center',
                    gap: '10px',
                    flexWrap: 'wrap',
                    padding: '9px 12px',
                    borderRadius: '9px',
                    backgroundColor: 'var(--accent-soft)',
                    border: '1px solid var(--accent)'
                  }}>
                    <span style={{ fontSize: '12.5px', fontWeight: 700, color: 'var(--accent-glow, var(--accent))' }}>
                      {selectedToolKeys.length} {selectedToolKeys.length === 1 ? 'tool' : 'tools'} selected
                    </span>
                    <div style={{ display: 'flex', gap: '8px', alignItems: 'center', flexWrap: 'wrap' }}>
                      <select
                        value={effectiveBulkTarget}
                        onChange={(e) => setBulkTargetCat(e.target.value)}
                        style={styles.input}
                      >
                        {customCategories.map((c) => (
                          <option key={c.id} value={c.id}>{c.label}</option>
                        ))}
                      </select>
                      <button type="button" style={styles.primaryBtn} onClick={handleBulkMove}>
                        Move Selected
                      </button>
                      <button type="button" style={styles.btn} onClick={() => setSelectedToolKeys([])}>
                        Clear
                      </button>
                    </div>
                  </div>
                )}
              </div>

              {/* Tool Rows */}
              <div style={{ display: 'flex', flexDirection: 'column', gap: '8px' }}>
                {filteredTools.length === 0 ? (
                  <div style={{ ...styles.card, textAlign: 'center', color: 'var(--muted)', fontSize: '13px' }}>
                    No tools matched your search filter.
                  </div>
                ) : (
                  filteredTools.map((tool) => {
                    const IconComp = tool.icon;
                    const cat = categoryMeta[tool.category];
                    const checked = selectedToolKeys.includes(tool.key);
                    return (
                      <div
                        key={tool.key}
                        style={{
                          ...styles.card,
                          padding: '10px 14px',
                          display: 'flex',
                          justifyContent: 'space-between',
                          alignItems: 'center',
                          gap: '12px',
                          flexWrap: 'wrap',
                          borderColor: checked ? 'var(--accent)' : 'var(--line)'
                        }}
                      >
                        <div style={{ display: 'flex', alignItems: 'center', gap: '10px', flex: '1 1 280px' }}>
                          <button
                            type="button"
                            onClick={() => toggleSelectTool(tool.key)}
                            style={{ background: 'none', border: 'none', padding: 0, cursor: 'pointer', display: 'flex', color: checked ? 'var(--accent)' : 'var(--muted)' }}
                            aria-label={`Select ${tool.title}`}
                          >
                            {checked ? <CheckSquare size={17} /> : <Square size={17} />}
                          </button>
                          <div style={{
                            width: '32px',
                            height: '32px',
                            borderRadius: '8px',
                            backgroundColor: cat?.tint || 'var(--accent-soft)',
                            display: 'flex',
                            alignItems: 'center',
                            justifyContent: 'center',
                            flexShrink: 0
                          }}>
                            <IconComp size={16} color={tool.accentOverride || cat?.accent || 'var(--accent)'} />
                          </div>
                          <div>
                            <div style={{ fontSize: '13px', fontWeight: 700, display: 'flex', alignItems: 'center', gap: '6px', flexWrap: 'wrap' }}>
                              <span>{tool.title}</span>
                              {tool.isCategoryOverridden && (
                                <span style={{
                                  fontSize: '10px',
                                  fontWeight: 700,
                                  padding: '1px 6px',
                                  borderRadius: '999px',
                                  backgroundColor: 'var(--accent-soft)',
                                  color: 'var(--accent-glow, var(--accent))'
                                }}>
                                  Custom
                                </span>
                              )}
                            </div>
                            <div style={{ fontSize: '11px', color: 'var(--muted)' }}>
                              {tool.route}
                            </div>
                          </div>
                        </div>

                        <div style={{ display: 'flex', alignItems: 'center', gap: '8px' }}>
                          <select
                            value={tool.category}
                            onChange={(e) => handleSingleToolCategoryChange(tool, e.target.value)}
                            aria-label={`Category for ${tool.title}`}
                            style={{
                              ...styles.input,
                              minWidth: '200px',
                              fontWeight: 600
                            }}
                          >
                            {customCategories.map((c) => (
                              <option key={c.id} value={c.id}>
                                {c.label}
                              </option>
                            ))}
                          </select>
                        </div>
                      </div>
                    );
                  })
                )}
              </div>
            </>
          )}
        </div>

        {/* Footer */}
        <div style={styles.footer}>
          <div style={{ display: 'flex', alignItems: 'center', gap: '8px' }}>
            {confirmReset ? (
              <>
                <span style={{ fontSize: '12px', color: '#dc2626', fontWeight: 600 }}>
                  Restore default categories &amp; tool mapping?
                </span>
                <button
                  type="button"
                  onClick={handleResetDefaults}
                  style={{ ...styles.primaryBtn, backgroundColor: '#dc2626', borderColor: '#dc2626', padding: '6px 11px', fontSize: '12px' }}
                >
                  Confirm Reset
                </button>
                <button
                  type="button"
                  onClick={() => setConfirmReset(false)}
                  style={{ ...styles.btn, padding: '6px 11px', fontSize: '12px' }}
                >
                  Cancel
                </button>
              </>
            ) : (
              <button
                type="button"
                onClick={() => setConfirmReset(true)}
                style={styles.btn}
              >
                <RotateCcw size={13} /> Reset to Defaults
              </button>
            )}
          </div>

          <button type="button" onClick={onClose} style={styles.primaryBtn}>
            <Check size={14} /> Done
          </button>
        </div>
      </div>
    </div>
  );
};

export default CategoryManagerModal;
