export const TOOL_CATEGORY_STORAGE_KEY = 'opsgrid_tool_category_config_v1';
export const PORTAL_CATEGORY_SETTING_KEY = 'tool_category_config';

export const CATEGORY_COLOR_PRESETS = [
  { label: 'Indigo', hex: '#6366f1' },
  { label: 'Ocean Blue', hex: '#0284c7' },
  { label: 'Emerald', hex: '#059669' },
  { label: 'Amber', hex: '#d97706' },
  { label: 'Crimson', hex: '#e11d48' },
  { label: 'Violet', hex: '#7c3aed' },
  { label: 'Teal', hex: '#0d9488' },
  { label: 'Slate', hex: '#475569' }
];

export const DEFAULT_CATEGORY_LIST = [
  { id: 'exams', label: 'Exams & Results', accent: '#6366f1' },
  { id: 'admissions', label: 'Admissions & Masters', accent: '#0284c7' },
  { id: 'finance', label: 'Finance & Data Ops', accent: '#059669' },
  { id: 'utilities', label: 'Document & Link Utilities', accent: '#d97706' }
];

export const normalizeHexColor = (value, fallback = '#0d6e8a') => {
  const raw = String(value || '').trim();
  if (/^#[0-9a-fA-F]{6}$/.test(raw)) return raw.toLowerCase();
  if (/^#[0-9a-fA-F]{3}$/.test(raw)) {
    const [, r, g, b] = raw;
    return `#${r}${r}${g}${g}${b}${b}`.toLowerCase();
  }
  return fallback;
};

export const hexToTintRgba = (hex, alpha = 0.12) => {
  const clean = normalizeHexColor(hex);
  const r = parseInt(clean.slice(1, 3), 16);
  const g = parseInt(clean.slice(3, 5), 16);
  const b = parseInt(clean.slice(5, 7), 16);
  return `rgba(${r}, ${g}, ${b}, ${alpha})`;
};

export const slugifyCategoryId = (label, existingIds = []) => {
  const taken = new Set((existingIds || []).map((id) => String(id).toLowerCase()));
  taken.add('all');

  const baseSlug = String(label || '')
    .trim()
    .toLowerCase()
    .replace(/[^a-z0-9]+/g, '-')
    .replace(/^-+|-+$/g, '')
    .slice(0, 36);

  const root = baseSlug && !['all', 'none'].includes(baseSlug) ? baseSlug : 'category';
  if (!taken.has(root)) return root;

  let counter = 2;
  while (taken.has(`${root}-${counter}`)) {
    counter += 1;
  }
  return `${root}-${counter}`;
};

export const createDefaultCategoryConfig = () => ({
  categories: DEFAULT_CATEGORY_LIST.map((cat) => ({ ...cat })),
  toolCategoryOverrides: {},
  updatedAt: null
});

export const sanitizeCategoryConfig = (rawConfig, baseTools = []) => {
  const fallback = createDefaultCategoryConfig();
  if (!rawConfig || typeof rawConfig !== 'object') return fallback;

  const rawCategories = Array.isArray(rawConfig.categories) ? rawConfig.categories : [];
  const seenIds = new Set(['all']);
  const categories = [];

  for (const item of rawCategories) {
    if (!item || typeof item !== 'object') continue;
    const rawLabel = String(item.label || '').trim().slice(0, 60);
    if (!rawLabel) continue;

    let id = String(item.id || '')
      .trim()
      .toLowerCase()
      .replace(/[^a-z0-9_-]+/g, '-')
      .replace(/^-+|-+$/g, '')
      .slice(0, 48);

    if (!id || seenIds.has(id)) {
      id = slugifyCategoryId(rawLabel, Array.from(seenIds));
    }
    seenIds.add(id);

    const accent = normalizeHexColor(item.accent, '#0d6e8a');
    categories.push({ id, label: rawLabel, accent });
  }

  const effectiveCategories = categories.length > 0 ? categories : fallback.categories;
  const validCatIds = new Set(effectiveCategories.map((c) => c.id));
  const validToolKeys = baseTools.length > 0 ? new Set(baseTools.map((t) => t.key)) : null;

  const rawOverrides =
    rawConfig.toolCategoryOverrides && typeof rawConfig.toolCategoryOverrides === 'object'
      ? rawConfig.toolCategoryOverrides
      : {};

  const toolCategoryOverrides = {};
  for (const [toolKey, targetCatId] of Object.entries(rawOverrides)) {
    if (toolKey === '__proto__' || toolKey === 'constructor' || toolKey === 'prototype') continue;
    if (validToolKeys && !validToolKeys.has(toolKey)) continue;
    if (typeof targetCatId !== 'string' || !validCatIds.has(targetCatId)) continue;

    const baseTool = baseTools.find((t) => t.key === toolKey);
    if (baseTool && baseTool.category === targetCatId) continue;

    toolCategoryOverrides[toolKey] = targetCatId;
  }

  return {
    categories: effectiveCategories,
    toolCategoryOverrides,
    updatedAt: typeof rawConfig.updatedAt === 'string' ? rawConfig.updatedAt : null
  };
};

export const resolveCatalogWithConfig = (baseTools = [], config) => {
  const cleanConfig = sanitizeCategoryConfig(config, baseTools);
  const categoryList = cleanConfig.categories;
  const validCatIds = new Set(categoryList.map((c) => c.id));
  const firstCatId = categoryList[0]?.id || 'utilities';

  const categories = [
    { id: 'all', label: 'All Modules' },
    ...categoryList.map((c) => ({ id: c.id, label: c.label }))
  ];

  const categoryMeta = {};
  for (const cat of categoryList) {
    categoryMeta[cat.id] = {
      id: cat.id,
      label: cat.label,
      accent: cat.accent,
      tint: hexToTintRgba(cat.accent, 0.12)
    };
  }

  const tools = baseTools.map((tool) => {
    const overrideCat = cleanConfig.toolCategoryOverrides[tool.key];
    const candidateCat = overrideCat || tool.category;
    const effectiveCat = validCatIds.has(candidateCat) ? candidateCat : firstCatId;
    return {
      ...tool,
      category: effectiveCat,
      defaultCategory: tool.category,
      isCategoryOverridden: effectiveCat !== tool.category
    };
  });

  return {
    config: cleanConfig,
    categories,
    customCategories: categoryList,
    categoryMeta,
    tools
  };
};

export const addCategoryToConfig = (config, { label, accent }, baseTools = []) => {
  const cleanConfig = sanitizeCategoryConfig(config, baseTools);
  const trimmed = String(label || '').trim().slice(0, 60);
  if (!trimmed) {
    return { ok: false, error: 'Category name is required.', config: cleanConfig };
  }
  const duplicate = cleanConfig.categories.find(
    (c) => c.label.trim().toLowerCase() === trimmed.toLowerCase()
  );
  if (duplicate) {
    return { ok: false, error: `Category "${duplicate.label}" already exists.`, config: cleanConfig };
  }

  const id = slugifyCategoryId(trimmed, cleanConfig.categories.map((c) => c.id));
  const nextCategory = {
    id,
    label: trimmed,
    accent: normalizeHexColor(accent, CATEGORY_COLOR_PRESETS[cleanConfig.categories.length % CATEGORY_COLOR_PRESETS.length].hex)
  };

  return {
    ok: true,
    addedCategory: nextCategory,
    config: {
      ...cleanConfig,
      categories: [...cleanConfig.categories, nextCategory],
      updatedAt: new Date().toISOString()
    }
  };
};

export const updateCategoryInConfig = (config, categoryId, { label, accent }, baseTools = []) => {
  const cleanConfig = sanitizeCategoryConfig(config, baseTools);
  const idx = cleanConfig.categories.findIndex((c) => c.id === categoryId);
  if (idx === -1) {
    return { ok: false, error: 'Category not found.', config: cleanConfig };
  }

  const trimmed = String(label || '').trim().slice(0, 60);
  if (!trimmed) {
    return { ok: false, error: 'Category name cannot be empty.', config: cleanConfig };
  }

  const duplicate = cleanConfig.categories.find(
    (c) => c.id !== categoryId && c.label.trim().toLowerCase() === trimmed.toLowerCase()
  );
  if (duplicate) {
    return { ok: false, error: `Another category is already named "${duplicate.label}".`, config: cleanConfig };
  }

  const nextCategories = cleanConfig.categories.map((c) =>
    c.id === categoryId
      ? { ...c, label: trimmed, accent: normalizeHexColor(accent, c.accent) }
      : c
  );

  return {
    ok: true,
    config: {
      ...cleanConfig,
      categories: nextCategories,
      updatedAt: new Date().toISOString()
    }
  };
};

export const reorderCategoryInConfig = (config, categoryId, direction, baseTools = []) => {
  const cleanConfig = sanitizeCategoryConfig(config, baseTools);
  const idx = cleanConfig.categories.findIndex((c) => c.id === categoryId);
  if (idx === -1) {
    return { ok: false, error: 'Category not found.', config: cleanConfig };
  }

  const targetIdx = direction === 'up' ? idx - 1 : idx + 1;
  if (targetIdx < 0 || targetIdx >= cleanConfig.categories.length) {
    return { ok: true, config: cleanConfig };
  }

  const nextCategories = [...cleanConfig.categories];
  const [moved] = nextCategories.splice(idx, 1);
  nextCategories.splice(targetIdx, 0, moved);

  return {
    ok: true,
    config: {
      ...cleanConfig,
      categories: nextCategories,
      updatedAt: new Date().toISOString()
    }
  };
};

export const removeCategoryFromConfig = (config, categoryId, fallbackCategoryId, baseTools = []) => {
  const cleanConfig = sanitizeCategoryConfig(config, baseTools);
  if (cleanConfig.categories.length <= 1) {
    return { ok: false, error: 'At least one category must remain.', config: cleanConfig };
  }

  const exists = cleanConfig.categories.some((c) => c.id === categoryId);
  if (!exists) {
    return { ok: false, error: 'Category not found.', config: cleanConfig };
  }

  const remaining = cleanConfig.categories.filter((c) => c.id !== categoryId);
  const targetFallback = remaining.some((c) => c.id === fallbackCategoryId)
    ? fallbackCategoryId
    : remaining[0].id;

  const { tools } = resolveCatalogWithConfig(baseTools, cleanConfig);
  const nextOverrides = { ...cleanConfig.toolCategoryOverrides };

  for (const tool of tools) {
    if (tool.category === categoryId) {
      if (tool.defaultCategory === targetFallback) {
        delete nextOverrides[tool.key];
      } else {
        nextOverrides[tool.key] = targetFallback;
      }
    }
  }

  // Ensure any stale overrides targeting deleted category outside baseTools are cleared
  for (const [key, val] of Object.entries(nextOverrides)) {
    if (val === categoryId) {
      nextOverrides[key] = targetFallback;
    }
  }

  return {
    ok: true,
    reassignedTo: targetFallback,
    config: sanitizeCategoryConfig(
      {
        categories: remaining,
        toolCategoryOverrides: nextOverrides,
        updatedAt: new Date().toISOString()
      },
      baseTools
    )
  };
};

export const setToolCategoryInConfig = (config, toolKey, targetCategoryId, baseTools = []) => {
  const cleanConfig = sanitizeCategoryConfig(config, baseTools);
  if (!cleanConfig.categories.some((c) => c.id === targetCategoryId)) {
    return { ok: false, error: 'Selected category does not exist.', config: cleanConfig };
  }
  const baseTool = baseTools.find((t) => t.key === toolKey);
  if (!baseTool) {
    return { ok: false, error: `Unknown tool key "${toolKey}".`, config: cleanConfig };
  }

  const nextOverrides = { ...cleanConfig.toolCategoryOverrides };
  if (baseTool.category === targetCategoryId) {
    delete nextOverrides[toolKey];
  } else {
    nextOverrides[toolKey] = targetCategoryId;
  }

  return {
    ok: true,
    config: {
      ...cleanConfig,
      toolCategoryOverrides: nextOverrides,
      updatedAt: new Date().toISOString()
    }
  };
};

export const bulkSetToolsCategoryInConfig = (config, toolKeys = [], targetCategoryId, baseTools = []) => {
  const cleanConfig = sanitizeCategoryConfig(config, baseTools);
  if (!cleanConfig.categories.some((c) => c.id === targetCategoryId)) {
    return { ok: false, error: 'Selected category does not exist.', config: cleanConfig };
  }

  const keySet = new Set(Array.isArray(toolKeys) ? toolKeys : []);
  const nextOverrides = { ...cleanConfig.toolCategoryOverrides };

  for (const tool of baseTools) {
    if (!keySet.has(tool.key)) continue;
    if (tool.category === targetCategoryId) {
      delete nextOverrides[tool.key];
    } else {
      nextOverrides[tool.key] = targetCategoryId;
    }
  }

  return {
    ok: true,
    config: {
      ...cleanConfig,
      toolCategoryOverrides: nextOverrides,
      updatedAt: new Date().toISOString()
    }
  };
};

export const readLocalCategoryConfig = (baseTools = []) => {
  try {
    if (typeof window === 'undefined' || !window.localStorage) {
      return createDefaultCategoryConfig();
    }
    const raw = window.localStorage.getItem(TOOL_CATEGORY_STORAGE_KEY);
    if (!raw) return createDefaultCategoryConfig();
    return sanitizeCategoryConfig(JSON.parse(raw), baseTools);
  } catch {
    return createDefaultCategoryConfig();
  }
};

export const writeLocalCategoryConfig = (config) => {
  try {
    if (typeof window === 'undefined' || !window.localStorage) return false;
    window.localStorage.setItem(TOOL_CATEGORY_STORAGE_KEY, JSON.stringify(config));
    return true;
  } catch {
    return false;
  }
};
