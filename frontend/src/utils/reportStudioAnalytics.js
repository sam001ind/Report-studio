/**
 * Report Template Studio — Generic Analytics Engine (Pure ESM, Node-testable)
 *
 * Zero React/DOM dependencies and strictly no circular imports from reportStudioEngine.js.
 * Powers:
 *   1. Derived / Classification Fields (IF/ELSE rules, Regex Extract, Coalesce, Numeric Buckets)
 *   2. 2D Cross-Tab, Nested & Multi-Breakdown Matrix Pivot Engine
 *   3. Secondary Lookup Join & Variance Metrics (Occupancy %, Vacancy, Excess, Status Band)
 *   4. Dataset Health Diagnostics
 *   5. Smart Multi-Section Report Pack Builder & Pipeline Runner
 */

const LONG_DIGIT_STRING = /^\d{12,}$/;
const KEY_SEP = '\u0001';

const ROMAN_TO_INT = { I: 1, II: 2, III: 3, IV: 4, V: 5, VI: 6, VII: 7, VIII: 8 };
const INT_TO_ROMAN = { 1: 'I', 2: 'II', 3: 'III', 4: 'IV', 5: 'V', 6: 'VI', 7: 'VII', 8: 'VIII' };

// ---------------------------------------------------------------------------
// 1. SHARED HELPERS
// ---------------------------------------------------------------------------

/**
 * Normalizes a string key for resilient joins (trim, collapse whitespace, lowercase).
 */
export const normalizeJoinKey = (val) =>
  String(val ?? '')
    .replace(/[\u00A0\u200B\uFEFF]/g, ' ')
    .replace(/\s+/g, ' ')
    .trim()
    .toLowerCase();

/**
 * Strict numeric parser that protects 12+ digit IDs (PRN, Form No, Account No) from coercion.
 */
export const parseAnalyticsNumber = (val) => {
  if (val === null || val === undefined || val === '') return NaN;
  if (typeof val === 'number') return Number.isFinite(val) ? val : NaN;
  const s = String(val).trim();
  if (!s) return NaN;
  if (LONG_DIGIT_STRING.test(s.replace(/^['+]/, ''))) return NaN;
  const cleaned = s.replace(/^[₹$€£]\s*/, '').replace(/,/g, '');
  if (!/^-?\d+(?:\.\d+)?$/.test(cleaned)) return NaN;
  const num = Number(cleaned);
  return Number.isFinite(num) ? num : NaN;
};

/**
 * Finds the best matching column header using exact case-insensitive matches first,
 * then regex patterns in priority order.
 */
export const findMatchingColumn = (columns = [], patterns = []) => {
  if (!Array.isArray(columns) || columns.length === 0) return '';
  const list = columns.filter(Boolean).map((c) => String(c));

  for (const pat of patterns) {
    if (typeof pat === 'string') {
      const target = pat.trim().toLowerCase();
      const exact = list.find((c) => c.trim().toLowerCase() === target);
      if (exact) return exact;
    } else if (pat instanceof RegExp) {
      const hit = list.find((c) => pat.test(c.trim()));
      if (hit) return hit;
    }
  }
  return '';
};

const makeUniqueColName = (baseName, usedSet) => {
  const clean = String(baseName || 'Column').trim() || 'Column';
  if (!usedSet.has(clean)) {
    usedSet.add(clean);
    return clean;
  }
  let n = 2;
  while (usedSet.has(`${clean}_${n}`)) n += 1;
  const out = `${clean}_${n}`;
  usedSet.add(out);
  return out;
};

const aggregateNumericArray = (nums, agg = 'sum') => {
  if (!nums.length) return 0;
  let val = 0;
  if (agg === 'sum') val = nums.reduce((a, b) => a + b, 0);
  else if (agg === 'avg') val = nums.reduce((a, b) => a + b, 0) / nums.length;
  else if (agg === 'min') val = Math.min(...nums);
  else if (agg === 'max') val = Math.max(...nums);
  return Math.round(val * 10000) / 10000;
};

const toRomanIfPossible = (rawToken) => {
  const s = String(rawToken ?? '').trim().toUpperCase();
  if (ROMAN_TO_INT[s]) return s;
  const n = parseInt(s, 10);
  if (INT_TO_ROMAN[n]) return INT_TO_ROMAN[n];
  return String(rawToken ?? '').trim();
};

// ---------------------------------------------------------------------------
// 2. DERIVED / CLASSIFICATION FIELDS ENGINE
// ---------------------------------------------------------------------------

const matchesRuleCondition = (row, cond) => {
  if (!cond || !cond.col) return false;
  const raw = row[cond.col];
  const str = String(raw ?? '').trim();
  const text = str.toLowerCase();
  const target = String(cond.val ?? '').trim();
  const targetLower = target.toLowerCase();

  switch (cond.op) {
    case 'is_blank':
      return text === '';
    case 'not_blank':
      return text !== '';
    case 'equals':
      return text === targetLower;
    case 'not_equals':
      return text !== targetLower;
    case 'contains':
      return targetLower !== '' && text.includes(targetLower);
    case 'not_contains':
      return targetLower === '' ? true : !text.includes(targetLower);
    case 'starts_with':
      return targetLower !== '' && text.startsWith(targetLower);
    case 'ends_with':
      return targetLower !== '' && text.endsWith(targetLower);
    case 'regex':
      if (!target) return false;
      try {
        return new RegExp(target, 'i').test(str);
      } catch {
        return false;
      }
    case 'gt':
    case 'gte':
    case 'lt':
    case 'lte': {
      const nVal = parseAnalyticsNumber(raw);
      const nTarget = parseAnalyticsNumber(cond.val);
      if (!Number.isFinite(nVal) || !Number.isFinite(nTarget)) return false;
      if (cond.op === 'gt') return nVal > nTarget;
      if (cond.op === 'gte') return nVal >= nTarget;
      if (cond.op === 'lt') return nVal < nTarget;
      return nVal <= nTarget;
    }
    default:
      return false;
  }
};

const evaluateDerivedFieldForRow = (row, fieldDef, compiledRegex) => {
  const mode = fieldDef.mode || 'rules';
  const defaultVal = fieldDef.defaultValue ?? '';

  if (mode === 'coalesce') {
    const srcCols = Array.isArray(fieldDef.sourceCols) ? fieldDef.sourceCols.filter(Boolean) : [];
    for (const col of srcCols) {
      const v = row[col];
      if (v !== null && v !== undefined && String(v).trim() !== '') {
        return String(v).trim();
      }
    }
    return defaultVal;
  }

  if (mode === 'bucket') {
    const nVal = parseAnalyticsNumber(row[fieldDef.sourceCol]);
    if (!Number.isFinite(nVal)) return defaultVal;
    const bins = Array.isArray(fieldDef.bins) ? fieldDef.bins : [];
    for (const bin of bins) {
      if (!bin || !bin.label) continue;
      const hasMin = bin.min !== '' && bin.min !== null && bin.min !== undefined;
      const hasMax = bin.max !== '' && bin.max !== null && bin.max !== undefined;
      const minNum = hasMin ? Number(bin.min) : -Infinity;
      const maxNum = hasMax ? Number(bin.max) : Infinity;
      if (Number.isFinite(minNum) || minNum === -Infinity) {
        if (nVal >= minNum && nVal <= maxNum) return bin.label;
      }
    }
    return defaultVal;
  }

  if (mode === 'regex_extract') {
    if (!compiledRegex) return defaultVal;
    const groupIdx = Math.max(0, parseInt(fieldDef.groupIndex, 10) || 1);
    const sources = [fieldDef.sourceCol, fieldDef.fallbackCol].filter(Boolean);
    for (const srcCol of sources) {
      const raw = String(row[srcCol] ?? '').trim();
      if (!raw) continue;
      const m = raw.match(compiledRegex);
      if (m) {
        let extracted = m[groupIdx] !== undefined ? m[groupIdx] : m[0];
        extracted = String(extracted ?? '').trim();
        if (extracted) {
          if (fieldDef.normalizeRoman) extracted = toRomanIfPossible(extracted);
          return `${fieldDef.prefix || ''}${extracted}${fieldDef.suffix || ''}`;
        }
      }
    }
    return defaultVal;
  }

  // Default: 'rules' (ordered IF / ELSE-IF)
  const rules = Array.isArray(fieldDef.rules) ? fieldDef.rules : [];
  for (const rule of rules) {
    if (!rule) continue;
    const conds = Array.isArray(rule.conditions) ? rule.conditions.filter((c) => c && c.col) : [];
    if (conds.length === 0) continue;
    const matched = rule.logic === 'OR'
      ? conds.some((c) => matchesRuleCondition(row, c))
      : conds.every((c) => matchesRuleCondition(row, c));
    if (matched) return rule.output ?? '';
  }
  return defaultVal;
};

/**
 * Applies enabled derived fields sequentially so later fields can reference earlier ones.
 * Fast-path: returns original arrays untouched when no derived field is active.
 */
export const applyDerivedFields = (rows = [], columns = [], derivedFields = []) => {
  const active = (Array.isArray(derivedFields) ? derivedFields : []).filter(
    (f) => f && f.enabled !== false && String(f.name || '').trim()
  );
  if (active.length === 0) {
    return { rows, columns };
  }

  const nextCols = [...columns];
  const colSet = new Set(columns);
  const compiled = active.map((def) => {
    const cleanName = String(def.name).trim();
    if (!colSet.has(cleanName)) {
      colSet.add(cleanName);
      nextCols.push(cleanName);
    }
    let rx = null;
    if (def.mode === 'regex_extract' && def.pattern) {
      try {
        rx = new RegExp(def.pattern, def.flags || 'i');
      } catch {
        rx = null;
      }
    }
    return { def, name: cleanName, rx };
  });

  const nextRows = rows.map((row) => {
    const copy = { ...row };
    for (let i = 0; i < compiled.length; i++) {
      const { def, name, rx } = compiled[i];
      copy[name] = evaluateDerivedFieldForRow(copy, def, rx);
    }
    return copy;
  });

  return { rows: nextRows, columns: nextCols };
};

export const DERIVED_FIELD_RECIPES = [
  { id: 'domicile', label: 'Domicile (Home/Other/Foreign)', shortLabel: 'Domicile' },
  { id: 'year_of_study', label: 'Year of Study (Year I–V)', shortLabel: 'Year of Study' },
  { id: 'disability_status', label: 'Disability Status (PwD / Non-PwD)', shortLabel: 'Disability (PwD)' },
  { id: 'numeric_buckets', label: 'Numeric Buckets / Bands', shortLabel: 'Numeric Buckets' },
  { id: 'custom_rules', label: 'Custom IF / ELSE Rule', shortLabel: 'Custom IF/ELSE' }
];

const uid = (prefix) => `${prefix}_${Date.now()}_${Math.random().toString(36).slice(2, 6)}`;

/**
 * Builds a ready-to-edit generic derived field definition from a recipe ID,
 * auto-mapping column names against the active dataset headers.
 */
export const buildDerivedFieldFromRecipe = (recipeId, columns = [], options = {}) => {
  const homeState = String(options.homeState || 'Kerala').trim() || 'Kerala';
  const homeCountry = String(options.homeCountry || 'India').trim() || 'India';

  if (recipeId === 'domicile') {
    const stateCol = findMatchingColumn(columns, ['State', 'Permanent State', 'Correspondence State', /\bstate\b/i]);
    const countryCol = findMatchingColumn(columns, ['Country', 'Permanent Country', 'Correspondence Country', /\bcountry\b/i]);
    const permStateCol = findMatchingColumn(columns, ['Permanent State', /permanent.*state/i]);
    const permCountryCol = findMatchingColumn(columns, ['Permanent Country', /permanent.*country/i]);
    const corrStateCol = findMatchingColumn(columns, ['Correspondence State', /corresp.*state/i]);
    const corrCountryCol = findMatchingColumn(columns, ['Correspondence Country', /corresp.*country/i]);

    const rules = [];
    const countryPairs = [
      { country: countryCol, state: stateCol },
      { country: permCountryCol, state: permStateCol },
      { country: corrCountryCol, state: corrStateCol }
    ].filter((p, idx, arr) => (p.country || p.state) && arr.findIndex((q) => q.country === p.country && q.state === p.state) === idx);

    if (countryPairs.length > 0) {
      // Check non-home country across available country fields first
      const foreignConds = countryPairs
        .filter((p) => p.country)
        .map((p) => ({ col: p.country, op: 'not_equals', val: homeCountry }));
      if (foreignConds.length > 0) {
        // Only match foreign if that country column is NOT blank and NOT homeCountry
        countryPairs.filter((p) => p.country).forEach((p) => {
          rules.push({
            id: uid('dr'),
            logic: 'AND',
            conditions: [
              { col: p.country, op: 'not_blank', val: '' },
              { col: p.country, op: 'not_equals', val: homeCountry }
            ],
            output: 'Foreign'
          });
        });
      }
      // Home state check (primary, then permanent, then correspondence)
      countryPairs.filter((p) => p.state).forEach((p) => {
        rules.push({
          id: uid('dr'),
          logic: 'AND',
          conditions: [{ col: p.state, op: 'equals', val: homeState }],
          output: homeState
        });
      });
      // Other Indian states (any state present and != homeState)
      countryPairs.filter((p) => p.state).forEach((p) => {
        rules.push({
          id: uid('dr'),
          logic: 'AND',
          conditions: [
            { col: p.state, op: 'not_blank', val: '' },
            { col: p.state, op: 'not_equals', val: homeState }
          ],
          output: 'Other Indian States'
        });
      });
    } else {
      rules.push({
        id: uid('dr'),
        logic: 'AND',
        conditions: [{ col: columns[0] || '', op: 'equals', val: homeState }],
        output: homeState
      });
    }

    return {
      id: uid('df'),
      name: 'Domicile',
      enabled: true,
      mode: 'rules',
      homeState,
      homeCountry,
      rules,
      defaultValue: 'Not Available'
    };
  }

  if (recipeId === 'year_of_study') {
    const srcCol = findMatchingColumn(columns, ['Course Part Name', 'Year of Study', /course\s*part/i, /\byear\b/i]);
    const fallbackCol = findMatchingColumn(columns, ['Program Part Term', 'Term Name', /part\s*term/i, /semester/i]);
    return {
      id: uid('df'),
      name: 'Year of Study',
      enabled: true,
      mode: 'regex_extract',
      sourceCol: srcCol || fallbackCol || columns[0] || '',
      fallbackCol: srcCol && fallbackCol && fallbackCol !== srcCol ? fallbackCol : '',
      pattern: '(?:Year|Yr)\\s*(IV|III|II|I|V|[1-5])\\b',
      flags: 'i',
      groupIndex: 1,
      prefix: 'Year ',
      suffix: '',
      normalizeRoman: true,
      defaultValue: 'Unspecified'
    };
  }

  if (recipeId === 'disability_status') {
    const pwdCol = findMatchingColumn(columns, ['Physical Disability', 'Disability Status', 'Disability', /\bpwd\b/i, /disab/i]);
    const pctCol = findMatchingColumn(columns, ['Physical Disability Percentage', /disab.*(?:pct|percent|%)/i]);
    const rules = [];
    if (pwdCol) {
      rules.push({
        id: uid('dr'),
        logic: 'AND',
        conditions: [
          { col: pwdCol, op: 'not_blank', val: '' },
          { col: pwdCol, op: 'not_equals', val: 'No' },
          { col: pwdCol, op: 'not_equals', val: 'None' },
          { col: pwdCol, op: 'not_equals', val: 'N/A' },
          { col: pwdCol, op: 'not_equals', val: 'NA' },
          { col: pwdCol, op: 'not_equals', val: '0' },
          { col: pwdCol, op: 'not_equals', val: 'False' }
        ],
        output: 'PwD'
      });
    }
    if (pctCol && pctCol !== pwdCol) {
      rules.push({
        id: uid('dr'),
        logic: 'AND',
        conditions: [{ col: pctCol, op: 'gt', val: '0' }],
        output: 'PwD'
      });
    }
    if (rules.length === 0) {
      rules.push({
        id: uid('dr'),
        logic: 'AND',
        conditions: [{ col: columns[0] || '', op: 'not_blank', val: '' }],
        output: 'PwD'
      });
    }
    return {
      id: uid('df'),
      name: 'Disability Status',
      enabled: true,
      mode: 'rules',
      rules,
      defaultValue: 'Non-PwD'
    };
  }

  if (recipeId === 'numeric_buckets') {
    const numCol = findMatchingColumn(columns, [/cgpa/i, /percent/i, /marks/i, /score/i, /income/i, /amount/i]);
    return {
      id: uid('df'),
      name: options.name || (numCol ? `${numCol} Band` : 'Score Band'),
      enabled: true,
      mode: 'bucket',
      sourceCol: numCol || columns[0] || '',
      bins: [
        { id: uid('bn'), label: 'Below 50', min: '', max: 49.99 },
        { id: uid('bn'), label: '50 – 74.99', min: 50, max: 74.99 },
        { id: uid('bn'), label: '75 & Above', min: 75, max: '' }
      ],
      defaultValue: 'Not Available'
    };
  }

  // 'custom_rules'
  return {
    id: uid('df'),
    name: options.name || 'Derived Category',
    enabled: true,
    mode: 'rules',
    rules: [
      {
        id: uid('dr'),
        logic: 'AND',
        conditions: [{ col: columns[0] || '', op: 'equals', val: '' }],
        output: 'Matched'
      }
    ],
    defaultValue: 'Other'
  };
};

// ---------------------------------------------------------------------------
// 3. GENERIC 2D CROSS-TAB & MULTI-BREAKDOWN MATRIX PIVOT ENGINE
// ---------------------------------------------------------------------------

const computeBucketValue = (bucketRows, agg = 'count', valueCol = '') => {
  if (!bucketRows || bucketRows.length === 0) return 0;
  if (agg === 'count') {
    return valueCol
      ? bucketRows.filter((r) => String(r[valueCol] ?? '').trim() !== '').length
      : bucketRows.length;
  }
  if (agg === 'count_distinct') {
    if (!valueCol) return bucketRows.length;
    const set = new Set();
    for (let i = 0; i < bucketRows.length; i++) {
      const v = String(bucketRows[i][valueCol] ?? '').trim();
      if (v) set.add(v.toLowerCase());
    }
    return set.size;
  }
  const nums = [];
  for (let i = 0; i < bucketRows.length; i++) {
    const n = parseAnalyticsNumber(bucketRows[i][valueCol]);
    if (Number.isFinite(n)) nums.push(n);
  }
  return aggregateNumericArray(nums, agg);
};

const discoverTopCategories = (rows, col, { maxCategories = 15, includeOthers = true, sortBy = 'alpha' } = {}) => {
  const counts = new Map();
  for (let i = 0; i < rows.length; i++) {
    const v = String(rows[i][col] ?? '').trim() || '(Blank)';
    counts.set(v, (counts.get(v) || 0) + 1);
  }
  const entries = Array.from(counts.entries());
  if (sortBy === 'count_desc') {
    entries.sort((a, b) => b[1] - a[1] || a[0].localeCompare(b[0], undefined, { numeric: true, sensitivity: 'base' }));
  } else {
    entries.sort((a, b) => {
      if (a[0] === '(Blank)') return 1;
      if (b[0] === '(Blank)') return -1;
      return a[0].localeCompare(b[0], undefined, { numeric: true, sensitivity: 'base' });
    });
  }

  const cap = Math.max(1, Math.min(40, parseInt(maxCategories, 10) || 15));
  if (entries.length <= cap) {
    return { categories: entries.map((e) => e[0]), hasOther: false, allowedSet: null };
  }
  const kept = entries.slice(0, cap).map((e) => e[0]);
  return {
    categories: includeOthers ? [...kept, 'Other'] : kept,
    hasOther: Boolean(includeOthers),
    allowedSet: new Set(kept)
  };
};

const buildMetricHeader = (m, idx) => {
  if (m.label && String(m.label).trim()) return String(m.label).trim();
  const agg = String(m.agg || 'sum').toUpperCase();
  return `${agg} of ${m.col || `Rows_${idx + 1}`}`;
};

const valueHintForAgg = (agg) => {
  if (agg === 'count' || agg === 'count_distinct') {
    return { format: 'integer', align: 'right', summary: 'sum' };
  }
  if (agg === 'avg') {
    return { format: 'decimal2', align: 'right', summary: 'avg' };
  }
  return { format: 'decimal2', align: 'right', summary: 'sum' };
};

/**
 * Runs 1D/multi-row Summary OR 2D/nested/multi-breakdown Cross-Tab Matrix aggregation.
 */
export const applyAdvancedPivot = (rows = [], columns = [], pivotConfig = {}) => {
  const rowColsRaw = Array.isArray(pivotConfig.rowCols) && pivotConfig.rowCols.length > 0
    ? pivotConfig.rowCols.filter(Boolean)
    : (pivotConfig.groupCol ? [pivotConfig.groupCol] : []);
  const rowCols = rowColsRaw.filter((c, i) => rowColsRaw.indexOf(c) === i);

  if (rowCols.length === 0) {
    return { rows, columns, columnHints: {} };
  }

  const mode = pivotConfig.mode === 'crosstab' ? 'crosstab' : 'summary';
  const metrics = (Array.isArray(pivotConfig.metrics) ? pivotConfig.metrics : []).filter(
    (m) => m && (m.col || m.agg === 'count')
  );
  const valueAgg = pivotConfig.valueAgg || 'count';
  const valueCol = pivotConfig.valueCol || '';
  const includeRowTotal = pivotConfig.includeRowTotal !== false;
  const includeRowPct = Boolean(pivotConfig.includeRowPct);
  const defaultMaxCats = parseInt(pivotConfig.maxCategories, 10) || 15;
  const defaultIncludeOthers = pivotConfig.includeOthers !== false;

  // Group rows by composite rowCols key
  const buckets = new Map();
  for (let i = 0; i < rows.length; i++) {
    const row = rows[i];
    const keyParts = rowCols.map((c) => String(row[c] ?? '').trim() || '(Blank)');
    const composite = keyParts.join('\u0001');
    let entry = buckets.get(composite);
    if (!entry) {
      entry = { keyParts, bucketRows: [] };
      buckets.set(composite, entry);
    }
    entry.bucketRows.push(row);
  }

  const usedHeaders = new Set();
  const columnHints = {};
  const outCols = [];
  rowCols.forEach((rc) => {
    const name = makeUniqueColName(rc, usedHeaders);
    outCols.push(name);
    columnHints[name] = { format: 'text', align: 'left', summary: 'none' };
  });

  // ---- MODE A: SUMMARY (1D / Multi-Level Row Grouping) ----
  if (mode === 'summary') {
    const primaryCountLabel = valueAgg === 'count_distinct' && valueCol
      ? makeUniqueColName(`Unique ${valueCol}`, usedHeaders)
      : makeUniqueColName('Record Count', usedHeaders);
    outCols.push(primaryCountLabel);
    columnHints[primaryCountLabel] = { format: 'integer', align: 'right', summary: 'sum' };

    const metricSpecs = metrics.map((m, idx) => {
      const hdr = makeUniqueColName(buildMetricHeader(m, idx), usedHeaders);
      outCols.push(hdr);
      columnHints[hdr] = valueHintForAgg(m.agg || 'sum');
      return { m, hdr };
    });

    const outRows = Array.from(buckets.values()).map(({ keyParts, bucketRows }) => {
      const out = {};
      rowCols.forEach((rc, i) => { out[rc] = keyParts[i]; });
      out[primaryCountLabel] = computeBucketValue(bucketRows, valueAgg === 'count_distinct' ? 'count_distinct' : 'count', valueCol);
      metricSpecs.forEach(({ m, hdr }) => {
        out[hdr] = computeBucketValue(bucketRows, m.agg || 'sum', m.col);
      });
      return out;
    });

    return { rows: outRows, columns: outCols, columnHints };
  }

  // ---- MODE B: 2D / NESTED / MULTI-BREAKDOWN CROSS-TAB MATRIX ----
  const colPivotFields = (Array.isArray(pivotConfig.colPivotFields) ? pivotConfig.colPivotFields : []).filter(
    (f) => f && f.col
  );
  if (colPivotFields.length === 0) {
    // Graceful fallback to summary when no column pivot dimension selected
    return applyAdvancedPivot(rows, columns, { ...pivotConfig, mode: 'summary', rowCols });
  }

  const valHint = valueHintForAgg(valueAgg);
  const isNested = Boolean(pivotConfig.nestedColPivot && colPivotFields.length >= 2);
  const grandTotalDenominator = Math.max(
    0,
    computeBucketValue(rows, valueAgg, valueCol)
  );

  // Nested 2-dim matrix: e.g. Year I · Male, Year I · Female, Year I · Total, ...
  if (isNested) {
    const f1 = colPivotFields[0];
    const f2 = colPivotFields[1];
    const d1 = discoverTopCategories(rows, f1.col, {
      maxCategories: f1.maxCategories || Math.min(12, defaultMaxCats),
      includeOthers: f1.includeOthers ?? defaultIncludeOthers,
      sortBy: f1.sortBy || 'alpha'
    });
    const d2 = discoverTopCategories(rows, f2.col, {
      maxCategories: f2.maxCategories || Math.min(10, defaultMaxCats),
      includeOthers: f2.includeOthers ?? defaultIncludeOthers,
      sortBy: f2.sortBy || 'alpha'
    });

    const nestedColSpecs = [];
    d1.categories.forEach((c1) => {
      const pairCols = d2.categories.map((c2) => {
        const hdr = makeUniqueColName(`${c1} · ${c2}`, usedHeaders);
        outCols.push(hdr);
        columnHints[hdr] = { ...valHint };
        return { c1, c2, hdr };
      });
      let subTotalHdr = '';
      if (includeRowTotal) {
        subTotalHdr = makeUniqueColName(`${c1} · Total`, usedHeaders);
        outCols.push(subTotalHdr);
        columnHints[subTotalHdr] = { ...valHint };
      }
      nestedColSpecs.push({ c1, pairCols, subTotalHdr });
    });

    let totalHdr = '';
    if (includeRowTotal) {
      totalHdr = makeUniqueColName('Total', usedHeaders);
      outCols.push(totalHdr);
      columnHints[totalHdr] = { ...valHint };
    }
    let pctHdr = '';
    if (includeRowPct) {
      pctHdr = makeUniqueColName('% Share', usedHeaders);
      outCols.push(pctHdr);
      columnHints[pctHdr] = { format: 'percent', align: 'right', summary: 'sum' };
    }
    const metricSpecs = metrics.map((m, idx) => {
      const hdr = makeUniqueColName(buildMetricHeader(m, idx), usedHeaders);
      outCols.push(hdr);
      columnHints[hdr] = valueHintForAgg(m.agg || 'sum');
      return { m, hdr };
    });

    const outRows = Array.from(buckets.values()).map(({ keyParts, bucketRows }) => {
      const out = {};
      rowCols.forEach((rc, i) => { out[rc] = keyParts[i]; });

      // Partition bucketRows by (cat1, cat2) in a single O(b) pass
      const cellMap = new Map();
      const dim1Map = new Map();
      for (let i = 0; i < bucketRows.length; i++) {
        const r = bucketRows[i];
        let v1 = String(r[f1.col] ?? '').trim() || '(Blank)';
        if (d1.allowedSet && !d1.allowedSet.has(v1)) {
          if (!d1.hasOther) continue;
          v1 = 'Other';
        }
        let v2 = String(r[f2.col] ?? '').trim() || '(Blank)';
        if (d2.allowedSet && !d2.allowedSet.has(v2)) {
          if (!d2.hasOther) continue;
          v2 = 'Other';
        }
        const pairKey = `${v1}\u0001${v2}`;
        let arr = cellMap.get(pairKey);
        if (!arr) { arr = []; cellMap.set(pairKey, arr); }
        arr.push(r);

        let arr1 = dim1Map.get(v1);
        if (!arr1) { arr1 = []; dim1Map.set(v1, arr1); }
        arr1.push(r);
      }

      nestedColSpecs.forEach(({ c1, pairCols, subTotalHdr }) => {
        pairCols.forEach(({ c2, hdr }) => {
          const cellRows = cellMap.get(`${c1}\u0001${c2}`);
          out[hdr] = cellRows ? computeBucketValue(cellRows, valueAgg, valueCol) : 0;
        });
        if (subTotalHdr) {
          const d1Rows = dim1Map.get(c1);
          out[subTotalHdr] = d1Rows ? computeBucketValue(d1Rows, valueAgg, valueCol) : 0;
        }
      });

      const rowTotal = computeBucketValue(bucketRows, valueAgg, valueCol);
      if (totalHdr) out[totalHdr] = rowTotal;
      if (pctHdr) out[pctHdr] = grandTotalDenominator > 0 ? Math.round((rowTotal / grandTotalDenominator) * 100000) / 100000 : 0;

      metricSpecs.forEach(({ m, hdr }) => {
        out[hdr] = computeBucketValue(bucketRows, m.agg || 'sum', m.col);
      });
      return out;
    });

    return { rows: outRows, columns: outCols, columnHints };
  }

  // Standard 2D or Side-by-Side Multi-Breakdown Cross-Tab
  const breakdownSpecs = colPivotFields.map((bf) => {
    const disc = discoverTopCategories(rows, bf.col, {
      maxCategories: bf.maxCategories || defaultMaxCats,
      includeOthers: bf.includeOthers ?? defaultIncludeOthers,
      sortBy: bf.sortBy || 'alpha'
    });
    const usePrefix = colPivotFields.length > 1 || Boolean(bf.prefix && String(bf.prefix).trim());
    const prefixLabel = String(bf.prefix || bf.col || '').trim();
    const catCols = disc.categories.map((cat) => {
      const rawHdr = usePrefix ? `${prefixLabel}: ${cat}` : cat;
      const hdr = makeUniqueColName(rawHdr, usedHeaders);
      outCols.push(hdr);
      columnHints[hdr] = { ...valHint };
      return { cat, hdr };
    });
    return { col: bf.col, disc, catCols };
  });

  let totalHdr = '';
  if (includeRowTotal) {
    totalHdr = makeUniqueColName('Total', usedHeaders);
    outCols.push(totalHdr);
    columnHints[totalHdr] = { ...valHint };
  }
  let pctHdr = '';
  if (includeRowPct) {
    pctHdr = makeUniqueColName('% Share', usedHeaders);
    outCols.push(pctHdr);
    columnHints[pctHdr] = { format: 'percent', align: 'right', summary: 'sum' };
  }
  const metricSpecs = metrics.map((m, idx) => {
    const hdr = makeUniqueColName(buildMetricHeader(m, idx), usedHeaders);
    outCols.push(hdr);
    columnHints[hdr] = valueHintForAgg(m.agg || 'sum');
    return { m, hdr };
  });

  const outRows = Array.from(buckets.values()).map(({ keyParts, bucketRows }) => {
    const out = {};
    rowCols.forEach((rc, i) => { out[rc] = keyParts[i]; });

    breakdownSpecs.forEach(({ col, disc, catCols }) => {
      const catMap = new Map();
      for (let i = 0; i < bucketRows.length; i++) {
        const r = bucketRows[i];
        let v = String(r[col] ?? '').trim() || '(Blank)';
        if (disc.allowedSet && !disc.allowedSet.has(v)) {
          if (!disc.hasOther) continue;
          v = 'Other';
        }
        let arr = catMap.get(v);
        if (!arr) { arr = []; catMap.set(v, arr); }
        arr.push(r);
      }
      catCols.forEach(({ cat, hdr }) => {
        const cRows = catMap.get(cat);
        out[hdr] = cRows ? computeBucketValue(cRows, valueAgg, valueCol) : 0;
      });
    });

    const rowTotal = computeBucketValue(bucketRows, valueAgg, valueCol);
    if (totalHdr) out[totalHdr] = rowTotal;
    if (pctHdr) out[pctHdr] = grandTotalDenominator > 0 ? Math.round((rowTotal / grandTotalDenominator) * 100000) / 100000 : 0;

    metricSpecs.forEach(({ m, hdr }) => {
      out[hdr] = computeBucketValue(bucketRows, m.agg || 'sum', m.col);
    });
    return out;
  });

  return { rows: outRows, columns: outCols, columnHints };
};

// ---------------------------------------------------------------------------
// 4. SECONDARY LOOKUP JOIN & VARIANCE METRICS ENGINE
// ---------------------------------------------------------------------------

/**
 * Classifies occupancy/achievement ratio into a human-readable capacity band.
 */
const getStatusBand = (actual, target) => {
  if (!Number.isFinite(target) || target <= 0) return 'No Intake Data';
  const ratio = actual / target;
  if (ratio > 1) return 'Over-Subscribed (>100%)';
  if (ratio >= 0.95) return 'Full (95–100%)';
  if (ratio >= 0.75) return 'Healthy (75–95%)';
  return 'Under-Enrolled (<75%)';
};

/**
 * Left-joins a secondary lookup/capacity/target table onto `rows` using composite normalized keys,
 * then appends optional variance metrics (`ratio_pct`, `diff_target_minus_actual`,
 * `diff_actual_minus_target`, `status_band`).
 */
export const applyLookupJoin = (rows = [], columns = [], lookupConfig = {}, runtimeLookupRows = []) => {
  const lookupRows = Array.isArray(runtimeLookupRows) && runtimeLookupRows.length > 0
    ? runtimeLookupRows
    : (Array.isArray(lookupConfig?.inlineRows) ? lookupConfig.inlineRows : []);

  const keyMappings = (Array.isArray(lookupConfig?.keyMappings) ? lookupConfig.keyMappings : []).filter(
    (k) => k && k.sourceCol && k.lookupCol
  );
  const bringCols = (Array.isArray(lookupConfig?.bringCols) ? lookupConfig.bringCols : []).filter(
    (b) => b && b.lookupCol
  );
  const varianceMetrics = (Array.isArray(lookupConfig?.varianceMetrics) ? lookupConfig.varianceMetrics : []).filter(
    (vm) => vm && vm.kind && vm.label
  );

  if (!lookupConfig?.enabled || keyMappings.length === 0) {
    return {
      rows,
      columns,
      columnHints: {},
      matchStats: { matched: 0, unmatched: rows.length, totalLookupRows: lookupRows.length }
    };
  }

  // Build composite key index over lookupRows (grouped to support rollup aggregation!)
  const index = new Map();
  for (let i = 0; i < lookupRows.length; i++) {
    const lr = lookupRows[i];
    const key = keyMappings.map((k) => normalizeJoinKey(lr[k.lookupCol])).join(KEY_SEP);
    if (!key.replaceAll(KEY_SEP, '')) continue;
    let bucket = index.get(key);
    if (!bucket) { bucket = []; index.set(key, bucket); }
    bucket.push(lr);
  }

  const usedHeaders = new Set(columns);
  const nextCols = [...columns];
  const columnHints = {};

  const bringSpecs = bringCols.map((b) => {
    const outName = makeUniqueColName(b.label || b.lookupCol, usedHeaders);
    nextCols.push(outName);
    const agg = b.agg || 'sum';
    columnHints[outName] = agg === 'first'
      ? { format: 'auto', align: 'left', summary: 'none' }
      : { format: 'integer', align: 'right', summary: agg === 'avg' ? 'avg' : 'sum' };
    return { ...b, outName, agg };
  });

  const vmSpecs = varianceMetrics.map((vm) => {
    const outName = makeUniqueColName(vm.label, usedHeaders);
    nextCols.push(outName);
    if (vm.kind === 'ratio_pct') {
      columnHints[outName] = { format: 'percent', align: 'right', summary: 'avg' };
    } else if (vm.kind === 'diff_target_minus_actual' || vm.kind === 'diff_actual_minus_target') {
      columnHints[outName] = { format: 'integer', align: 'right', summary: 'sum' };
    } else if (vm.kind === 'status_band') {
      columnHints[outName] = { format: 'text', align: 'center', summary: 'none' };
    }
    return { ...vm, outName };
  });

  let matched = 0;
  let unmatched = 0;

  const nextRows = rows.map((row) => {
    const copy = { ...row };
    const key = keyMappings.map((k) => normalizeJoinKey(row[k.sourceCol])).join('\u0001');
    const matches = index.get(key);

    if (matches && matches.length > 0) matched += 1;
    else unmatched += 1;

    bringSpecs.forEach((b) => {
      if (!matches || matches.length === 0) {
        copy[b.outName] = '';
        return;
      }
      if (b.agg === 'first') {
        const hit = matches.find((m) => String(m[b.lookupCol] ?? '').trim() !== '');
        copy[b.outName] = hit ? hit[b.lookupCol] : '';
        return;
      }
      const nums = [];
      for (let i = 0; i < matches.length; i++) {
        const n = parseAnalyticsNumber(matches[i][b.lookupCol]);
        if (Number.isFinite(n)) nums.push(n);
      }
      if (nums.length === 0) {
        const fallbackText = matches.find((m) => String(m[b.lookupCol] ?? '').trim() !== '');
        copy[b.outName] = fallbackText ? fallbackText[b.lookupCol] : '';
      } else {
        copy[b.outName] = aggregateNumericArray(nums, b.agg);
      }
    });

    vmSpecs.forEach((vm) => {
      const actualNum = parseAnalyticsNumber(copy[vm.actualCol]);
      const targetNum = parseAnalyticsNumber(copy[vm.targetCol]);
      const safeActual = Number.isFinite(actualNum) ? actualNum : 0;

      if (vm.kind === 'ratio_pct') {
        copy[vm.outName] = Number.isFinite(targetNum) && targetNum > 0
          ? Math.round((safeActual / targetNum) * 100000) / 100000
          : '';
      } else if (vm.kind === 'diff_target_minus_actual') {
        copy[vm.outName] = Number.isFinite(targetNum)
          ? Math.round((targetNum - safeActual) * 10000) / 10000
          : '';
      } else if (vm.kind === 'diff_actual_minus_target') {
        copy[vm.outName] = Number.isFinite(targetNum)
          ? Math.round((safeActual - targetNum) * 10000) / 10000
          : '';
      } else if (vm.kind === 'status_band') {
        copy[vm.outName] = getStatusBand(safeActual, targetNum);
      }
    });

    return copy;
  });

  return {
    rows: nextRows,
    columns: nextCols,
    columnHints,
    matchStats: { matched, unmatched, totalLookupRows: lookupRows.length }
  };
};

/**
 * Generates deduplicated, sorted lookup key rows from sourceRows so users can download
 * a ready-to-fill Approved Intake / Target Master Excel template in 1 click.
 */
export const generateLookupTemplateRows = (sourceRows = [], keyCols = [], extraBlankCols = ['Approved Intake']) => {
  const validKeys = (Array.isArray(keyCols) ? keyCols : []).filter(Boolean);
  if (validKeys.length === 0) return { columns: [...extraBlankCols], rows: [] };

  const seen = new Set();
  const uniqueRows = [];

  for (let i = 0; i < sourceRows.length; i++) {
    const r = sourceRows[i];
    const sig = validKeys.map((k) => normalizeJoinKey(r[k])).join(KEY_SEP);
    if (!sig.replaceAll(KEY_SEP, '') || seen.has(sig)) continue;
    seen.add(sig);
    const out = {};
    validKeys.forEach((k) => { out[k] = String(r[k] ?? '').trim(); });
    extraBlankCols.forEach((ec) => { out[ec] = ''; });
    uniqueRows.push(out);
  }

  uniqueRows.sort((a, b) => {
    for (const k of validKeys) {
      const cmp = String(a[k]).localeCompare(String(b[k]), undefined, { numeric: true, sensitivity: 'base' });
      if (cmp !== 0) return cmp;
    }
    return 0;
  });

  return {
    columns: [...validKeys, ...extraBlankCols],
    rows: uniqueRows
  };
};

// ---------------------------------------------------------------------------
// 5. DATASET HEALTH DIAGNOSTICS
// ---------------------------------------------------------------------------

/**
 * Single O(N) health scan reporting duplicate & blank stats on likely ID columns.
 */
export const analyzeDatasetHealth = (rows = [], columns = [], dedupeCol = '') => {
  const rowCount = rows.length;
  const colCount = columns.length;
  const idCandidates = columns.filter((c) =>
    /\b(prn|application|form\s*no|admission.*no|register|reg\.?\s*no|seat\s*no|seat\s*number|roll|record\s*id|employee\s*id|invoice\s*no)\b/i.test(String(c))
  ).slice(0, 4);

  const trackedCols = Array.from(new Set([
    ...(dedupeCol && dedupeCol !== '__ROW__' && columns.includes(dedupeCol) ? [dedupeCol] : []),
    ...idCandidates
  ]));

  const sets = trackedCols.map(() => new Set());
  const blanks = trackedCols.map(() => 0);
  const dupes = trackedCols.map(() => 0);

  for (let i = 0; i < rowCount; i++) {
    const r = rows[i];
    for (let j = 0; j < trackedCols.length; j++) {
      const val = String(r[trackedCols[j]] ?? '').trim();
      if (!val) {
        blanks[j] += 1;
      } else {
        const key = val.toLowerCase();
        if (sets[j].has(key)) dupes[j] += 1;
        else sets[j].add(key);
      }
    }
  }

  const idDiagnostics = trackedCols.map((col, j) => ({
    col,
    uniqueCount: sets[j].size,
    duplicateCount: dupes[j],
    blankCount: blanks[j]
  }));

  const dedupeEntry = idDiagnostics.find((d) => d.col === dedupeCol);
  return {
    rowCount,
    colCount,
    dedupeDuplicates: dedupeEntry ? dedupeEntry.duplicateCount : 0,
    idDiagnostics
  };
};

// ---------------------------------------------------------------------------
// 6. SMART ENROLMENT & CAPACITY PACK BUILDER
// ---------------------------------------------------------------------------

/**
 * Auto-detects admission/enrolment schema columns (exact Kannur University 137-col headers
 * plus fuzzy fallbacks for other universities / spreadsheets).
 */
export const autoDetectEnrolmentSchema = (columns = []) => {
  const programCol = findMatchingColumn(columns, ['Program', 'Programme', 'Program Name', 'Programme Name', /program(?:me)?$/i, /program/i]);
  const programCodeCol = findMatchingColumn(columns, ['Program Code', 'Programme Code', /program.*code/i]);
  const levelCol = findMatchingColumn(columns, ['Program Level', 'Programme Level', 'Level', /level/i]);
  const facultyCol = findMatchingColumn(columns, ['School/Faculty', 'Faculty', 'School', 'Department', /faculty|school|department/i]);
  const instituteCol = findMatchingColumn(columns, ['Institute Name', 'College Name', 'Institute', 'College', /institute|college/i]);
  const genderCol = findMatchingColumn(columns, ['Gender', 'Sex', /gender|sex/i]);
  const coursePartCol = findMatchingColumn(columns, ['Course Part Name', 'Year of Study', 'Part', /course\s*part/i]);
  const termCol = findMatchingColumn(columns, ['Program Part Term', 'Term Name', /part\s*term|semester/i]);
  const categoryCol = findMatchingColumn(columns, ['Admitted Under Category', 'Social Category', 'Category', /admitted.*category|social.*category/i]);
  const disabilityCol = findMatchingColumn(columns, ['Physical Disability', 'Disability Status', 'Disability', /\bpwd\b/i, /disab/i]);
  const disabilityPctCol = findMatchingColumn(columns, ['Physical Disability Percentage', /disab.*(?:pct|percent|%)/i]);
  const stateCol = findMatchingColumn(columns, ['State', 'Permanent State', 'Correspondence State', /\bstate\b/i]);
  const countryCol = findMatchingColumn(columns, ['Country', 'Permanent Country', 'Correspondence Country', /\bcountry\b/i]);
  const permStateCol = findMatchingColumn(columns, ['Permanent State', /permanent.*state/i]);
  const permCountryCol = findMatchingColumn(columns, ['Permanent Country', /permanent.*country/i]);
  const appNoCol = findMatchingColumn(columns, ['Admission/Application Form NO', 'Application Form NO', 'Application No', 'Form NO', /application.*no|form.*no/i]);
  const prnCol = findMatchingColumn(columns, ['PRN Number', 'PRN', /\bprn\b/i]);

  return {
    programCol,
    programCodeCol,
    levelCol,
    facultyCol,
    instituteCol,
    genderCol,
    coursePartCol,
    termCol,
    categoryCol,
    disabilityCol,
    disabilityPctCol,
    stateCol,
    countryCol,
    permStateCol,
    permCountryCol,
    appNoCol,
    prnCol,
    looksLikeEnrolmentData: Boolean(programCol && genderCol)
  };
};

/**
 * Builds a complete 4-section generic multi-table Report Pack config tailored to the
 * uploaded admission/enrolment dataset (uses standard derivedFields, filters, pivot,
 * lookupJoin, and conditionalRules so every section stays 100% editable).
 */
export const buildEnrolmentPackConfig = (columns = [], baseConfig = {}) => {
  const s = autoDetectEnrolmentSchema(columns);
  const prog = s.programCol || columns[0] || 'Program';
  const progCode = s.programCodeCol && s.programCodeCol !== prog ? s.programCodeCol : '';
  const gender = s.genderCol || 'Gender';
  const category = s.categoryCol || 'Category';
  const rowDimsBase = progCode ? [prog, progCode] : [prog];

  const derivedFields = [
    buildDerivedFieldFromRecipe('year_of_study', columns),
    buildDerivedFieldFromRecipe('disability_status', columns),
    buildDerivedFieldFromRecipe('domicile', columns, { homeState: 'Kerala', homeCountry: 'India' })
  ];

  const statusCondRules = [
    { id: uid('cr'), colId: 'Capacity Status', op: 'contains', val: 'Over-Subscribed', preset: 'red', enabled: true },
    { id: uid('cr'), colId: 'Capacity Status', op: 'contains', val: 'Full', preset: 'green', enabled: true },
    { id: uid('cr'), colId: 'Capacity Status', op: 'contains', val: 'Under-Enrolled', preset: 'amber', enabled: true }
  ];

  const makeLookup = (keyMappings) => ({
    enabled: true,
    tableName: 'Approved Intake Master',
    joinStage: 'after_pivot',
    keyMappings,
    bringCols: [{ id: uid('bc'), lookupCol: 'Approved Intake', label: 'Approved Intake', agg: 'sum' }],
    varianceMetrics: [
      { id: uid('vm'), label: 'Occupancy %', kind: 'ratio_pct', actualCol: 'Total', targetCol: 'Approved Intake' },
      { id: uid('vm'), label: 'Vacancy / Surplus', kind: 'diff_target_minus_actual', actualCol: 'Total', targetCol: 'Approved Intake' },
      { id: uid('vm'), label: 'Capacity Status', kind: 'status_band', actualCol: 'Total', targetCol: 'Approved Intake' }
    ],
    inlineRows: [],
    inlineColumns: [],
    saveInlineInTemplate: false
  });

  const sections = [
    {
      id: 'sec_enrolment_intake',
      name: '1. Enrolment vs Intake',
      subtitle: 'Programme-wise total enrolment against approved / sanctioned seats',
      sheetName: '1_Enrolment_vs_Intake',
      enabled: true,
      autoSyncColumns: true,
      filters: [],
      filterMode: 'AND',
      pivot: {
        enabled: true,
        mode: 'crosstab',
        groupCol: prog,
        rowCols: rowDimsBase,
        colPivotFields: [{ id: uid('cp'), col: gender, prefix: '', maxCategories: 8, includeOthers: true, sortBy: 'alpha' }],
        nestedColPivot: false,
        valueAgg: 'count',
        valueCol: '',
        includeRowTotal: true,
        includeRowPct: true,
        maxCategories: 8,
        includeOthers: true,
        metrics: []
      },
      lookupJoin: makeLookup([{ id: uid('km'), sourceCol: prog, lookupCol: prog }]),
      sortBy: [{ id: uid('srt'), col: 'Total', dir: 'desc' }],
      groupBy: 'none',
      tableColumns: [],
      conditionalRules: statusCondRules
    },
    {
      id: 'sec_year_gender',
      name: '2. Year × Gender Intake',
      subtitle: 'Gender-wise enrolment within each year of study per programme',
      sheetName: '2_Year_Gender_Intake',
      enabled: true,
      autoSyncColumns: true,
      filters: [],
      filterMode: 'AND',
      pivot: {
        enabled: true,
        mode: 'crosstab',
        groupCol: prog,
        rowCols: [prog, 'Year of Study'],
        colPivotFields: [{ id: uid('cp'), col: gender, prefix: '', maxCategories: 8, includeOthers: true, sortBy: 'alpha' }],
        nestedColPivot: false,
        valueAgg: 'count',
        valueCol: '',
        includeRowTotal: true,
        includeRowPct: false,
        maxCategories: 8,
        includeOthers: true,
        metrics: []
      },
      lookupJoin: makeLookup([
        { id: uid('km'), sourceCol: prog, lookupCol: prog },
        { id: uid('km'), sourceCol: 'Year of Study', lookupCol: 'Year of Study' }
      ]),
      sortBy: [
        { id: uid('srt'), col: prog, dir: 'asc' },
        { id: uid('srt'), col: 'Year of Study', dir: 'asc' }
      ],
      groupBy: 'none',
      tableColumns: [],
      conditionalRules: statusCondRules
    },
    {
      id: 'sec_first_year',
      name: '3. First-Year Admissions',
      subtitle: 'Number of first-year students admitted in each programme',
      sheetName: '3_First_Year_Admissions',
      enabled: true,
      autoSyncColumns: true,
      filters: [{ id: uid('flt'), col: 'Year of Study', op: 'equals', val: 'Year I', val2: '', enabled: true }],
      filterMode: 'AND',
      pivot: {
        enabled: true,
        mode: 'crosstab',
        groupCol: prog,
        rowCols: rowDimsBase,
        colPivotFields: [{ id: uid('cp'), col: gender, prefix: '', maxCategories: 8, includeOthers: true, sortBy: 'alpha' }],
        nestedColPivot: false,
        valueAgg: 'count',
        valueCol: '',
        includeRowTotal: true,
        includeRowPct: true,
        maxCategories: 8,
        includeOthers: true,
        metrics: []
      },
      lookupJoin: makeLookup([{ id: uid('km'), sourceCol: prog, lookupCol: prog }]),
      sortBy: [{ id: uid('srt'), col: 'Total', dir: 'desc' }],
      groupBy: 'none',
      tableColumns: [],
      conditionalRules: statusCondRules
    },
    {
      id: 'sec_disaggregation',
      name: '4. Category, PwD & Domicile',
      subtitle: 'Social category, disability status, and domicile breakdown per programme',
      sheetName: '4_Disaggregation',
      enabled: true,
      autoSyncColumns: true,
      filters: [],
      filterMode: 'AND',
      pivot: {
        enabled: true,
        mode: 'crosstab',
        groupCol: prog,
        rowCols: [prog],
        colPivotFields: [
          { id: uid('cp'), col: category, prefix: 'Category', maxCategories: 10, includeOthers: true, sortBy: 'count_desc' },
          { id: uid('cp'), col: 'Disability Status', prefix: 'PwD', maxCategories: 4, includeOthers: false, sortBy: 'alpha' },
          { id: uid('cp'), col: 'Domicile', prefix: 'Domicile', maxCategories: 5, includeOthers: true, sortBy: 'alpha' }
        ],
        nestedColPivot: false,
        valueAgg: 'count',
        valueCol: '',
        includeRowTotal: true,
        includeRowPct: false,
        maxCategories: 10,
        includeOthers: true,
        metrics: []
      },
      lookupJoin: { enabled: false, keyMappings: [], bringCols: [], varianceMetrics: [], inlineRows: [] },
      sortBy: [{ id: uid('srt'), col: 'Total', dir: 'desc' }],
      groupBy: 'none',
      tableColumns: [],
      conditionalRules: []
    }
  ];

  return {
    ...baseConfig,
    orientation: 'landscape',
    kpiCards: { show: true, items: [] },
    dedupeBy: s.appNoCol || s.prnCol || '',
    derivedFields,
    sections,
    headersList: [
      { id: 'h1', text: 'Programme-wise Enrolment, Intake Capacity & Disaggregation Report', size: 14, bold: true, italic: false, align: 'center', color: '#0f172a', font: 'helvetica' },
      { id: 'h2', text: '{{group}} • {{count}} Rows • Generated on {{date}}', size: 9.5, bold: false, italic: false, align: 'center', color: '#475569', font: 'helvetica' }
    ]
  };
};

// ---------------------------------------------------------------------------
// 7. MULTI-SECTION PACK PIPELINE RUNNER
// ---------------------------------------------------------------------------

/**
 * Runs derived fields ONCE across the raw dataset, then executes each enabled section
 * through the caller-supplied `applyStudioPipelineFn` with `skipDerivedFields: true`.
 */
export const runReportPackPipeline = (rawRows = [], rawColumns = [], config = {}, runtimeCtx = {}, applyStudioPipelineFn, createColumnsFn = null) => {
  const sections = (Array.isArray(config.sections) ? config.sections : []).filter((s) => s && s.enabled !== false);
  if (sections.length === 0) return [];

  // Compute derived fields ONCE for the entire pack (huge speedup on 41k+ rows)
  const { rows: derivedRows, columns: derivedCols } = applyDerivedFields(rawRows, rawColumns, config.derivedFields || []);

  return sections.map((section) => {
    const mergedLookup = section.lookupJoin
      ? {
          ...(config.lookupJoin || {}),
          ...section.lookupJoin,
          inlineRows: (section.lookupJoin.inlineRows && section.lookupJoin.inlineRows.length > 0)
            ? section.lookupJoin.inlineRows
            : (config.lookupJoin?.inlineRows || [])
        }
      : { enabled: false, keyMappings: [], bringCols: [], varianceMetrics: [], inlineRows: [] };

    const effectiveConfig = {
      ...config,
      sections: [], // prevent recursion
      derivedFields: [],
      filters: section.filters || [],
      filterMode: section.filterMode || 'AND',
      pivot: section.pivot || { enabled: false },
      lookupJoin: mergedLookup,
      sortBy: section.sortBy || [],
      groupBy: section.groupBy || 'none',
      conditionalRules: Array.isArray(section.conditionalRules) && section.conditionalRules.length > 0
        ? section.conditionalRules
        : (config.conditionalRules || []),
      headersList: [
        config.headersList?.[0] || { id: 'h1', text: section.name || 'Report Section', size: 14, bold: true, align: 'center', color: '#0f172a' },
        {
          id: 'h_sec_sub',
          text: `${section.name || 'Section'}${section.subtitle ? ` — ${section.subtitle}` : ''} • {{count}} Rows • {{date}}`,
          size: 9.5,
          bold: false,
          italic: false,
          align: 'center',
          color: '#475569'
        }
      ]
    };

    const processedData = applyStudioPipelineFn(derivedRows, derivedCols, effectiveConfig, {
      ...runtimeCtx,
      skipDerivedFields: true
    });

    let sectionCols = Array.isArray(section.tableColumns) ? section.tableColumns : [];
    const shouldAutoSync = sectionCols.length === 0 || section.autoSyncColumns !== false;
    if (shouldAutoSync && typeof createColumnsFn === 'function') {
      const generated = createColumnsFn(
        processedData.effectiveColumns,
        processedData.flatRows,
        processedData.columnHints || {},
        { maxInitialVisible: Infinity }
      );
      sectionCols = generated.tableColumns;
    }

    effectiveConfig.tableColumns = sectionCols;

    return {
      section,
      effectiveConfig,
      processedData
    };
  });
};
