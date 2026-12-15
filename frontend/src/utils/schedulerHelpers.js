/**
 * Pure helper utilities for Timetable Scheduler dataset consolidation and slot generation.
 */

export const findRowKey = (row, possibleNames) => {
  if (!row) return null;
  const keys = Object.keys(row);
  for (const name of possibleNames) {
    const target = String(name || '').toLowerCase();
    const found = keys.find(k => String(k || '').toLowerCase() === target);
    if (found) return found;
  }
  for (const name of possibleNames) {
    const target = String(name || '').toLowerCase();
    const found = keys.find(k => String(k || '').toLowerCase().includes(target));
    if (found) return found;
  }
  return null;
};

/**
 * Consolidates raw rows from one or more uploaded ZIP / spreadsheet packages,
 * deduplicating (entity, paperCode) pairs and building enrollment & hierarchy maps.
 */
export const consolidateSchedulerRows = (rawData, creatorMode = 'course') => {
  const filteringMap = new Set();
  const consolidated = [];
  const uniquePrns = new Set();
  const uniqueGroups = new Set();
  const uniquePapers = new Map();
  const newHierarchicalMap = new Map();
  const enrollmentMap = new Map();

  const strictValidMainGroups = ['AEC', 'MDC', 'SEC', 'VAC', 'DSC'];

  for (let i = 0; i < rawData.length; i++) {
    const r = rawData[i];

    let entity;
    if (creatorMode === 'group') {
      const groupKey = findRowKey(r, ['group', 'division', 'class', 'batch', 'section']);
      entity = groupKey ? String(r[groupKey] ?? '').trim() : '';
    } else {
      const prnKey = findRowKey(r, ['prn', 'prn number', 'prnno', 'prn no']);
      entity = prnKey ? String(r[prnKey] ?? '').trim() : (r['PRN'] ? String(r['PRN']).trim() : '');
    }

    const paperCodeKey = findRowKey(r, ['papercode', 'paper code', 'coursecode', 'course code']);
    const paperNameKey = findRowKey(r, ['papername', 'paper name', 'coursename', 'course name']);
    let code = paperCodeKey ? String(r[paperCodeKey] ?? '').trim() : (r['PaperCode'] ? String(r['PaperCode']).trim() : '');
    const rawName = paperNameKey ? String(r[paperNameKey] ?? '').trim() : (r['PaperName'] ? String(r['PaperName']).trim() : '');
    const name = rawName || `Course Code ${code}`;

    if (!entity || !code) continue;

    // Strip trailing formatting artifacts/dots
    code = code.replace(/[.,\s_-]+$/, '');
    if (!code) continue;

    const trackingKey = `${entity}_${code}`;
    if (!filteringMap.has(trackingKey)) {
      filteringMap.add(trackingKey);

      if (creatorMode === 'group') {
        uniqueGroups.add(entity);
      } else {
        uniquePrns.add(entity);
      }

      uniquePapers.set(code, name);
      consolidated.push({ prn: entity, code, name, raw: r });

      if (!enrollmentMap.has(code)) enrollmentMap.set(code, new Set());
      enrollmentMap.get(code).add(entity);

      // Strict Two-Tier Regex Sorter Pass
      strictValidMainGroups.forEach(stemKey => {
        if (code.includes(stemKey)) {
          if (!newHierarchicalMap.has(stemKey)) {
            newHierarchicalMap.set(stemKey, new Set());
          }
          // Isolate standard departmental prefix (e.g., MDCENG -> ENG)
          const alphaSubMatch = code.match(new RegExp(`${stemKey}([A-Z]+)`, 'i'));
          if (alphaSubMatch && alphaSubMatch[1]) {
            newHierarchicalMap.get(stemKey).add(alphaSubMatch[1].toUpperCase());
          } else if (alphaSubMatch && alphaSubMatch[0]) {
            newHierarchicalMap.get(stemKey).add(alphaSubMatch[0]);
          }
        }
      });
    }
  }

  const activeEntities = creatorMode === 'group' ? uniqueGroups : uniquePrns;

  return {
    masterDataset: consolidated,
    uniquePrns: activeEntities,
    uniquePapers,
    hierarchicalMap: newHierarchicalMap,
    enrollmentMap,
    stats: {
      rawRows: consolidated.length,
      students: activeEntities.size,
      papers: uniquePapers.size
    }
  };
};

export const matchesTwoTierRule = (paperCode, rule) => {
  const mainIdx = paperCode.indexOf(rule.mainGroup);
  if (mainIdx === -1) return false;
  if (rule.subGroups.includes('ALL')) return true;
  const textAfterMain = paperCode.substring(mainIdx + rule.mainGroup.length);
  return rule.subGroups.some(sub => textAfterMain.startsWith(sub));
};

/**
 * Checks whether two paper codes share any enrolled student/group.
 */
const hasPaperConflict = (code, candidateList, enrollmentMap) => {
  const codeStudents = enrollmentMap.get(code);
  for (const existingCode of candidateList) {
    const existingStudents = enrollmentMap.get(existingCode);
    for (const entity of codeStudents) {
      if (existingStudents.has(entity)) return true;
    }
  }
  return false;
};

/**
 * Generates conflict-free examination slots from consolidated enrollment maps and rules.
 */
export const scheduleTimetableSlots = ({ uniquePapers, enrollmentMap, rules }) => {
  let remainingPapers = Array.from(uniquePapers.keys());
  const structuredSlots = [];

  // PASS 1: UNIVERSAL CONSOLIDATED GROUPS
  rules.filter(r => r.type === 'universal-group').forEach(rule => {
    if (!rule.mainGroup) return;
    const matches = remainingPapers.filter(code => matchesTwoTierRule(code, rule));
    if (matches.length > 0) {
      structuredSlots.push(matches);
      remainingPapers = remainingPapers.filter(c => !matches.includes(c));
    }
  });

  // PASS 2: ELECTIVE PARALLEL POOLS
  rules.filter(r => r.type === 'pool').forEach(rule => {
    if (!rule.mainGroup) return;
    const matches = remainingPapers.filter(code => matchesTwoTierRule(code, rule));
    if (matches.length > 0) {
      const conflictVerifiedPool = [];
      matches.forEach(code => {
        if (!hasPaperConflict(code, conflictVerifiedPool, enrollmentMap)) {
          conflictVerifiedPool.push(code);
          remainingPapers = remainingPapers.filter(c => c !== code);
        }
      });
      if (conflictVerifiedPool.length > 0) structuredSlots.push(conflictVerifiedPool);
    }
  });

  // PASS 3: CORE MAJOR DOMAIN PAPERS
  remainingPapers.sort((a, b) => enrollmentMap.get(b).size - enrollmentMap.get(a).size);
  remainingPapers.forEach(code => {
    let placed = false;
    for (let i = 0; i < structuredSlots.length; i++) {
      const targetSlot = structuredSlots[i];
      // Do not merge into strict rule slots
      if (targetSlot.some(c => rules.some(rule => rule.mainGroup && matchesTwoTierRule(c, rule)))) continue;

      if (!hasPaperConflict(code, targetSlot, enrollmentMap)) {
        targetSlot.push(code);
        placed = true;
        break;
      }
    }
    if (!placed) structuredSlots.push([code]);
  });

  return structuredSlots;
};
