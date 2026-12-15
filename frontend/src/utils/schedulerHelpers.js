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

  const strictValidMainGroups = ['AEC', 'MDC', 'SEC', 'VAC', 'DSC', 'DSE'];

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

      // Strict Two-Tier Regex Sorter Pass (case-insensitive, supports separators like DSC-ENG)
      const upperCode = code.toUpperCase();
      strictValidMainGroups.forEach(stemKey => {
        if (upperCode.includes(stemKey)) {
          if (!newHierarchicalMap.has(stemKey)) {
            newHierarchicalMap.set(stemKey, new Set());
          }
          // Isolate standard departmental prefix (e.g., MDCENG -> ENG, DSC-ENG -> ENG)
          const alphaSubMatch = upperCode.match(new RegExp(`${stemKey}[-_\\s]*([A-Z]+)`));
          if (alphaSubMatch && alphaSubMatch[1]) {
            newHierarchicalMap.get(stemKey).add(alphaSubMatch[1].toUpperCase());
          }
        }
      });
    }
  }

  // Fallback prefix grouping when paper codes don't use standard FYUGP category stems
  if (newHierarchicalMap.size === 0 && uniquePapers.size > 0) {
    for (const code of uniquePapers.keys()) {
      const prefixMatch = String(code).toUpperCase().match(/^([A-Z]{2,5})[-_\s]*([A-Z]*)/);
      if (prefixMatch && prefixMatch[1]) {
        const mainPrefix = prefixMatch[1];
        if (!newHierarchicalMap.has(mainPrefix)) {
          newHierarchicalMap.set(mainPrefix, new Set());
        }
        if (prefixMatch[2]) {
          newHierarchicalMap.get(mainPrefix).add(prefixMatch[2]);
        }
      }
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
  if (!paperCode || !rule?.mainGroup || !Array.isArray(rule.subGroups) || rule.subGroups.length === 0) {
    return false;
  }
  const upperCode = String(paperCode).toUpperCase();
  const upperMain = String(rule.mainGroup).toUpperCase();
  const mainIdx = upperCode.indexOf(upperMain);
  if (mainIdx === -1) return false;
  if (rule.subGroups.includes('ALL')) return true;
  const textAfterMain = upperCode.substring(mainIdx + upperMain.length).replace(/^[-_\s]+/, '');
  const tokenMatch = textAfterMain.match(/^([A-Z]+)/);
  const subToken = tokenMatch ? tokenMatch[1] : textAfterMain;
  return rule.subGroups.some(sub => subToken === String(sub).toUpperCase());
};

/**
 * Checks whether two paper codes share any enrolled student/group.
 */
const hasPaperConflict = (code, candidateList, enrollmentMap) => {
  const codeStudents = enrollmentMap.get(code);
  if (!codeStudents) return false;
  for (const existingCode of candidateList) {
    const existingStudents = enrollmentMap.get(existingCode);
    if (!existingStudents) continue;
    const [smaller, larger] = codeStudents.size <= existingStudents.size
      ? [codeStudents, existingStudents]
      : [existingStudents, codeStudents];
    for (const entity of smaller) {
      if (larger.has(entity)) return true;
    }
  }
  return false;
};

/**
 * Counts pairs of papers within a slot that share at least one enrolled student/group.
 */
export const countSlotConflicts = (slotPapers, enrollmentMap) => {
  if (!Array.isArray(slotPapers) || slotPapers.length < 2 || !enrollmentMap) return 0;
  let conflicts = 0;
  for (let i = 0; i < slotPapers.length; i++) {
    const setA = enrollmentMap.get(slotPapers[i]);
    if (!setA) continue;
    for (let j = i + 1; j < slotPapers.length; j++) {
      const setB = enrollmentMap.get(slotPapers[j]);
      if (!setB) continue;
      const [smaller, larger] = setA.size <= setB.size ? [setA, setB] : [setB, setA];
      for (const entity of smaller) {
        if (larger.has(entity)) {
          conflicts++;
          break;
        }
      }
    }
  }
  return conflicts;
};

/**
 * Generates conflict-free examination slots from consolidated enrollment maps and rules.
 */
export const scheduleTimetableSlots = ({ uniquePapers, enrollmentMap, rules }) => {
  const remainingSet = new Set(uniquePapers.keys());
  const structuredSlots = [];

  // PASS 1: UNIVERSAL CONSOLIDATED GROUPS
  rules.filter(r => r.type === 'universal-group').forEach(rule => {
    if (!rule.mainGroup) return;
    const matches = Array.from(remainingSet).filter(code => matchesTwoTierRule(code, rule));
    if (matches.length > 0) {
      structuredSlots.push(matches);
      matches.forEach(c => remainingSet.delete(c));
    }
  });

  // PASS 2: ELECTIVE PARALLEL POOLS
  rules.filter(r => r.type === 'pool').forEach(rule => {
    if (!rule.mainGroup) return;
    let poolCandidates = Array.from(remainingSet).filter(code => matchesTwoTierRule(code, rule));
    while (poolCandidates.length > 0) {
      const conflictVerifiedPool = [];
      const nextCandidates = [];
      poolCandidates.forEach(code => {
        if (!hasPaperConflict(code, conflictVerifiedPool, enrollmentMap)) {
          conflictVerifiedPool.push(code);
          remainingSet.delete(code);
        } else {
          nextCandidates.push(code);
        }
      });
      if (conflictVerifiedPool.length > 0) {
        structuredSlots.push(conflictVerifiedPool);
      } else {
        break;
      }
      poolCandidates = nextCandidates;
    }
  });

  // PASS 3: CORE MAJOR DOMAIN PAPERS
  const remainingPapers = Array.from(remainingSet).sort(
    (a, b) => (enrollmentMap.get(b)?.size || 0) - (enrollmentMap.get(a)?.size || 0)
  );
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
