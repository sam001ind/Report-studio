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

    // Strip invisible characters and trailing formatting artifacts/dots
    code = code.replace(/[\u200B\uFEFF]/g, '').replace(/[.,\s_-]+$/, '');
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
 * Returns up to `limit` sample conflicting paper pairs and their shared student/group ID.
 */
export const findSampleRuleConflicts = (papers, enrollmentMap, limit = 3) => {
  const samples = [];
  if (!Array.isArray(papers) || papers.length < 2 || !enrollmentMap) return samples;
  for (let i = 0; i < papers.length && samples.length < limit; i++) {
    const setA = enrollmentMap.get(papers[i]);
    if (!setA) continue;
    for (let j = i + 1; j < papers.length && samples.length < limit; j++) {
      const setB = enrollmentMap.get(papers[j]);
      if (!setB) continue;
      const [smaller, larger] = setA.size <= setB.size ? [setA, setB] : [setB, setA];
      for (const entity of smaller) {
        if (larger.has(entity)) {
          samples.push({ a: papers[i], b: papers[j], entity });
          break;
        }
      }
    }
  }
  return samples;
};

/**
 * Builds paper-to-paper conflict adjacency map and collects sample shared entities.
 */
export const buildConflictAdjacency = (papers, enrollmentMap, maxSampleConflicts = 5) => {
  const adj = new Map();
  papers.forEach(p => adj.set(p, new Set()));
  const sampleConflicts = [];
  let conflictPairs = 0;

  for (let i = 0; i < papers.length; i++) {
    const pA = papers[i];
    const setA = enrollmentMap?.get(pA);
    if (!setA || setA.size === 0) continue;

    for (let j = i + 1; j < papers.length; j++) {
      const pB = papers[j];
      const setB = enrollmentMap?.get(pB);
      if (!setB || setB.size === 0) continue;

      const [smaller, larger] = setA.size <= setB.size ? [setA, setB] : [setB, setA];
      for (const entity of smaller) {
        if (larger.has(entity)) {
          adj.get(pA).add(pB);
          adj.get(pB).add(pA);
          conflictPairs++;
          if (sampleConflicts.length < maxSampleConflicts) {
            sampleConflicts.push({ a: pA, b: pB, entity });
          }
          break;
        }
      }
    }
  }

  return { adj, conflictPairs, sampleConflicts };
};

/**
 * Exact BFS 2-coloring (bipartite check). Returns 2 buckets if feasible, or { blockingCycle } if not.
 */
const tryTwoColoring = (papers, adj) => {
  const color = new Map(); // paper -> 0 | 1
  const parent = new Map();

  for (const start of papers) {
    if (color.has(start)) continue;
    color.set(start, 0);
    parent.set(start, null);
    const queue = [start];

    for (let qIdx = 0; qIdx < queue.length; qIdx++) {
      const u = queue[qIdx];
      const uColor = color.get(u);
      for (const v of adj.get(u) || []) {
        if (!color.has(v)) {
          color.set(v, 1 - uColor);
          parent.set(v, u);
          queue.push(v);
        } else if (color.get(v) === uColor) {
          // Extract odd cycle between u and v via LCA in BFS tree
          const ancestorsU = [];
          let cur = u;
          while (cur !== null) {
            ancestorsU.push(cur);
            cur = parent.get(cur) ?? null;
          }
          const ancSetU = new Set(ancestorsU);
          const pathV = [];
          cur = v;
          while (cur !== null && !ancSetU.has(cur)) {
            pathV.push(cur);
            cur = parent.get(cur) ?? null;
          }
          const lca = cur;
          const pathU = [];
          for (const node of ancestorsU) {
            pathU.push(node);
            if (node === lca) break;
          }
          const cycle = [...pathU.reverse(), ...pathV];
          return { feasible: false, blockingCycle: cycle };
        }
      }
    }
  }

  const day1 = [];
  const day2 = [];
  for (const p of papers) {
    if (color.get(p) === 0) day1.push(p);
    else day2.push(p);
  }
  const buckets = [day1, day2].filter(b => b.length > 0);
  return { feasible: true, buckets };
};

/**
 * DSATUR graph coloring: assigns conflict-free slots minimizing total days.
 */
const colorGraphDsatur = (papers, adj) => {
  if (papers.length === 0) return [];
  const colors = new Map();
  const neighborColors = new Map(papers.map(p => [p, new Set()]));
  const uncolored = new Set(papers);

  while (uncolored.size > 0) {
    // Pick uncolored vertex with highest saturation degree (tie-break by total degree)
    let best = null;
    let bestSat = -1;
    let bestDeg = -1;
    for (const p of uncolored) {
      const sat = neighborColors.get(p).size;
      const deg = (adj.get(p) || new Set()).size;
      if (sat > bestSat || (sat === bestSat && deg > bestDeg)) {
        best = p;
        bestSat = sat;
        bestDeg = deg;
      }
    }

    const used = neighborColors.get(best);
    let c = 0;
    while (used.has(c)) c++;
    colors.set(best, c);
    uncolored.delete(best);

    for (const nb of adj.get(best) || []) {
      if (uncolored.has(nb)) {
        neighborColors.get(nb).add(c);
      }
    }
  }

  const maxColor = Math.max(...colors.values());
  const buckets = Array.from({ length: maxColor + 1 }, () => []);
  for (const p of papers) {
    buckets[colors.get(p)].push(p);
  }
  return buckets;
};

/**
 * Bounded exact K-coloring check when targetDays >= 3 and DSATUR exceeds targetDays.
 */
const tryExactKColoring = (papers, adj, k, maxSteps = 30000) => {
  if (k <= 0) return { feasible: false };
  const ordered = [...papers].sort((a, b) => (adj.get(b)?.size || 0) - (adj.get(a)?.size || 0));
  const color = new Map();
  let steps = 0;

  const backtrack = (idx, usedColors) => {
    if (++steps > maxSteps) return false;
    if (idx === ordered.length) return true;
    const node = ordered[idx];
    const neighbors = adj.get(node) || new Set();
    const limit = Math.min(k, usedColors + 1);
    for (let c = 0; c < limit; c++) {
      let ok = true;
      for (const nb of neighbors) {
        if (color.get(nb) === c) {
          ok = false;
          break;
        }
      }
      if (ok) {
        color.set(node, c);
        if (backtrack(idx + 1, Math.max(usedColors, c + 1))) return true;
        color.delete(node);
      }
    }
    return false;
  };

  if (!backtrack(0, 0)) return { feasible: false };
  const buckets = Array.from({ length: k }, () => []);
  for (const p of papers) {
    buckets[color.get(p)].push(p);
  }
  return { feasible: true, buckets: buckets.filter(b => b.length > 0) };
};

/**
 * Checks whether a subset of papers can be conducted in `targetDays` conflict-free days.
 * Exact for 1 day (0 conflicts) and 2 days (BFS bipartite check), plus DSATUR / exact K-coloring for 3+.
 */
export const checkGroupDayFeasibility = (papers, enrollmentMap, targetDays = 2) => {
  const safeTarget = Math.max(1, Math.floor(Number(targetDays) || 2));
  if (!Array.isArray(papers) || papers.length === 0) {
    return {
      paperCount: 0,
      conflictPairs: 0,
      minDays: 0,
      targetDays: safeTarget,
      canFitTarget: true,
      dayBuckets: [],
      blockingCycle: null,
      sampleConflicts: []
    };
  }

  const { adj, conflictPairs, sampleConflicts } = buildConflictAdjacency(papers, enrollmentMap);

  if (conflictPairs === 0) {
    return {
      paperCount: papers.length,
      conflictPairs: 0,
      minDays: 1,
      targetDays: safeTarget,
      canFitTarget: true,
      dayBuckets: [[...papers]],
      blockingCycle: null,
      sampleConflicts
    };
  }

  const twoColorRes = tryTwoColoring(papers, adj);
  if (twoColorRes.feasible) {
    return {
      paperCount: papers.length,
      conflictPairs,
      minDays: twoColorRes.buckets.length,
      targetDays: safeTarget,
      canFitTarget: twoColorRes.buckets.length <= safeTarget,
      dayBuckets: twoColorRes.buckets,
      blockingCycle: null,
      sampleConflicts
    };
  }

  // Not 2-colorable -> requires >= 3 days
  let bestBuckets = colorGraphDsatur(papers, adj);
  if (safeTarget >= 3 && bestBuckets.length > safeTarget) {
    const exactRes = tryExactKColoring(papers, adj, safeTarget);
    if (exactRes.feasible) {
      bestBuckets = exactRes.buckets;
    }
  }

  return {
    paperCount: papers.length,
    conflictPairs,
    minDays: bestBuckets.length,
    targetDays: safeTarget,
    canFitTarget: bestBuckets.length <= safeTarget,
    dayBuckets: bestBuckets,
    blockingCycle: twoColorRes.blockingCycle || null,
    sampleConflicts
  };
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

  // PASS 2: ELECTIVE PARALLEL POOLS (Optimal 2-coloring / DSATUR graph coloring)
  rules.filter(r => r.type === 'pool').forEach(rule => {
    if (!rule.mainGroup) return;
    const poolCandidates = Array.from(remainingSet).filter(code => matchesTwoTierRule(code, rule));
    if (poolCandidates.length > 0) {
      const feasibility = checkGroupDayFeasibility(poolCandidates, enrollmentMap, 2);
      feasibility.dayBuckets.forEach(bucket => {
        if (bucket.length > 0) {
          structuredSlots.push(bucket);
          bucket.forEach(c => remainingSet.delete(c));
        }
      });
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

/**
 * Formats an HTML date input string (YYYY-MM-DD) safely as DD/MM/YYYY without timezone shifts.
 */
const formatSlotDateDisplay = (isoDate) => {
  if (!isoDate) return '';
  const match = String(isoDate).trim().match(/^(\d{4})-(\d{2})-(\d{2})$/);
  return match ? `${match[3]}/${match[2]}/${match[1]}` : String(isoDate).trim();
};

/**
 * Builds structured Excel export sheets (`scheduleRows` and `summaryRows`) from generated slots.
 */
export const buildSchedulerExportData = ({
  finalSlots,
  slotDetails = [],
  slotDates = {},
  paperMap,
  enrollmentMap,
  creatorMode = 'course'
}) => {
  const entityCol = creatorMode === 'group' ? 'Enrolled Groups' : 'Enrolled Students';
  const scheduleRows = [];
  const summaryRows = [];

  (finalSlots || []).forEach((slotPapers, idx) => {
    const slotTitle = `Day ${idx + 1} Slot`;
    const dateStr = formatSlotDateDisplay(slotDates[idx] || '');
    const details = slotDetails[idx] || { slotLabel: 'Auto-Scheduled Core', clashCount: 0 };
    let totalEntities = 0;

    slotPapers.forEach(code => {
      const count = enrollmentMap?.get(code)?.size || 0;
      totalEntities += count;
      scheduleRows.push({
        Slot: slotTitle,
        'Exam Date': dateStr,
        'Rule / Category': details.slotLabel,
        PaperCode: code,
        PaperName: paperMap?.get(code) || `Course Code ${code}`,
        [entityCol]: count,
        'Slot Clash Pairs': details.clashCount
      });
    });

    summaryRows.push({
      Slot: slotTitle,
      'Exam Date': dateStr,
      'Rule / Category': details.slotLabel,
      'Paper Count': slotPapers.length,
      [`Total ${entityCol}`]: totalEntities,
      'Clash Pairs': details.clashCount,
      'Paper Codes': slotPapers.join(', ')
    });
  });

  return { scheduleRows, summaryRows };
};
