import type {
  AlignedLinePair,
  AlignmentResult,
  BudgetDigestInput,
  BudgetLine,
  BudgetVersion,
  LineKind,
} from "../types.js";

const SINGLE_TOKEN_ABBREVS: Record<string, string> = {
  sw: "software",
  infra: "infrastructure",
  mktg: "marketing",
  eng: "engineering",
  prof: "professional",
  svcs: "services",
};

const STOP_WORDS = new Set([
  "and",
  "the",
  "of",
  "for",
  "to",
  "in",
  "on",
  "at",
  "by",
  "a",
  "an",
  "with",
]);

const GENERIC_FINANCE_WORDS = new Set([
  ...STOP_WORDS,
  "expense",
  "expenses",
  "cost",
  "costs",
  "budget",
  "other",
  "general",
  "line",
  "item",
  "total",
  "misc",
  "miscellaneous",
]);

/**
 * Normalize a budget line name per Aleph budget-change-digest v1.0.0:
 * lowercase, fold standard abbreviations, collapse punctuation and whitespace.
 */
export function normalizeLineName(name: string): string {
  let s = name.toLowerCase().trim();

  // Fold multi-character ampersand abbreviations before expanding '&'
  s = s.replace(/\bt\.?\s*&\s*e\.?\b/g, "travel and entertainment");
  s = s.replace(/\bs\.?\s*&\s*m\.?\b/g, "sales and marketing");
  s = s.replace(/\bg\.?\s*&\s*a\.?\b/g, "general and administrative");

  // Expand remaining '&' into ' and '
  s = s.replace(/&/g, " and ");

  // Collapse punctuation to spaces and normalize whitespace
  s = s.replace(/[^a-z0-9\s]/g, " ");
  s = s.replace(/\s+/g, " ").trim();

  if (!s) return "";

  const tokens = s
    .split(" ")
    .filter(Boolean)
    .map((tok) => SINGLE_TOKEN_ABBREVS[tok] ?? tok);

  return tokens.join(" ");
}

function stemToken(token: string): string {
  if (token.length <= 3) return token;
  if (token.endsWith("ies") && token.length >= 5) {
    return `${token.slice(0, -3)}y`;
  }
  if (token.endsWith("ing") && token.length >= 6) {
    return token.slice(0, -3);
  }
  if (token.endsWith("tion") && token.length >= 7) {
    return token.slice(0, -4);
  }
  if (token.endsWith("ment") && token.length >= 7) {
    return token.slice(0, -4);
  }
  if (token.endsWith("es") && token.length >= 5 && !token.endsWith("ees")) {
    return token.slice(0, -2);
  }
  if (token.endsWith("s") && token.length >= 4 && !token.endsWith("ss")) {
    return token.slice(0, -1);
  }
  if (token.endsWith("ed") && token.length >= 5) {
    return token.slice(0, -2);
  }
  return token;
}

function contentStems(normalized: string): string[] {
  return normalized
    .split(" ")
    .filter((t) => t.length > 0 && !STOP_WORDS.has(t))
    .map(stemToken);
}

function levenshteinDistance(a: string, b: string): number {
  if (a === b) return 0;
  if (a.length === 0) return b.length;
  if (b.length === 0) return a.length;

  const prev = new Array<number>(b.length + 1);
  const curr = new Array<number>(b.length + 1);

  for (let j = 0; j <= b.length; j++) {
    prev[j] = j;
  }

  for (let i = 1; i <= a.length; i++) {
    curr[0] = i;
    const chA = a.charCodeAt(i - 1);
    for (let j = 1; j <= b.length; j++) {
      const cost = chA === b.charCodeAt(j - 1) ? 0 : 1;
      curr[j] = Math.min(prev[j] + 1, curr[j - 1] + 1, prev[j - 1] + cost);
    }
    for (let j = 0; j <= b.length; j++) {
      prev[j] = curr[j];
    }
  }

  return prev[b.length];
}

function computeNameSimilarity(nameA: string, nameB: string): {
  close: boolean;
  score: number;
} {
  const normA = normalizeLineName(nameA);
  const normB = normalizeLineName(nameB);
  if (!normA || !normB) return { close: false, score: 0 };
  if (normA === normB) return { close: true, score: 1 };

  const stemsA = new Set(contentStems(normA));
  const stemsB = new Set(contentStems(normB));

  let intersection = 0;
  let sharedSignificantStem = false;
  for (const s of stemsA) {
    if (stemsB.has(s)) {
      intersection++;
      if (s.length >= 4 && !GENERIC_FINANCE_WORDS.has(s)) {
        sharedSignificantStem = true;
      }
    }
  }
  const unionSize = new Set([...stemsA, ...stemsB]).size;
  const jaccard = unionSize > 0 ? intersection / unionSize : 0;

  const maxLen = Math.max(normA.length, normB.length);
  const editSim = maxLen > 0 ? 1 - levenshteinDistance(normA, normB) / maxLen : 0;

  const close = jaccard >= 0.35 || editSim >= 0.35 || sharedSignificantStem;
  const score = Math.max(jaccard, editSim, sharedSignificantStem ? 0.5 : 0);
  return { close, score };
}

function isComparableValue(amountA: number, amountB: number): boolean {
  if (amountA === amountB) return true;
  const denom = Math.max(Math.abs(amountA), Math.abs(amountB));
  if (denom === 0) return true;
  return Math.abs(amountB - amountA) / denom <= 0.20 + 1e-12;
}

function isIncomeKind(kind: LineKind): boolean {
  return kind === "revenue" || kind === "other_income";
}

function isExpenseKind(kind: LineKind): boolean {
  return kind === "cogs" || kind === "opex" || kind === "other_expense";
}

function compatibleKinds(a: LineKind, b: LineKind): boolean {
  return (isIncomeKind(a) && isIncomeKind(b)) || (isExpenseKind(a) && isExpenseKind(b));
}

export function computeLineMetricContribution(
  kind: LineKind,
  amount: number,
  keyMetric: BudgetDigestInput["keyMetric"]
): number {
  if (keyMetric === "Total OpEx") {
    return isExpenseKind(kind) ? amount : 0;
  }
  // EBITDA or Operating Income
  return isIncomeKind(kind) ? amount : -amount;
}

export function computeMetricImpact(
  kind: LineKind,
  lineDelta: number,
  keyMetric: BudgetDigestInput["keyMetric"]
): number {
  return computeLineMetricContribution(kind, lineDelta, keyMetric);
}

export function computeMetricTotal(
  lines: BudgetLine[],
  keyMetric: BudgetDigestInput["keyMetric"]
): { metric: number; revenue: number; totalBudget: number } {
  let metric = 0;
  let revenue = 0;
  let expenseTotal = 0;
  let allAbsTotal = 0;

  for (const line of lines) {
    metric += computeLineMetricContribution(line.kind, line.amount, keyMetric);
    if (line.kind === "revenue") {
      revenue += line.amount;
    }
    if (isExpenseKind(line.kind)) {
      expenseTotal += line.amount;
    }
    allAbsTotal += Math.abs(line.amount);
  }

  return {
    metric,
    revenue,
    totalBudget: expenseTotal > 0 ? expenseTotal : allAbsTotal,
  };
}

function canonicalSortKey(line: BudgetLine): string {
  const idPart = (line.id ?? "").trim().toLowerCase();
  const deptPart = line.department.trim().toLowerCase();
  const normName = normalizeLineName(line.name);
  const rawName = line.name.trim().toLowerCase();
  return `${deptPart}\u0000${idPart}\u0000${normName}\u0000${rawName}\u0000${line.kind}\u0000${line.amount}`;
}

function sortLinesDeterministically(lines: BudgetLine[]): BudgetLine[] {
  return [...lines].sort((a, b) => {
    const ka = canonicalSortKey(a);
    const kb = canonicalSortKey(b);
    return ka < kb ? -1 : ka > kb ? 1 : 0;
  });
}

function isConfirmedRename(
  lineA: BudgetLine,
  lineB: BudgetLine,
  confirmedRenames?: Record<string, string>
): boolean {
  if (!confirmedRenames) return false;
  const normDeptA = lineA.department.trim().toLowerCase();
  const normDeptB = lineB.department.trim().toLowerCase();
  const normNameA = normalizeLineName(lineA.name);
  const normNameB = normalizeLineName(lineB.name);
  const rawNameA = lineA.name.trim().toLowerCase();
  const rawNameB = lineB.name.trim().toLowerCase();
  const idA = lineA.id?.trim().toLowerCase();
  const idB = lineB.id?.trim().toLowerCase();

  const keysA = new Set<string>([
    rawNameA,
    normNameA,
    `${normDeptA}::${rawNameA}`,
    `${normDeptA}::${normNameA}`,
    `${normDeptA} · ${rawNameA}`,
    `${normDeptA} · ${normNameA}`,
  ]);
  if (idA) keysA.add(idA);

  const keysB = new Set<string>([
    rawNameB,
    normNameB,
    `${normDeptB}::${rawNameB}`,
    `${normDeptB}::${normNameB}`,
    `${normDeptB} · ${rawNameB}`,
    `${normDeptB} · ${normNameB}`,
  ]);
  if (idB) keysB.add(idB);

  for (const [k, v] of Object.entries(confirmedRenames)) {
    const kl = k.trim().toLowerCase();
    const vl = v.trim().toLowerCase();
    if (keysA.has(kl) && keysB.has(vl)) {
      return true;
    }
  }
  return false;
}

function makePairId(
  tier: AlignedLinePair["tier"],
  department: string,
  canonicalName: string,
  stableId?: string,
  usedIds?: Set<string>
): string {
  const base = stableId
    ? `id:${stableId.trim().toLowerCase()}`
    : `${department.trim().toLowerCase()}::${normalizeLineName(canonicalName)}::${tier}`;
  if (!usedIds) return base;
  if (!usedIds.has(base)) {
    usedIds.add(base);
    return base;
  }
  let n = 2;
  while (usedIds.has(`${base}#${n}`)) {
    n++;
  }
  const unique = `${base}#${n}`;
  usedIds.add(unique);
  return unique;
}

function buildPair(
  tier: AlignedLinePair["tier"],
  lineA: BudgetLine | undefined,
  lineB: BudgetLine | undefined,
  keyMetric: BudgetDigestInput["keyMetric"],
  opts: {
    isStructuralRename: boolean;
    needsConfirmation: boolean;
    note?: string;
    usedIds: Set<string>;
  }
): AlignedLinePair {
  const department = lineB?.department ?? lineA?.department ?? "Unknown";
  const canonicalName = lineB?.name ?? lineA?.name ?? "Unnamed line";
  const kind = lineB?.kind ?? lineA?.kind ?? "opex";
  const amountA = lineA?.amount ?? 0;
  const amountB = lineB?.amount ?? 0;
  const lineDelta = amountB - amountA;

  const contribA = lineA ? computeLineMetricContribution(lineA.kind, lineA.amount, keyMetric) : 0;
  const contribB = lineB ? computeLineMetricContribution(lineB.kind, lineB.amount, keyMetric) : 0;
  const metricImpact = contribB - contribA;

  let pctChange: number | null = null;
  if (lineA && amountA !== 0) {
    pctChange = lineDelta / Math.abs(amountA);
  }

  const stableId = lineB?.id ?? lineA?.id;
  const pairId = makePairId(tier, department, canonicalName, stableId, opts.usedIds);

  return {
    pairId,
    tier,
    department,
    lineA,
    lineB,
    canonicalName,
    kind,
    amountA,
    amountB,
    lineDelta,
    metricImpact,
    pctChange,
    isStructuralRename: opts.isStructuralRename,
    needsConfirmation: opts.needsConfirmation,
    note: opts.note,
  };
}

/**
 * Align two budget versions strictly on identity (never row position) in Aleph's 4-tier order:
 *   Tier 1: Stable key (line ID / account code)
 *   Tier 2: Department + exact line name
 *   Tier 3: Department + normalized name
 *   Tier 4: Department + close name and comparable value (proposed rename unless confirmed)
 * Enforces the 10% restructure circuit breaker and deterministic output ordering.
 */
export function alignBudgetVersions(
  versionA: BudgetVersion,
  versionB: BudgetVersion,
  keyMetric: BudgetDigestInput["keyMetric"],
  confirmedRenames?: Record<string, string>
): AlignmentResult {
  const sortedA = sortLinesDeterministically(versionA.lines);
  const sortedB = sortLinesDeterministically(versionB.lines);

  const matchedA = new Set<number>();
  const matchedB = new Set<number>();
  const pairs: AlignedLinePair[] = [];
  const usedIds = new Set<string>();

  // Tier 1: Stable key (account code / line ID)
  const bById = new Map<string, number[]>();
  sortedB.forEach((line, idx) => {
    const id = line.id?.trim().toLowerCase();
    if (id) {
      const list = bById.get(id) ?? [];
      list.push(idx);
      bById.set(id, list);
    }
  });

  sortedA.forEach((lineA, idxA) => {
    const idA = lineA.id?.trim().toLowerCase();
    if (!idA) return;
    const candidates = bById.get(idA);
    if (!candidates) return;
    const idxB = candidates.find((idx) => !matchedB.has(idx));
    if (idxB === undefined) return;

    const lineB = sortedB[idxB];
    matchedA.add(idxA);
    matchedB.add(idxB);

    const nameChanged = lineA.name.trim() !== lineB.name.trim();
    const isStructuralRename = nameChanged && lineA.amount === lineB.amount;
    const note = nameChanged
      ? `Renamed via stable key ${lineB.id}: "${lineA.name}" → "${lineB.name}"`
      : undefined;

    pairs.push(
      buildPair("tier1_stable_key", lineA, lineB, keyMetric, {
        isStructuralRename,
        needsConfirmation: false,
        note,
        usedIds,
      })
    );
  });

  // Tier 2: Department (case-insensitive) + exact line name
  const bByExact = new Map<string, number[]>();
  sortedB.forEach((line, idx) => {
    if (matchedB.has(idx)) return;
    const key = `${line.department.trim().toLowerCase()}\u0000${line.name.trim()}`;
    const list = bByExact.get(key) ?? [];
    list.push(idx);
    bByExact.set(key, list);
  });

  sortedA.forEach((lineA, idxA) => {
    if (matchedA.has(idxA)) return;
    const key = `${lineA.department.trim().toLowerCase()}\u0000${lineA.name.trim()}`;
    const candidates = bByExact.get(key);
    if (!candidates) return;
    const idxB = candidates.find((idx) => !matchedB.has(idx));
    if (idxB === undefined) return;

    const lineB = sortedB[idxB];
    matchedA.add(idxA);
    matchedB.add(idxB);

    pairs.push(
      buildPair("tier2_exact_name", lineA, lineB, keyMetric, {
        isStructuralRename: false,
        needsConfirmation: false,
        usedIds,
      })
    );
  });

  // Tier 3: Department (case-insensitive) + normalized line name
  const bByNorm = new Map<string, number[]>();
  sortedB.forEach((line, idx) => {
    if (matchedB.has(idx)) return;
    const key = `${line.department.trim().toLowerCase()}\u0000${normalizeLineName(line.name)}`;
    const list = bByNorm.get(key) ?? [];
    list.push(idx);
    bByNorm.set(key, list);
  });

  sortedA.forEach((lineA, idxA) => {
    if (matchedA.has(idxA)) return;
    const key = `${lineA.department.trim().toLowerCase()}\u0000${normalizeLineName(lineA.name)}`;
    const candidates = bByNorm.get(key);
    if (!candidates) return;
    const idxB = candidates.find((idx) => !matchedB.has(idx));
    if (idxB === undefined) return;

    const lineB = sortedB[idxB];
    matchedA.add(idxA);
    matchedB.add(idxB);

    const nameChanged = lineA.name.trim() !== lineB.name.trim();
    const isStructuralRename = nameChanged && lineA.amount === lineB.amount;
    const note = nameChanged
      ? `Normalized match: "${lineA.name}" → "${lineB.name}"`
      : undefined;

    pairs.push(
      buildPair("tier3_normalized_name", lineA, lineB, keyMetric, {
        isStructuralRename,
        needsConfirmation: false,
        note,
        usedIds,
      })
    );
  });

  // Tier 4a: Explicit confirmed renames first
  if (confirmedRenames && Object.keys(confirmedRenames).length > 0) {
    sortedA.forEach((lineA, idxA) => {
      if (matchedA.has(idxA)) return;
      for (let idxB = 0; idxB < sortedB.length; idxB++) {
        if (matchedB.has(idxB)) continue;
        const lineB = sortedB[idxB];
        if (isConfirmedRename(lineA, lineB, confirmedRenames)) {
          matchedA.add(idxA);
          matchedB.add(idxB);
          pairs.push(
            buildPair("tier4_proposed_rename", lineA, lineB, keyMetric, {
              isStructuralRename: lineA.amount === lineB.amount,
              needsConfirmation: false,
              note: `Confirmed rename: "${lineA.name}" → "${lineB.name}"`,
              usedIds,
            })
          );
          break;
        }
      }
    });
  }

  // Tier 4b: Proposed renames (same department + close name + comparable value)
  interface Tier4Candidate {
    idxA: number;
    idxB: number;
    score: number;
    tieKey: string;
  }
  const tier4Candidates: Tier4Candidate[] = [];

  for (let idxA = 0; idxA < sortedA.length; idxA++) {
    if (matchedA.has(idxA)) continue;
    const lineA = sortedA[idxA];
    const deptA = lineA.department.trim().toLowerCase();

    for (let idxB = 0; idxB < sortedB.length; idxB++) {
      if (matchedB.has(idxB)) continue;
      const lineB = sortedB[idxB];
      const deptB = lineB.department.trim().toLowerCase();

      if (deptA !== deptB) continue;
      if (!compatibleKinds(lineA.kind, lineB.kind)) continue;
      if (!isComparableValue(lineA.amount, lineB.amount)) continue;

      const sim = computeNameSimilarity(lineA.name, lineB.name);
      if (!sim.close) continue;

      const denom = Math.max(Math.abs(lineA.amount), Math.abs(lineB.amount));
      const valProximity = denom === 0 ? 1 : 1 - Math.abs(lineB.amount - lineA.amount) / denom;
      const composite = sim.score * 0.7 + valProximity * 0.3;

      tier4Candidates.push({
        idxA,
        idxB,
        score: composite,
        tieKey: `${deptA}\u0000${lineA.name.toLowerCase()}\u0000${lineB.name.toLowerCase()}`,
      });
    }
  }

  tier4Candidates.sort((x, y) => {
    if (Math.abs(y.score - x.score) > 1e-12) return y.score - x.score;
    return x.tieKey < y.tieKey ? -1 : x.tieKey > y.tieKey ? 1 : 0;
  });

  for (const cand of tier4Candidates) {
    if (matchedA.has(cand.idxA) || matchedB.has(cand.idxB)) continue;
    const lineA = sortedA[cand.idxA];
    const lineB = sortedB[cand.idxB];
    matchedA.add(cand.idxA);
    matchedB.add(cand.idxB);

    const confirmed = isConfirmedRename(lineA, lineB, confirmedRenames);
    pairs.push(
      buildPair("tier4_proposed_rename", lineA, lineB, keyMetric, {
        isStructuralRename: lineA.amount === lineB.amount,
        needsConfirmation: !confirmed,
        note: confirmed
          ? `Confirmed rename: "${lineA.name}" → "${lineB.name}"`
          : `Proposed rename: "${lineA.name}" → "${lineB.name}" (confirm before treating as matched delta)`,
        usedIds,
      })
    );
  }

  // Remaining unmatched lines: Removed (in A not B) and Added (in B not A)
  sortedA.forEach((lineA, idxA) => {
    if (matchedA.has(idxA)) return;
    pairs.push(
      buildPair("removed", lineA, undefined, keyMetric, {
        isStructuralRename: false,
        needsConfirmation: false,
        note: "Removed in newer version (cut or oversight — verify)",
        usedIds,
      })
    );
  });

  sortedB.forEach((lineB, idxB) => {
    if (matchedB.has(idxB)) return;
    pairs.push(
      buildPair("added", undefined, lineB, keyMetric, {
        isStructuralRename: false,
        needsConfirmation: false,
        note: "Added in newer version (always material)",
        usedIds,
      })
    );
  });

  // Deterministic ordering independent of input row order
  pairs.sort((a, b) => {
    const deptCmp = a.department.toLowerCase().localeCompare(b.department.toLowerCase());
    if (deptCmp !== 0) return deptCmp;
    const nameCmp = a.canonicalName.toLowerCase().localeCompare(b.canonicalName.toLowerCase());
    if (nameCmp !== 0) return nameCmp;
    const tierCmp = a.tier.localeCompare(b.tier);
    if (tierCmp !== 0) return tierCmp;
    return a.pairId.localeCompare(b.pairId);
  });

  const totalUniqueCount = pairs.length;
  const addedCount = pairs.filter((p) => p.tier === "added").length;
  const removedCount = pairs.filter((p) => p.tier === "removed").length;
  const unmatchedCount = addedCount + removedCount;
  const alignedCount = totalUniqueCount - unmatchedCount;
  const proposedRenameCount = pairs.filter(
    (p) => p.tier === "tier4_proposed_rename" && p.needsConfirmation
  ).length;
  const renamedCount = pairs.filter(
    (p) =>
      (p.isStructuralRename && !p.needsConfirmation) ||
      (p.tier === "tier4_proposed_rename" && !p.needsConfirmation)
  ).length;

  const unmatchedRate = totalUniqueCount > 0 ? unmatchedCount / totalUniqueCount : 0;
  const restructureStop = totalUniqueCount >= 5 && unmatchedRate > 0.10;
  const restructureReason = restructureStop
    ? `More than 10% of lines failed to align (${unmatchedCount} of ${totalUniqueCount} lines, ${(
        unmatchedRate * 100
      ).toFixed(1)}%); verify whether a budget restructure happened before diffing.`
    : undefined;

  return {
    pairs,
    alignedCount,
    totalUniqueCount,
    renamedCount,
    proposedRenameCount,
    addedCount,
    removedCount,
    unmatchedCount,
    unmatchedRate,
    restructureStop,
    restructureReason,
  };
}
