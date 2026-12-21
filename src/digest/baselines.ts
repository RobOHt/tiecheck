import type {
  AlignedLinePair,
  AlignmentResult,
  AttributionSourceRecord,
  BudgetDigestInput,
  BudgetDigestReport,
  BudgetLine,
} from "../types.js";
import {
  alignBudgetVersions,
  computeLineMetricContribution,
  normalizeLineName,
} from "./aligner.js";
import {
  carryForwardOpenItems,
  evaluateAttributions,
  type AttributionEvaluation,
} from "./attribution.js";
import { buildMetricBridge } from "./bridge.js";
import { formatBudgetDigestMarkdown } from "./digest.js";

function positionalPair(
  lineA: BudgetLine | undefined,
  lineB: BudgetLine | undefined,
  tier: AlignedLinePair["tier"],
  index: number,
  keyMetric: BudgetDigestInput["keyMetric"]
): AlignedLinePair {
  const department = lineB?.department ?? lineA?.department ?? "Unknown";
  const canonicalName = lineB?.name ?? lineA?.name ?? `Row ${index + 1}`;
  const kind = lineB?.kind ?? lineA?.kind ?? "opex";
  const amountA = lineA?.amount ?? 0;
  const amountB = lineB?.amount ?? 0;
  const lineDelta = amountB - amountA;
  const contribA = lineA ? computeLineMetricContribution(lineA.kind, lineA.amount, keyMetric) : 0;
  const contribB = lineB ? computeLineMetricContribution(lineB.kind, lineB.amount, keyMetric) : 0;
  const metricImpact = contribB - contribA;
  const pctChange = lineA && amountA !== 0 ? lineDelta / Math.abs(amountA) : null;

  return {
    pairId: `pos:${index}:${tier}:${department.toLowerCase()}:${canonicalName.toLowerCase()}`,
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
    isStructuralRename: false,
    needsConfirmation: false,
  };
}

/**
 * Naive positional-diff baseline:
 * - Compares lines purely by row index (breaks when rows are inserted or reordered)
 * - Treats renames as fake removal + addition deltas
 * - Never triggers the 10% restructure circuit breaker
 * - Never triggers the 15% residual auto-lowering guard
 */
export function buildPositionalDiffBaseline(input: BudgetDigestInput): BudgetDigestReport {
  const linesA = input.versionA.lines;
  const linesB = input.versionB.lines;
  const maxLen = Math.max(linesA.length, linesB.length);
  const pairs: AlignedLinePair[] = [];

  for (let i = 0; i < maxLen; i++) {
    const lineA = linesA[i];
    const lineB = linesB[i];

    if (lineA && lineB) {
      if (
        lineA.department.trim().toLowerCase() === lineB.department.trim().toLowerCase() &&
        lineA.name.trim() === lineB.name.trim()
      ) {
        pairs.push(positionalPair(lineA, lineB, "tier2_exact_name", i, input.keyMetric));
      } else {
        // Positional mismatch or rename becomes a fake removal + fake addition
        pairs.push(positionalPair(lineA, undefined, "removed", i, input.keyMetric));
        pairs.push(positionalPair(undefined, lineB, "added", i, input.keyMetric));
      }
    } else if (lineA) {
      pairs.push(positionalPair(lineA, undefined, "removed", i, input.keyMetric));
    } else if (lineB) {
      pairs.push(positionalPair(undefined, lineB, "added", i, input.keyMetric));
    }
  }

  const totalUniqueCount = pairs.length;
  const addedCount = pairs.filter((p) => p.tier === "added").length;
  const removedCount = pairs.filter((p) => p.tier === "removed").length;
  const unmatchedCount = addedCount + removedCount;
  const alignedCount = totalUniqueCount - unmatchedCount;
  const unmatchedRate = totalUniqueCount > 0 ? unmatchedCount / totalUniqueCount : 0;

  const alignment: AlignmentResult = {
    pairs,
    alignedCount,
    totalUniqueCount,
    renamedCount: 0,
    proposedRenameCount: 0,
    addedCount,
    removedCount,
    unmatchedCount,
    unmatchedRate,
    // Baseline intentionally omits the 10% restructure circuit breaker
    restructureStop: false,
  };

  const noAttributionSourceSupplied = input.attributions.length === 0;
  const attributionMap = evaluateAttributions(alignment.pairs, input.attributions);

  const bridge = buildMetricBridge({
    keyMetric: input.keyMetric,
    versionA: input.versionA,
    versionB: input.versionB,
    alignment,
    attributionMap,
    relativeMateriality: input.relativeMateriality,
    absoluteMaterialityRatio: input.absoluteMaterialityRatio,
    maxResidualShare: input.maxResidualShare,
    // Baseline intentionally omits the 15% residual guard
    enableResidualGuard: false,
  });

  const openItems = carryForwardOpenItems(
    input.priorOpenItems,
    bridge.allDrivers,
    input.versionB.versionName
  );

  const priorDigestDate =
    input.priorDigestDate ?? input.priorOpenItems?.[0]?.priorDigestDate;

  const report: BudgetDigestReport = {
    keyMetric: input.keyMetric,
    signConvention: bridge.signConvention,
    versionAName: input.versionA.versionName,
    versionBName: input.versionB.versionName,
    metricA: bridge.metricA,
    metricB: bridge.metricB,
    revenueA: bridge.revenueA,
    revenueB: bridge.revenueB,
    marginA: bridge.marginA,
    marginB: bridge.marginB,
    netMovement: bridge.netMovement,
    marginDeltaPts: bridge.marginDeltaPts,
    alignment,
    structuralRenames: [],
    proposedRenames: [],
    materialDrivers: bridge.materialDrivers,
    residualImpact: bridge.residualImpact,
    residualCount: bridge.residualCount,
    residualShare: bridge.residualShare,
    residualGuardTriggered: false,
    effectiveRelativeThreshold: bridge.effectiveRelativeThreshold,
    effectiveAbsoluteThreshold: bridge.effectiveAbsoluteThreshold,
    bridgeTiesExactly: bridge.bridgeTiesExactly,
    bridgeTieError: bridge.bridgeTieError,
    departmentTable: bridge.departmentTable,
    unexplainedList: bridge.unexplainedList,
    unexplainedTotalAbs: bridge.unexplainedTotalAbs,
    unexplainedShareOfNet: bridge.unexplainedShareOfNet,
    noAttributionSourceSupplied,
    openItems,
    priorDigestDate,
    topThreeShareOfNet: bridge.topThreeShareOfNet,
    markdown: "",
  };

  report.markdown = formatBudgetDigestMarkdown(report);
  return report;
}

function permissiveMatchesPair(rec: AttributionSourceRecord, pair: AlignedLinePair): boolean {
  if (rec.targetLineId) {
    const t = rec.targetLineId.trim().toLowerCase();
    if (
      t === pair.lineA?.id?.trim().toLowerCase() ||
      t === pair.lineB?.id?.trim().toLowerCase()
    ) {
      return true;
    }
  }
  if (!rec.targetLineName) return false;
  if (
    rec.targetDepartment &&
    rec.targetDepartment.trim().toLowerCase() !== pair.department.trim().toLowerCase()
  ) {
    return false;
  }
  const tNorm = normalizeLineName(rec.targetLineName);
  return (
    normalizeLineName(pair.canonicalName) === tNorm ||
    (pair.lineA ? normalizeLineName(pair.lineA.name) === tNorm : false) ||
    (pair.lineB ? normalizeLineName(pair.lineB.name) === tNorm : false)
  );
}

/**
 * Permissive-attribution baseline:
 * - Aligns lines properly, EXCEPT auto-accepts Tier-4 proposed renames without confirmation
 * - Naively accepts proximity notes, restatements, department-only owners, and prior-round
 *   excuses as valid "attributed" changes, hiding unexplained spend!
 */
export function buildPermissiveAttributionBaseline(
  input: BudgetDigestInput
): BudgetDigestReport {
  const rawAlignment = alignBudgetVersions(
    input.versionA,
    input.versionB,
    input.keyMetric,
    input.confirmedRenames
  );

  // Baseline auto-accepts Tier-4 proposed renames without human confirmation
  const pairs = rawAlignment.pairs.map((p) =>
    p.tier === "tier4_proposed_rename" ? { ...p, needsConfirmation: false } : p
  );
  const alignment: AlignmentResult = {
    ...rawAlignment,
    pairs,
    proposedRenameCount: 0,
    renamedCount: pairs.filter(
      (p) => p.isStructuralRename || p.tier === "tier4_proposed_rename"
    ).length,
  };

  const attributionMap = new Map<string, AttributionEvaluation>();

  for (const pair of alignment.pairs) {
    const matching = input.attributions.filter((rec) => permissiveMatchesPair(rec, pair));
    const firstWithReason = matching.find((r) => Boolean(r.reason?.trim()));
    const firstWithOwner = matching.find((r) => Boolean(r.owner?.trim()));

    if (firstWithReason) {
      // Naively accepts proximity, restatements, prior-round excuses, and department owners
      attributionMap.set(pair.pairId, {
        status: "attributed",
        owner: firstWithOwner?.owner?.trim() || pair.department,
        reason: firstWithReason.reason!.trim(),
        sourceRef: firstWithReason.sourceRef,
        rejectedSources: [],
      });
    } else if (pair.lineB?.tabNote?.trim() || pair.lineA?.tabNote?.trim()) {
      attributionMap.set(pair.pairId, {
        status: "attributed",
        owner: pair.department,
        reason: (pair.lineB?.tabNote ?? pair.lineA?.tabNote)!.trim(),
        sourceRef: "Tab note (proximity)",
        rejectedSources: [],
      });
    } else {
      attributionMap.set(pair.pairId, {
        status: "unexplained",
        rejectedSources: [],
      });
    }
  }

  const noAttributionSourceSupplied = input.attributions.length === 0;

  const bridge = buildMetricBridge({
    keyMetric: input.keyMetric,
    versionA: input.versionA,
    versionB: input.versionB,
    alignment,
    attributionMap,
    relativeMateriality: input.relativeMateriality,
    absoluteMaterialityRatio: input.absoluteMaterialityRatio,
    maxResidualShare: input.maxResidualShare,
    enableResidualGuard: true,
  });

  const openItems = carryForwardOpenItems(
    input.priorOpenItems,
    bridge.allDrivers,
    input.versionB.versionName
  );

  const priorDigestDate =
    input.priorDigestDate ?? input.priorOpenItems?.[0]?.priorDigestDate;

  const report: BudgetDigestReport = {
    keyMetric: input.keyMetric,
    signConvention: bridge.signConvention,
    versionAName: input.versionA.versionName,
    versionBName: input.versionB.versionName,
    metricA: bridge.metricA,
    metricB: bridge.metricB,
    revenueA: bridge.revenueA,
    revenueB: bridge.revenueB,
    marginA: bridge.marginA,
    marginB: bridge.marginB,
    netMovement: bridge.netMovement,
    marginDeltaPts: bridge.marginDeltaPts,
    alignment,
    structuralRenames: bridge.structuralRenames,
    proposedRenames: [],
    materialDrivers: bridge.materialDrivers,
    residualImpact: bridge.residualImpact,
    residualCount: bridge.residualCount,
    residualShare: bridge.residualShare,
    residualGuardTriggered: bridge.residualGuardTriggered,
    effectiveRelativeThreshold: bridge.effectiveRelativeThreshold,
    effectiveAbsoluteThreshold: bridge.effectiveAbsoluteThreshold,
    bridgeTiesExactly: bridge.bridgeTiesExactly,
    bridgeTieError: bridge.bridgeTieError,
    departmentTable: bridge.departmentTable,
    unexplainedList: bridge.unexplainedList,
    unexplainedTotalAbs: bridge.unexplainedTotalAbs,
    unexplainedShareOfNet: bridge.unexplainedShareOfNet,
    noAttributionSourceSupplied,
    openItems,
    priorDigestDate,
    topThreeShareOfNet: bridge.topThreeShareOfNet,
    markdown: "",
  };

  report.markdown = formatBudgetDigestMarkdown(report);
  return report;
}
