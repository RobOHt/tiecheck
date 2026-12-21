import type {
  AlignedLinePair,
  AlignmentResult,
  BudgetDigestInput,
  BudgetVersion,
  BridgeDriver,
  DepartmentSummaryRow,
} from "../types.js";
import { computeMetricTotal } from "./aligner.js";
import type { AttributionEvaluation } from "./attribution.js";

export interface BuildMetricBridgeOptions {
  keyMetric: BudgetDigestInput["keyMetric"];
  versionA: BudgetVersion;
  versionB: BudgetVersion;
  alignment: AlignmentResult;
  attributionMap: Map<string, AttributionEvaluation>;
  relativeMateriality?: number;
  absoluteMaterialityRatio?: number;
  maxResidualShare?: number;
  enableResidualGuard?: boolean;
}

export interface MetricBridgeResult {
  signConvention: string;
  metricA: number;
  metricB: number;
  revenueA: number;
  revenueB: number;
  marginA: number | null;
  marginB: number | null;
  netMovement: number;
  marginDeltaPts: number | null;
  structuralRenames: AlignedLinePair[];
  proposedRenames: AlignedLinePair[];
  allDrivers: BridgeDriver[];
  materialDrivers: BridgeDriver[];
  residualImpact: number;
  residualCount: number;
  residualShare: number;
  residualGuardTriggered: boolean;
  effectiveRelativeThreshold: number;
  effectiveAbsoluteThreshold: number;
  bridgeTiesExactly: boolean;
  bridgeTieError: number;
  departmentTable: DepartmentSummaryRow[];
  unexplainedList: BridgeDriver[];
  unexplainedTotalAbs: number;
  unexplainedShareOfNet: number;
  topThreeShareOfNet: number;
}

function compareDriversByImpact(a: BridgeDriver, b: BridgeDriver): number {
  const absDiff = Math.abs(b.metricImpact) - Math.abs(a.metricImpact);
  if (Math.abs(absDiff) > 1e-9) return absDiff;
  const deptCmp = a.department.toLowerCase().localeCompare(b.department.toLowerCase());
  if (deptCmp !== 0) return deptCmp;
  const nameCmp = a.lineName.toLowerCase().localeCompare(b.lineName.toLowerCase());
  if (nameCmp !== 0) return nameCmp;
  return a.pairId.localeCompare(b.pairId);
}

function clearsMaterialityBar(
  driver: BridgeDriver,
  relThreshold: number,
  absThreshold: number
): boolean {
  if (Math.abs(driver.metricImpact) <= 1e-9) return false;
  if (driver.tier === "added" || driver.tier === "removed") return true;
  if (driver.pctChange !== null && Math.abs(driver.pctChange) > relThreshold) return true;
  if (Math.abs(driver.lineDelta) > absThreshold) return true;
  return false;
}

/**
 * Build the exact-tying key-metric bridge, department summary, and unexplained list
 * per Aleph's references/alignment-and-bridge.md.
 */
export function buildMetricBridge(opts: BuildMetricBridgeOptions): MetricBridgeResult {
  const {
    keyMetric,
    versionA,
    versionB,
    alignment,
    attributionMap,
    relativeMateriality = 0.10,
    absoluteMaterialityRatio = 0.005,
    maxResidualShare = 0.15,
    enableResidualGuard = true,
  } = opts;

  const totalsA = computeMetricTotal(versionA.lines, keyMetric);
  const totalsB = computeMetricTotal(versionB.lines, keyMetric);

  const metricA = totalsA.metric;
  const metricB = totalsB.metric;
  const revenueA = totalsA.revenue;
  const revenueB = totalsB.revenue;
  const netMovement = metricB - metricA;

  const marginA = revenueA > 0 ? metricA / revenueA : null;
  const marginB = revenueB > 0 ? metricB / revenueB : null;
  const marginDeltaPts =
    marginA !== null && marginB !== null ? (marginB - marginA) * 100 : null;

  const signConvention =
    keyMetric === "Total OpEx"
      ? "Proxy metric (Total OpEx): signs reflect expense movement (+ = cost increase, - = cost decrease); revenue excluded."
      : `Signs are from ${keyMetric}'s point of view (+ improves ${keyMetric}; cost increases are negative).`;

  const structuralRenames = alignment.pairs.filter(
    (p) => p.isStructuralRename && !p.needsConfirmation
  );
  const proposedRenames = alignment.pairs.filter(
    (p) => p.tier === "tier4_proposed_rename" && p.needsConfirmation
  );

  // Build driver record for every aligned pair
  const pairById = new Map<string, AlignedLinePair>();
  const allDrivers: BridgeDriver[] = alignment.pairs.map((pair) => {
    pairById.set(pair.pairId, pair);
    const evalResult = attributionMap.get(pair.pairId);
    return {
      pairId: pair.pairId,
      department: pair.department,
      lineName: pair.canonicalName,
      tier: pair.tier,
      amountA: pair.amountA,
      amountB: pair.amountB,
      lineDelta: pair.lineDelta,
      metricImpact: pair.metricImpact,
      pctChange: pair.pctChange,
      isMaterial: false,
      attributionStatus: evalResult?.status ?? "unexplained",
      owner: evalResult?.owner,
      reason: evalResult?.reason,
      sourceRef: evalResult?.sourceRef,
      rejectedSources: evalResult?.rejectedSources ?? [],
    };
  });

  // Structural renames with zero delta do NOT enter the bridge as deltas
  const bridgeCandidates = allDrivers.filter((d) => {
    const pair = pairById.get(d.pairId);
    if (pair && pair.isStructuralRename && Math.abs(d.metricImpact) <= 1e-9) {
      return false;
    }
    return Math.abs(d.metricImpact) > 1e-9;
  });

  let effRel = relativeMateriality;
  let effAbs = totalsA.totalBudget * absoluteMaterialityRatio;
  let residualGuardTriggered = false;

  const promotedIds = new Set<string>();

  const classify = () => {
    const mat: BridgeDriver[] = [];
    const res: BridgeDriver[] = [];
    for (const d of bridgeCandidates) {
      if (promotedIds.has(d.pairId) || clearsMaterialityBar(d, effRel, effAbs)) {
        mat.push(d);
      } else {
        res.push(d);
      }
    }
    const resImpact = res.reduce((acc, d) => acc + d.metricImpact, 0);
    const resShare =
      Math.abs(netMovement) > 1e-9 ? Math.abs(resImpact) / Math.abs(netMovement) : 0;
    return { mat, res, resImpact, resShare };
  };

  let state = classify();

  // 15% Residual Auto-Lowering Guard
  if (
    enableResidualGuard &&
    Math.abs(netMovement) > 1e-9 &&
    state.resShare > maxResidualShare &&
    state.res.length > 0
  ) {
    residualGuardTriggered = true;
    let steps = 0;

    while (state.resShare > maxResidualShare && state.res.length > 0 && steps < 25) {
      steps++;
      effRel *= 0.75;
      effAbs *= 0.75;
      state = classify();
    }

    // If multiplicative lowering wasn't enough (e.g. tiny relative & absolute deltas),
    // deterministically promote largest remaining residual drivers until residual <= maxResidualShare
    while (state.resShare > maxResidualShare && state.res.length > 0) {
      const sortedRes = [...state.res].sort(compareDriversByImpact);
      const largest = sortedRes[0];
      promotedIds.add(largest.pairId);
      if (largest.pctChange !== null) {
        effRel = Math.min(effRel, Math.abs(largest.pctChange));
      }
      effAbs = Math.min(effAbs, Math.abs(largest.lineDelta));
      state = classify();
    }
  }

  const materialSet = new Set(state.mat.map((d) => d.pairId));
  for (const d of allDrivers) {
    d.isMaterial = materialSet.has(d.pairId);
  }

  const materialDrivers = [...state.mat].sort(compareDriversByImpact);
  const residualImpact = state.resImpact;
  const residualCount = state.res.length;
  const residualShare = state.resShare;

  // Exact tie verification (zero silent rounding plugs)
  const materialSum = materialDrivers.reduce((acc, d) => acc + d.metricImpact, 0);
  const bridgeTieError = Math.abs(materialSum + residualImpact - netMovement);
  const bridgeTiesExactly = bridgeTieError <= 1e-6;

  // Department table (includes ALL departments, even flat/unchanged ones)
  const deptMap = new Map<
    string,
    {
      department: string;
      versionA: number;
      versionB: number;
      metricImpact: number;
      attributedCount: number;
      unexplainedCount: number;
    }
  >();

  for (const d of allDrivers) {
    const key = d.department.trim().toLowerCase();
    const existing = deptMap.get(key) ?? {
      department: d.department,
      versionA: 0,
      versionB: 0,
      metricImpact: 0,
      attributedCount: 0,
      unexplainedCount: 0,
    };
    existing.versionA += d.amountA;
    existing.versionB += d.amountB;
    existing.metricImpact += d.metricImpact;
    if (d.isMaterial) {
      if (d.attributionStatus === "attributed") {
        existing.attributedCount++;
      } else {
        existing.unexplainedCount++;
      }
    }
    deptMap.set(key, existing);
  }

  const departmentTable: DepartmentSummaryRow[] = [...deptMap.values()]
    .map((row) => {
      const delta = row.versionB - row.versionA;
      const direction: DepartmentSummaryRow["direction"] =
        Math.abs(delta) <= 1e-9 ? "flat" : delta > 0 ? "up" : "down";
      return {
        department: row.department,
        versionA: row.versionA,
        versionB: row.versionB,
        delta,
        metricImpact: row.metricImpact,
        direction,
        attributedCount: row.attributedCount,
        unexplainedCount: row.unexplainedCount,
      };
    })
    .sort((a, b) => {
      const absDiff = Math.abs(b.delta) - Math.abs(a.delta);
      if (Math.abs(absDiff) > 1e-9) return absDiff;
      return a.department.toLowerCase().localeCompare(b.department.toLowerCase());
    });

  // Unexplained list (ranked by absolute dollar size)
  const unexplainedList = materialDrivers.filter((d) => d.attributionStatus !== "attributed");
  const unexplainedTotalAbs = unexplainedList.reduce(
    (acc, d) => acc + Math.abs(d.metricImpact),
    0
  );
  const unexplainedShareOfNet =
    Math.abs(netMovement) > 1e-9 ? unexplainedTotalAbs / Math.abs(netMovement) : 0;

  // Top 3 drivers share of net movement
  const topThree = materialDrivers.slice(0, 3);
  const topThreeImpact = topThree.reduce((acc, d) => acc + d.metricImpact, 0);
  const topThreeShareOfNet =
    Math.abs(netMovement) > 1e-9 ? Math.abs(topThreeImpact) / Math.abs(netMovement) : 0;

  return {
    signConvention,
    metricA,
    metricB,
    revenueA,
    revenueB,
    marginA,
    marginB,
    netMovement,
    marginDeltaPts,
    structuralRenames,
    proposedRenames,
    allDrivers,
    materialDrivers,
    residualImpact,
    residualCount,
    residualShare,
    residualGuardTriggered,
    effectiveRelativeThreshold: effRel,
    effectiveAbsoluteThreshold: effAbs,
    bridgeTiesExactly,
    bridgeTieError,
    departmentTable,
    unexplainedList,
    unexplainedTotalAbs,
    unexplainedShareOfNet,
    topThreeShareOfNet,
  };
}
