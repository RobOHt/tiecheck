import type {
  AlignedLinePair,
  AttributionSourceRecord,
  AttributionStatus,
  BridgeDriver,
  CarriedOpenItem,
  PriorOpenItem,
  RejectedAttribution,
} from "../types.js";
import { normalizeLineName } from "./aligner.js";

export interface AttributionEvaluation {
  status: AttributionStatus;
  owner?: string;
  reason?: string;
  sourceRef?: string;
  rejectedSources: RejectedAttribution[];
}

const SOURCE_TRUST_RANK: Record<AttributionSourceRecord["sourceType"], number> = {
  change_log: 1,
  cell_comment: 2,
  email_message: 3,
  prior_resolution: 4,
};

const DEPARTMENT_OR_GENERIC_OWNERS = new Set([
  "marketing",
  "mktg",
  "engineering",
  "eng",
  "sales",
  "g&a",
  "g & a",
  "general and administrative",
  "general & administrative",
  "finance",
  "fp&a",
  "fpa",
  "product",
  "hr",
  "human resources",
  "people",
  "ops",
  "operations",
  "it",
  "legal",
  "security",
  "cogs",
  "r&d",
  "s&m",
  "support",
  "customer success",
  "cs",
  "revenue",
  "revops",
  "sales ops",
  "finance ops",
  "exec",
  "executive",
  "leadership",
  "management",
  "admin",
  "administration",
  "team",
  "department",
  "dept",
  "company",
  "corporate",
  "unknown",
  "tbd",
  "n/a",
  "na",
  "none",
  "unassigned",
  "system",
  "owner",
]);

const DEPARTMENT_SUFFIX_PATTERN =
  /\b(team|department|dept|org|organization|group|function|ops|operations|leadership|management|budget)\s*$/i;

const CAUSAL_DETAIL_PATTERN =
  /\b(because|due to|driven by|following|after|for\s+(?:q[1-4]|fy\d+|enterprise|series|launch|audit|roadmap|soc2|migration|deals|customers|renewal|expansion)|pulled forward|pushed out|deferred|delayed|shifted|hires?|engineers?|reps?|assumption|rate|commission|contract|vendor|renewal|discount|summit|conference|campaign|migration|soc2|penetration|counsel|decommissioned|retired|consolidated|approved|signed|cancelled|rolled off|new\s+tool|seat|licenses?|quota|%|->|→)\b/i;

const RESTATEMENT_PATTERNS: RegExp[] = [
  // "increased headcount budget", "increased events budget", "higher spend", "updated number", etc.
  /^(?:slightly\s+|further\s+)?(?:increased|decreased|higher|lower|raised|reduced|cut|bumped|updated|revised|adjusted|changed|modified|moved|reforecasted|re-forecasted)\s+(?:[\w&-]+\s+){0,3}(?:budget|spend|spending|cost|costs|expense|expenses|fee|fees|number|numbers|amount|amounts|forecast|plan|line|lines|item|items|figure|figures|total|estimate|allocation|up|down|more|less)(?:\s+(?:for|in)\s+(?:v\d+|round\s*\d+|fy\d+))?\.?$/i,
  // "budget went up", "cost increased", "line changed", "spend moved up", "number updated"
  /^(?:the\s+)?(?:[\w&-]+\s+){0,3}(?:budget|spend|spending|cost|costs|expense|expenses|fee|fees|number|numbers|amount|amounts|forecast|plan|line|lines|item|figure|total|estimate)\s+(?:went\s+up|went\s+down|increased|decreased|changed|moved\s+up|moved\s+down|rose|fell|dropped|grew|updated|revised|adjusted|was\s+updated|was\s+revised|was\s+adjusted|was\s+changed)\.?$/i,
  // Standalone movement / generic update phrases
  /^(?:moved\s+up|moved\s+down|went\s+up|went\s+down|increased|decreased|higher|lower|updated|revised|adjusted|changed|no\s+reason|tbd|n\/a|none|see\s+sheet|per\s+update|as\s+discussed|budget\s+adjustment|budget\s+update|forecast\s+update|forecast\s+adjustment|misc\s+adjustment|minor\s+adjustment|cost\s+adjustment|spend\s+adjustment|round\s*\d+\s+update|v\d+\s+update)\.?$/i,
];

/**
 * Returns true when an owner string is a department, team, or generic role
 * rather than a named person.
 */
export function isDepartmentOnlyOwner(owner: string, pairDepartment?: string): boolean {
  const trimmed = owner.trim();
  if (!trimmed) return true;
  const low = trimmed.toLowerCase().replace(/\s+/g, " ");
  if (DEPARTMENT_OR_GENERIC_OWNERS.has(low)) return true;
  if (pairDepartment && low === pairDepartment.trim().toLowerCase()) return true;
  if (DEPARTMENT_SUFFIX_PATTERN.test(low)) return true;
  return false;
}

/**
 * Returns true when a reason merely restates the movement ("what") without
 * explaining the underlying driver ("why").
 */
export function isRestatementReason(reason: string): boolean {
  const trimmed = reason.trim();
  if (!trimmed) return true;
  if (CAUSAL_DETAIL_PATTERN.test(trimmed)) return false;
  return RESTATEMENT_PATTERNS.some((pattern) => pattern.test(trimmed));
}

function recordMatchesPair(record: AttributionSourceRecord, pair: AlignedLinePair): boolean {
  // 1. Match by stable line ID if provided
  if (record.targetLineId) {
    const targetId = record.targetLineId.trim().toLowerCase();
    const idA = pair.lineA?.id?.trim().toLowerCase();
    const idB = pair.lineB?.id?.trim().toLowerCase();
    if (targetId && (targetId === idA || targetId === idB)) {
      return true;
    }
  }

  // 2. Match by department + line name (exact or normalized)
  if (!record.targetLineName) return false;

  const pairDepts = new Set(
    [pair.department, pair.lineA?.department, pair.lineB?.department]
      .filter((d): d is string => Boolean(d))
      .map((d) => d.trim().toLowerCase())
  );

  if (record.targetDepartment) {
    if (!pairDepts.has(record.targetDepartment.trim().toLowerCase())) {
      return false;
    }
  }

  const targetRaw = record.targetLineName.trim().toLowerCase();
  const targetNorm = normalizeLineName(record.targetLineName);

  const pairNames = [pair.canonicalName, pair.lineA?.name, pair.lineB?.name].filter(
    (n): n is string => Boolean(n)
  );

  return pairNames.some(
    (n) => n.trim().toLowerCase() === targetRaw || normalizeLineName(n) === targetNorm
  );
}

interface ValidatedRecord {
  record: AttributionSourceRecord;
  validOwner?: string;
  validReason?: string;
}

/**
 * Enforce every attribution rule from Aleph's references/attribution-rules.md:
 * 1. Reject proximity-only notes
 * 2. Reject prior-round carryover explanations
 * 3. Reject restatements ("what" without "why")
 * 4. Reject department-only owners (must be a named person)
 * 5. Trust precedence: change_log > cell_comment > email_message > prior_resolution
 * 6. Partial attribution matrix: attributed | owner_without_reason | unowned | unexplained
 */
export function evaluateAttributions(
  pairs: AlignedLinePair[],
  attributions: AttributionSourceRecord[]
): Map<string, AttributionEvaluation> {
  const result = new Map<string, AttributionEvaluation>();

  for (const pair of pairs) {
    const matching = attributions
      .filter((rec) => recordMatchesPair(rec, pair))
      .sort((a, b) => {
        const rankDiff = SOURCE_TRUST_RANK[a.sourceType] - SOURCE_TRUST_RANK[b.sourceType];
        if (rankDiff !== 0) return rankDiff;
        return a.id.localeCompare(b.id);
      });

    const rejectedSources: RejectedAttribution[] = [];
    const validated: ValidatedRecord[] = [];

    for (const rec of matching) {
      // Hard rule 1: Proximity is never attribution
      if (rec.isProximityOnly === true) {
        rejectedSources.push({
          sourceRef: rec.sourceRef,
          owner: rec.owner,
          reason: rec.reason,
          rejectionCode: "proximity_only",
          explanation: `Rejected (${rec.sourceRef}): neighbor or tab-level proximity note cannot explain a specific line.`,
        });
        continue;
      }

      // Hard rule 2: Prior-round pattern cannot carry forward to a new round
      if (rec.fromPriorRound === true) {
        rejectedSources.push({
          sourceRef: rec.sourceRef,
          owner: rec.owner,
          reason: rec.reason,
          rejectionCode: "prior_round_carryover",
          explanation: `Rejected (${rec.sourceRef}): explanation from a prior budget round cannot carry forward to this round's movement.`,
        });
        continue;
      }

      // Hard rule 3 & 4: Validate owner (named person) and reason (not a restatement)
      let validOwner: string | undefined;
      const rawOwner = rec.owner?.trim();
      if (!rawOwner) {
        rejectedSources.push({
          sourceRef: rec.sourceRef,
          owner: rec.owner,
          reason: rec.reason,
          rejectionCode: "missing_owner",
          explanation: `Incomplete (${rec.sourceRef}): no named person attached as owner.`,
        });
      } else if (isDepartmentOnlyOwner(rawOwner, pair.department)) {
        rejectedSources.push({
          sourceRef: rec.sourceRef,
          owner: rawOwner,
          reason: rec.reason,
          rejectionCode: "department_not_person",
          explanation: `Rejected owner "${rawOwner}" (${rec.sourceRef}): a department or team is not an owner; a named person is required.`,
        });
      } else {
        validOwner = rawOwner;
      }

      let validReason: string | undefined;
      const rawReason = rec.reason?.trim();
      if (!rawReason) {
        rejectedSources.push({
          sourceRef: rec.sourceRef,
          owner: rec.owner,
          reason: rec.reason,
          rejectionCode: "missing_reason",
          explanation: `Incomplete (${rec.sourceRef}): no stated reason provided.`,
        });
      } else if (isRestatementReason(rawReason)) {
        rejectedSources.push({
          sourceRef: rec.sourceRef,
          owner: rec.owner,
          reason: rawReason,
          rejectionCode: "restatement",
          explanation: `Rejected reason "${rawReason}" (${rec.sourceRef}): restates the movement without explaining why it moved.`,
        });
      } else {
        validReason = rawReason;
      }

      if (validOwner || validReason) {
        validated.push({ record: rec, validOwner, validReason });
      }
    }

    // Also flag any raw tabNote attached directly to the budget line if not already rejected
    const lineTabNote = pair.lineB?.tabNote?.trim() || pair.lineA?.tabNote?.trim();
    if (
      lineTabNote &&
      !rejectedSources.some(
        (r) => r.rejectionCode === "proximity_only" && r.reason?.trim() === lineTabNote
      )
    ) {
      rejectedSources.push({
        sourceRef: "Line tabNote (proximity)",
        reason: lineTabNote,
        rejectionCode: "proximity_only",
        explanation:
          "Rejected: tab-level or neighboring note attached to sheet is proximity only and not valid attribution.",
      });
    }

    // Select best attribution obeying trust precedence (validated is already sorted by trust)
    const complete = validated.find((v) => v.validOwner && v.validReason);
    if (complete) {
      result.set(pair.pairId, {
        status: "attributed",
        owner: complete.validOwner,
        reason: complete.validReason,
        sourceRef: complete.record.sourceRef,
        rejectedSources,
      });
      continue;
    }

    const bestOwnerEntry = validated.find((v) => v.validOwner);
    const bestReasonEntry = validated.find((v) => v.validReason);

    if (bestOwnerEntry && bestReasonEntry) {
      const refs =
        bestOwnerEntry.record.sourceRef === bestReasonEntry.record.sourceRef
          ? bestOwnerEntry.record.sourceRef
          : `${bestOwnerEntry.record.sourceRef}; ${bestReasonEntry.record.sourceRef}`;
      result.set(pair.pairId, {
        status: "attributed",
        owner: bestOwnerEntry.validOwner,
        reason: bestReasonEntry.validReason,
        sourceRef: refs,
        rejectedSources,
      });
    } else if (bestOwnerEntry) {
      result.set(pair.pairId, {
        status: "owner_without_reason",
        owner: bestOwnerEntry.validOwner,
        reason: undefined,
        sourceRef: bestOwnerEntry.record.sourceRef,
        rejectedSources,
      });
    } else if (bestReasonEntry) {
      result.set(pair.pairId, {
        status: "unowned",
        owner: undefined,
        reason: bestReasonEntry.validReason,
        sourceRef: bestReasonEntry.record.sourceRef,
        rejectedSources,
      });
    } else {
      result.set(pair.pairId, {
        status: "unexplained",
        owner: undefined,
        reason: undefined,
        sourceRef: undefined,
        rejectedSources,
      });
    }
  }

  return result;
}

function findMatchingDriver(
  prior: PriorOpenItem,
  drivers: BridgeDriver[]
): BridgeDriver | undefined {
  const targetDept = prior.department.trim().toLowerCase();
  const targetRaw = prior.lineName.trim().toLowerCase();
  const targetNorm = normalizeLineName(prior.lineName);

  return drivers.find(
    (d) =>
      d.department.trim().toLowerCase() === targetDept &&
      (d.lineName.trim().toLowerCase() === targetRaw || normalizeLineName(d.lineName) === targetNorm)
  );
}

/**
 * Carry forward open items from the prior digest round:
 * - Resolved: line now has valid attribution (names the reason)
 * - Stale: line moved again (|lineDelta| > 0) and is STILL unattributed -> escalate = true
 * - Still open: line did not move again and remains unattributed -> escalate = (roundsOpen >= 3)
 */
export function carryForwardOpenItems(
  priorItems: PriorOpenItem[] | undefined,
  drivers: BridgeDriver[],
  versionNameB: string
): CarriedOpenItem[] {
  if (!priorItems || priorItems.length === 0) return [];

  const carried: CarriedOpenItem[] = [];

  for (const prior of priorItems) {
    const driver = findMatchingDriver(prior, drivers);

    if (driver && driver.attributionStatus === "attributed") {
      const amount = Math.abs(driver.metricImpact !== 0 ? driver.metricImpact : prior.priorDelta);
      carried.push({
        department: prior.department,
        lineName: driver.lineName,
        amount,
        status: "resolved",
        roundsOpen: prior.roundsOpen,
        escalate: false,
        detail: `Reason attached (${driver.owner ?? "owner"}): ${driver.reason ?? "[unknown]"}`,
      });
      continue;
    }

    const roundsOpen = prior.roundsOpen + 1;

    if (driver && Math.abs(driver.lineDelta) > 0) {
      const amount = Math.abs(driver.metricImpact !== 0 ? driver.metricImpact : prior.priorDelta);
      const processNote =
        roundsOpen >= 3
          ? " — still open after 3+ rounds (process problem, escalate by name)"
          : " — escalate by name";
      carried.push({
        department: prior.department,
        lineName: driver.lineName,
        amount,
        status: "stale",
        roundsOpen,
        escalate: true,
        detail: `Moved again in ${versionNameB} with no valid attribution (round ${roundsOpen})${processNote}`,
      });
      continue;
    }

    const escalate = roundsOpen >= 3;
    const detail = escalate
      ? `Unexplained for ${roundsOpen} rounds — process problem, escalate by name`
      : `Unexplained for ${roundsOpen} rounds`;

    carried.push({
      department: prior.department,
      lineName: driver?.lineName ?? prior.lineName,
      amount: Math.abs(prior.priorDelta),
      status: "still_open",
      roundsOpen,
      escalate,
      detail,
    });
  }

  return carried;
}
