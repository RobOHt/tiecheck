export type ExcelErrorCode =
  | "#REF!"
  | "#DIV/0!"
  | "#VALUE!"
  | "#N/A"
  | "#NAME?"
  | "#NUM!"
  | "#CYCLE!";

export type CellValue = number | string | boolean | null;

export type CellProvenance = "input" | "formula_same_tab" | "formula_cross_tab" | "label" | "error" | "empty";

export interface CellRecord {
  address: string; // e.g., "C14"
  row: number; // 1-indexed
  col: number; // 1-indexed
  formula?: string; // without leading "=", e.g., "SUM(C6:C11)"
  cachedValue: CellValue; // value read from data_only=True (may be null/stale)
  computedValue?: CellValue; // recomputed by TieCheck's deterministic evaluator
  error?: ExcelErrorCode;
  numberFormat?: string; // e.g., "$#,##0;($#,##0)", "0.0%"
  comment?: string;
  provenance?: CellProvenance;
}

export interface SheetModel {
  name: string;
  maxRow: number;
  maxCol: number;
  cells: Record<string, CellRecord>; // keyed by uppercase A1 address
  hiddenRows: number[]; // 1-indexed
  hiddenCols: number[]; // 1-indexed
}

export interface WorkbookModel {
  fileName: string;
  sourceKind: "xlsx" | "xlsm" | "csv";
  periodLabel?: string;
  sheets: SheetModel[];
  hasFormulas: boolean;
  missingCachedValuesCount: number;
  staleCachedValuesCount: number;
}

/* ===========================
 * Model Sanity-Checker Types
 * (Aleph model-sanity-checker v1.0.0)
 * =========================== */

export type SanityCategory =
  | "Formula integrity"
  | "Buried hardcodes"
  | "Ties & totals"
  | "Cross-tab consistency"
  | "Hygiene";

export type SanitySeverity = "wrong_now" | "fragile";

export type SanityCheckId =
  | "error_value"
  | "pattern_break"
  | "wrong_anchor"
  | "off_by_one_sum"
  | "buried_hardcode"
  | "magic_number"
  | "assumption_bypass"
  | "stale_cache"
  | "subtotal_mismatch"
  | "cross_tab_tie"
  | "percent_row_mismatch"
  | "row_col_grid_mismatch"
  | "duplicated_assumption"
  | "period_alignment"
  | "unit_mismatch"
  | "stated_vs_used"
  | "hidden_live_value"
  | "stale_label"
  | "sign_flip"
  | "external_link";

export interface SanityFinding {
  id: string;
  category: SanityCategory;
  checkId: SanityCheckId;
  severity: SanitySeverity;
  sheet: string;
  cell: string; // e.g., "E14" or "C11:C17"
  location: string; // e.g., "Summary P&L!E14"
  issue: string;
  fix: string;
  evidence?: {
    formula?: string;
    expectedPattern?: string;
    cachedValue?: CellValue;
    computedValue?: CellValue;
    neighborSample?: string[];
  };
}

export type CategoryState = "clean" | "findings" | "not_assessable";

export interface CategoryStatus {
  category: SanityCategory;
  state: CategoryState;
  findingCount: number;
  reason?: string;
}

export type SanityVerdictCode =
  | "clean"
  | "sendable_after_fixes"
  | "dont_send"
  | "limited_pass";

export interface SanityReport {
  modelName: string;
  tabs: string[];
  periodCovered: string;
  sourceKind: "xlsx" | "xlsm" | "csv";
  verdict: SanityVerdictCode;
  verdictLabel: string;
  verdictRationale: string;
  findings: SanityFinding[];
  categoryStatuses: CategoryStatus[];
  reviewedClean: SanityCategory[];
  fixFirst: SanityFinding[];
  whatPassCantSee: string[];
  markdown: string;
  stats: {
    wrongNow: number;
    fragile: number;
    totalCells: number;
    formulaCells: number;
    staleCacheCells: number;
    missingCacheCells: number;
  };
}

/* ===========================
 * Budget Change Digest Types
 * (Aleph budget-change-digest v1.0.0)
 * =========================== */

export type LineKind = "revenue" | "cogs" | "opex" | "other_income" | "other_expense";

export interface BudgetLine {
  id?: string; // stable account code or line ID, e.g., "GL-6100"
  department: string;
  name: string;
  kind: LineKind;
  amount: number; // positive dollars
  comment?: string; // cell/row comment
  tabNote?: string; // tab-level or neighbor note (proximity trap!)
}

export interface BudgetVersion {
  versionName: string; // e.g., "v3"
  asOfDate: string;
  lines: BudgetLine[];
}

export interface AttributionSourceRecord {
  id: string;
  sourceType: "change_log" | "cell_comment" | "email_message" | "prior_resolution";
  targetLineId?: string;
  targetDepartment?: string;
  targetLineName?: string;
  owner?: string; // must be a named person, NOT a department
  reason?: string;
  sourceRef: string; // e.g., "Change log row 4" or "Slack #budget-fy27 (Nov 12)"
  fromPriorRound?: boolean;
  isProximityOnly?: boolean;
}

export interface PriorOpenItem {
  department: string;
  lineName: string;
  priorDelta: number; // metric-signed or raw line delta
  roundsOpen: number;
  priorDigestDate: string;
}

export interface BudgetDigestInput {
  versionA: BudgetVersion;
  versionB: BudgetVersion;
  keyMetric: "EBITDA" | "Operating Income" | "Total OpEx";
  attributions: AttributionSourceRecord[];
  priorOpenItems?: PriorOpenItem[];
  priorDigestDate?: string;
  /** Default 0.10 (10%) */
  relativeMateriality?: number;
  /** Default 0.005 (0.5% of total budget) */
  absoluteMaterialityRatio?: number;
  /** Default 0.15 (15% max residual share of total movement) */
  maxResidualShare?: number;
  /** Confirmed human overrides for Tier-4 proposed renames (map of keyA -> keyB) */
  confirmedRenames?: Record<string, string>;
}

export type AlignmentTier =
  | "tier1_stable_key"
  | "tier2_exact_name"
  | "tier3_normalized_name"
  | "tier4_proposed_rename"
  | "added"
  | "removed";

export interface AlignedLinePair {
  pairId: string;
  tier: AlignmentTier;
  department: string;
  lineA?: BudgetLine;
  lineB?: BudgetLine;
  canonicalName: string;
  kind: LineKind;
  amountA: number;
  amountB: number;
  lineDelta: number; // B - A
  metricImpact: number; // signed from keyMetric POV (+ improves EBITDA, - hurts EBITDA)
  pctChange: number | null;
  isStructuralRename: boolean;
  needsConfirmation: boolean;
  note?: string;
}

export interface AlignmentResult {
  pairs: AlignedLinePair[];
  alignedCount: number;
  totalUniqueCount: number;
  renamedCount: number;
  proposedRenameCount: number;
  addedCount: number;
  removedCount: number;
  unmatchedCount: number;
  unmatchedRate: number;
  restructureStop: boolean;
  restructureReason?: string;
}

export type AttributionStatus =
  | "attributed"
  | "owner_without_reason"
  | "unowned"
  | "unexplained";

export interface RejectedAttribution {
  sourceRef: string;
  owner?: string;
  reason?: string;
  rejectionCode:
    | "proximity_only"
    | "restatement"
    | "department_not_person"
    | "prior_round_carryover"
    | "missing_reason"
    | "missing_owner";
  explanation: string;
}

export interface BridgeDriver {
  pairId: string;
  department: string;
  lineName: string;
  tier: AlignmentTier;
  amountA: number;
  amountB: number;
  lineDelta: number;
  metricImpact: number;
  pctChange: number | null;
  isMaterial: boolean;
  attributionStatus: AttributionStatus;
  owner?: string;
  reason?: string;
  sourceRef?: string;
  rejectedSources: RejectedAttribution[];
}

export interface DepartmentSummaryRow {
  department: string;
  versionA: number;
  versionB: number;
  delta: number; // line spend/revenue delta B - A
  metricImpact: number;
  direction: "up" | "down" | "flat";
  attributedCount: number;
  unexplainedCount: number;
}

export type OpenItemCarryStatus = "resolved" | "still_open" | "stale";

export interface CarriedOpenItem {
  department: string;
  lineName: string;
  amount: number;
  status: OpenItemCarryStatus;
  roundsOpen: number;
  escalate: boolean;
  detail: string;
}

export interface BudgetDigestReport {
  keyMetric: string;
  signConvention: string;
  versionAName: string;
  versionBName: string;
  metricA: number;
  metricB: number;
  revenueA: number;
  revenueB: number;
  marginA: number | null; // e.g., 0.209 -> 20.9%
  marginB: number | null;
  netMovement: number;
  marginDeltaPts: number | null;
  alignment: AlignmentResult;
  structuralRenames: AlignedLinePair[];
  proposedRenames: AlignedLinePair[];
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
  noAttributionSourceSupplied: boolean;
  openItems: CarriedOpenItem[];
  priorDigestDate?: string;
  topThreeShareOfNet: number;
  markdown: string;
}

/* ===========================
 * Eval Suite & MCP Types
 * =========================== */

export type EvalTrack = "model-sanity-checker" | "budget-change-digest";
export type EvalEngineMode = "values_positional" | "permissive_unverified" | "tiecheck";

export interface EvalCaseDefinition {
  id: string;
  track: EvalTrack;
  category: string;
  title: string;
  specRule: string;
  run: (mode: EvalEngineMode) => { passed: boolean; observed: string; expected: string };
}

export interface EvalCaseOutcome {
  id: string;
  track: EvalTrack;
  category: string;
  title: string;
  specRule: string;
  results: Record<EvalEngineMode, { passed: boolean; observed: string; expected: string }>;
}

export interface InvarianceRunSummary {
  runs: number;
  sanityIdenticalRuns: number;
  digestIdenticalRuns: number;
  allBridgesTieToZero: boolean;
  findingFingerprint: string;
  bridgeFingerprint: string;
}

export interface EvalSuiteSummary {
  totalCases: number;
  byMode: Record<
    EvalEngineMode,
    {
      label: string;
      passed: number;
      failed: number;
      passRate: number;
      sanityPassed: number;
      sanityTotal: number;
      digestPassed: number;
      digestTotal: number;
    }
  >;
  outcomes: EvalCaseOutcome[];
  invariance: InvarianceRunSummary;
  durationMs: number;
}
