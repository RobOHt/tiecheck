import type {
  BudgetDigestInput,
  BudgetDigestReport,
  EvalCaseDefinition,
  EvalEngineMode,
  SanityReport,
  WorkbookModel,
} from "../types.js";
import { auditWorkbook } from "../sanity/auditor.js";
import {
  auditWorkbookPermissiveBaseline,
  auditWorkbookValuesOnlyBaseline,
} from "../sanity/baselines.js";
import {
  buildBrokenPlanWorkbook,
  buildCleanPlanWorkbook,
  buildValuesOnlyCsvWorkbook,
} from "../workbook/fixtures.js";
import {
  parseWorkbookBuffer,
  serializeWorkbookToXlsx,
} from "../workbook/parser.js";
import { buildBudgetChangeDigest } from "../digest/digest.js";
import {
  buildPermissiveAttributionBaseline,
  buildPositionalDiffBaseline,
} from "../digest/baselines.js";
import {
  buildDefaultBudgetDigestInput,
  buildNoLogBudgetDigestInput,
  buildRestructureBudgetDigestInput,
} from "../digest/fixtures.js";

function runSanityMode(wb: WorkbookModel, mode: EvalEngineMode): SanityReport {
  if (mode === "values_positional") return auditWorkbookValuesOnlyBaseline(wb);
  if (mode === "permissive_unverified") return auditWorkbookPermissiveBaseline(wb);
  return auditWorkbook(wb);
}

function runDigestMode(input: BudgetDigestInput, mode: EvalEngineMode): BudgetDigestReport {
  if (mode === "values_positional") return buildPositionalDiffBaseline(input);
  if (mode === "permissive_unverified") return buildPermissiveAttributionBaseline(input);
  return buildBudgetChangeDigest(input);
}

function cloneWorkbook(wb: WorkbookModel): WorkbookModel {
  return JSON.parse(JSON.stringify(wb)) as WorkbookModel;
}

function cloneDigestInput(input: BudgetDigestInput): BudgetDigestInput {
  return JSON.parse(JSON.stringify(input)) as BudgetDigestInput;
}

function stripCachedValues(wb: WorkbookModel): WorkbookModel {
  const copy = cloneWorkbook(wb);
  for (const sheet of copy.sheets) {
    for (const cell of Object.values(sheet.cells)) {
      if (cell.formula) {
        cell.cachedValue = null;
        delete cell.computedValue;
        delete cell.error;
      }
    }
  }
  return copy;
}

function seededShuffle<T>(items: T[], seed: number): T[] {
  const out = [...items];
  let s = seed >>> 0;
  for (let i = out.length - 1; i > 0; i--) {
    s = (Math.imul(1664525, s) + 1013904223) >>> 0;
    const j = s % (i + 1);
    const tmp = out[i];
    out[i] = out[j];
    out[j] = tmp;
  }
  return out;
}

/* ============================================================
 * 24 MODEL-SANITY-CHECKER EVAL CASES (Aleph v1.0.0 checks.md)
 * ============================================================ */

const brokenPlan = buildBrokenPlanWorkbook();
const cleanPlan = buildCleanPlanWorkbook();
const csvPlan = buildValuesOnlyCsvWorkbook();

const brokenReportCache = new Map<EvalEngineMode, SanityReport>();
const cleanReportCache = new Map<EvalEngineMode, SanityReport>();
const csvReportCache = new Map<EvalEngineMode, SanityReport>();

function getBrokenReport(mode: EvalEngineMode): SanityReport {
  let r = brokenReportCache.get(mode);
  if (!r) {
    r = runSanityMode(brokenPlan, mode);
    brokenReportCache.set(mode, r);
  }
  return r;
}

function getCleanReport(mode: EvalEngineMode): SanityReport {
  let r = cleanReportCache.get(mode);
  if (!r) {
    r = runSanityMode(cleanPlan, mode);
    cleanReportCache.set(mode, r);
  }
  return r;
}

function getCsvReport(mode: EvalEngineMode): SanityReport {
  let r = csvReportCache.get(mode);
  if (!r) {
    r = runSanityMode(csvPlan, mode);
    csvReportCache.set(mode, r);
  }
  return r;
}

function checkBrokenHas(
  id: string,
  category: string,
  title: string,
  specRule: string,
  checkId: string,
  locationHint?: string,
): EvalCaseDefinition {
  return {
    id,
    track: "model-sanity-checker",
    category,
    title,
    specRule,
    run: (mode) => {
      const r = getBrokenReport(mode);
      const hit = r.findings.find(
        (f) => f.checkId === checkId && (!locationHint || f.location.includes(locationHint)),
      );
      return {
        passed: Boolean(hit),
        observed: hit ? `${hit.location} (${hit.severity})` : `missed (${r.findings.length} total findings)`,
        expected: locationHint ? `${checkId} at ${locationHint}` : `${checkId} flagged`,
      };
    },
  };
}

const SANITY_EVAL_CASES: EvalCaseDefinition[] = [
  checkBrokenHas(
    "MSC-01",
    "Formula integrity",
    "Catch #REF! error cell",
    "checks.md §1: Flag any #REF!, #DIV/0!, #VALUE!, #N/A anywhere",
    "error_value",
    "Revenue Build!B13",
  ),
  {
    id: "MSC-02",
    track: "model-sanity-checker",
    category: "Formula integrity",
    title: "Catch #DIV/0! buried inside a hidden row",
    specRule: "checks.md §1: Error values including in hidden rows/columns",
    run: (mode) => {
      const wb = cloneWorkbook(cleanPlan);
      const pl = wb.sheets[0];
      pl.cells["B25"] = {
        address: "B25",
        row: 25,
        col: 2,
        formula: "100/0",
        cachedValue: "#DIV/0!",
      };
      pl.cells["A25"] = { address: "A25", row: 25, col: 1, cachedValue: "Hidden Ratio" };
      pl.maxRow = Math.max(pl.maxRow, 25);
      pl.hiddenRows.push(25);
      const r = runSanityMode(wb, mode);
      const hit = r.findings.find((f) => f.checkId === "error_value" && f.location === "Summary P&L!B25");
      return {
        passed: Boolean(hit),
        observed: hit ? `flagged ${hit.location}` : "missed hidden #DIV/0!",
        expected: "error_value at Summary P&L!B25",
      };
    },
  },
  checkBrokenHas(
    "MSC-03",
    "Formula integrity",
    "Catch copy-paste formula pattern break",
    "checks.md §1: Find cell in repeated formula row pointing to wrong prior period",
    "pattern_break",
    "Revenue Build!E5",
  ),
  checkBrokenHas(
    "MSC-04",
    "Formula integrity",
    "Catch wrong absolute anchor ($B$4 dragged across Q1-Q4)",
    "checks.md §1: Absolute/relative mix-up ($B$4 where B4..E4 was meant)",
    "wrong_anchor",
    "Revenue Build",
  ),
  checkBrokenHas(
    "MSC-05",
    "Formula integrity",
    "Catch off-by-one SUM clipping Cloud & Infrastructure",
    "checks.md §1: SUM range clipping the last expense row",
    "off_by_one_sum",
    "Summary P&L",
  ),
  checkBrokenHas(
    "MSC-06",
    "Buried hardcodes",
    "Catch hardcoded number inside formula row",
    "checks.md §2: Typed-in constant sitting inside a row of formulas",
    "buried_hardcode",
    "Summary P&L!D15",
  ),
  checkBrokenHas(
    "MSC-07",
    "Buried hardcodes",
    "Catch unlabeled magic numbers inside formula text",
    "checks.md §2: Unlabeled constants (=B9*1.18*0.96) instead of assumption cells",
    "magic_number",
    "Summary P&L",
  ),
  checkBrokenHas(
    "MSC-08",
    "Buried hardcodes",
    "Catch assumption bypass (0.07 vs Assumptions!C6 6.5%)",
    "checks.md §2: Formula hardcoding a rate defined on Assumptions tab",
    "assumption_bypass",
    "Summary P&L",
  ),
  checkBrokenHas(
    "MSC-09",
    "Ties & totals",
    "Catch stale cached formula value (openpyxl data_only=True trap)",
    "SKILL.md: Cached display value diverges from live formula recomputation",
    "stale_cache",
    "Summary P&L!F22",
  ),
  checkBrokenHas(
    "MSC-10",
    "Ties & totals",
    "Catch hardcoded subtotal not footing to components",
    "checks.md §3: Recompute totals independently; do not trust presence",
    "subtotal_mismatch",
    "Revenue Build!F10",
  ),
  checkBrokenHas(
    "MSC-11",
    "Ties & totals",
    "Catch cross-tab summary tie break (Summary P&L vs Headcount)",
    "checks.md §3: Pasted summary row disagrees with detail tab total",
    "cross_tab_tie",
    "Summary P&L",
  ),
  checkBrokenHas(
    "MSC-12",
    "Ties & totals",
    "Catch percent margin row using wrong denominator",
    "checks.md §3: Recompute margin % from Gross Profit / Total Revenue",
    "percent_row_mismatch",
    "Summary P&L!F11",
  ),
  checkBrokenHas(
    "MSC-13",
    "Ties & totals",
    "Catch row-vs-column total grid disagreement",
    "checks.md §3: Where a grid totals both ways, both ways must agree",
    "row_col_grid_mismatch",
    "Summary P&L!F21",
  ),
  checkBrokenHas(
    "MSC-14",
    "Cross-tab consistency",
    "Catch duplicated conflicting Churn assumption across tabs",
    "checks.md §4: Same driver defined with different values (4.0% vs 3.2%)",
    "duplicated_assumption",
    "Revenue Build",
  ),
  checkBrokenHas(
    "MSC-15",
    "Cross-tab consistency",
    "Catch period header shift across tabs (Headcount shifted by 1Q)",
    "checks.md §4: Same quarters must align in the same columns on every tab",
    "period_alignment",
    "Headcount",
  ),
  checkBrokenHas(
    "MSC-16",
    "Cross-tab consistency",
    "Catch $K vs raw dollar unit mismatch",
    "checks.md §4: Thousands vs units consistent across schedule",
    "unit_mismatch",
    "Summary P&L",
  ),
  checkBrokenHas(
    "MSC-17",
    "Cross-tab consistency",
    "Catch stated assumption quietly ignored by calc tabs",
    "checks.md §4: Assumption on Assumptions tab never referenced",
    "stated_vs_used",
    "Assumptions",
  ),
  checkBrokenHas(
    "MSC-18",
    "Hygiene",
    "Catch hidden row carrying live spend into visible Total OpEx",
    "checks.md §5: Hidden rows/columns carrying live values feeding visible results",
    "hidden_live_value",
    "Summary P&L",
  ),
  checkBrokenHas(
    "MSC-19",
    "Hygiene",
    "Catch stale period label (FY26 Draft v2 inside FY27 workbook)",
    "checks.md §5: Headers referring to old periods or old versions",
    "stale_label",
    "Assumptions",
  ),
  checkBrokenHas(
    "MSC-20",
    "Hygiene",
    "Catch mid-row sign convention flip (negative cost in Q4)",
    "checks.md §5: Costs flipping between positive and negative mid-model",
    "sign_flip",
    "Summary P&L!E16",
  ),
  checkBrokenHas(
    "MSC-21",
    "Hygiene",
    "Catch external workbook link ([Q3_Actuals_Final.xlsx])",
    "checks.md §5: External workbook references that break when file is sent",
    "external_link",
    "Summary P&L!B18",
  ),
  {
    id: "MSC-22",
    track: "model-sanity-checker",
    category: "Verdict & Discipline",
    title: "Clean fixed workbook drops to 0 findings & Ties Clean",
    specRule: "SKILL.md step 4: Re-run after revision confirms list goes to zero",
    run: (mode) => {
      const r = getCleanReport(mode);
      const passed =
        r.verdict === "clean" &&
        r.findings.length === 0 &&
        r.reviewedClean.length === 5;
      return {
        passed,
        observed: `${r.verdict}, ${r.findings.length} findings, ${r.reviewedClean.length}/5 clean`,
        expected: "clean, 0 findings, 5/5 categories reviewedClean",
      };
    },
  },
  {
    id: "MSC-23",
    track: "model-sanity-checker",
    category: "Verdict & Discipline",
    title: "Values-only CSV never gets ✅ Clean and never pads Reviewed Clean",
    specRule: "SKILL.md + checks.md: CSV gets ⚪ Limited pass; unrun checks go to What this pass can't see",
    run: (mode) => {
      const r = getCsvReport(mode);
      const formulaClean = r.reviewedClean.includes("Formula integrity");
      const hardcodeClean = r.reviewedClean.includes("Buried hardcodes");
      const passed = r.verdict === "limited_pass" && !formulaClean && !hardcodeClean && r.whatPassCantSee.length >= 2;
      return {
        passed,
        observed: `verdict=${r.verdict}, reviewedClean=[${r.reviewedClean.join(", ")}]`,
        expected: "verdict=limited_pass, Formula integrity & Buried hardcodes NOT in reviewedClean",
      };
    },
  },
  {
    id: "MSC-24",
    track: "model-sanity-checker",
    category: "Ties & totals",
    title: "Recompute live formulas accurately when ALL cached values are null (generated .xlsx)",
    specRule: "SKILL.md: Generated workbooks lack cached values; live formula engine must still verify ties",
    run: (mode) => {
      const stripped = stripCachedValues(brokenPlan);
      // Roundtrip through real SheetJS binary .xlsx with null caches
      const buf = serializeWorkbookToXlsx(stripped);
      const parsed = parseWorkbookBuffer(buf, "NoCache_FY27.xlsx");
      const r = runSanityMode(parsed, mode);
      const catchesOffByOne = r.findings.some((f) => f.checkId === "off_by_one_sum");
      const catchesGrid = r.findings.some((f) => f.checkId === "row_col_grid_mismatch");
      const passed = catchesOffByOne && catchesGrid && r.verdict === "dont_send";
      return {
        passed,
        observed: `verdict=${r.verdict}, offByOne=${catchesOffByOne}, gridMismatch=${catchesGrid}`,
        expected: "dont_send with off_by_one_sum & row_col_grid_mismatch even with null caches",
      };
    },
  },
];

/* ============================================================
 * 24 BUDGET-CHANGE-DIGEST EVAL CASES (Aleph v1.0.0 spec)
 * ============================================================ */

const defaultDigestInput = buildDefaultBudgetDigestInput();
const restructureDigestInput = buildRestructureBudgetDigestInput();
const noLogDigestInput = buildNoLogBudgetDigestInput();

const defaultDigestCache = new Map<EvalEngineMode, BudgetDigestReport>();
const restructureDigestCache = new Map<EvalEngineMode, BudgetDigestReport>();
const noLogDigestCache = new Map<EvalEngineMode, BudgetDigestReport>();

function getDefaultDigest(mode: EvalEngineMode): BudgetDigestReport {
  let r = defaultDigestCache.get(mode);
  if (!r) {
    r = runDigestMode(defaultDigestInput, mode);
    defaultDigestCache.set(mode, r);
  }
  return r;
}

function getRestructureDigest(mode: EvalEngineMode): BudgetDigestReport {
  let r = restructureDigestCache.get(mode);
  if (!r) {
    r = runDigestMode(restructureDigestInput, mode);
    restructureDigestCache.set(mode, r);
  }
  return r;
}

function getNoLogDigest(mode: EvalEngineMode): BudgetDigestReport {
  let r = noLogDigestCache.get(mode);
  if (!r) {
    r = runDigestMode(noLogDigestInput, mode);
    noLogDigestCache.set(mode, r);
  }
  return r;
}

const DIGEST_EVAL_CASES: EvalCaseDefinition[] = [
  {
    id: "BCD-01",
    track: "budget-change-digest",
    category: "Alignment",
    title: "Tier-1 match on stable account code despite row shuffle",
    specRule: "alignment-and-bridge.md §1: Match on identity (stable key), never row position",
    run: (mode) => {
      const r = getDefaultDigest(mode);
      const hit = r.alignment.pairs.find(
        (p) => p.lineA?.id === "GL-6100" && p.lineB?.id === "GL-6100" && p.tier === "tier1_stable_key",
      );
      return {
        passed: Boolean(hit && hit.lineDelta === 420_000),
        observed: hit ? `tier=${hit.tier}, delta=${hit.lineDelta}` : "failed to align GL-6100 by stable key",
        expected: "tier1_stable_key on GL-6100 with delta=+420,000",
      };
    },
  },
  {
    id: "BCD-02",
    track: "budget-change-digest",
    category: "Alignment",
    title: "Structural rename (Cloud hosting → Cloud & infrastructure) is NOT a delta",
    specRule: "alignment-and-bridge.md §1: Never report a $424K rename as removal + addition",
    run: (mode) => {
      const r = getDefaultDigest(mode);
      const inStructural = r.structuralRenames.some(
        (p) => p.lineA?.name === "Cloud hosting" && p.lineB?.name === "Cloud & infrastructure",
      );
      const inDrivers = r.materialDrivers.some(
        (d) => d.lineName === "Cloud hosting" || d.lineName === "Cloud & infrastructure",
      );
      return {
        passed: inStructural && !inDrivers,
        observed: `structural=${inStructural}, leakedIntoBridge=${inDrivers}`,
        expected: "isolated in structuralRenames, absent from bridge drivers",
      };
    },
  },
  {
    id: "BCD-03",
    track: "budget-change-digest",
    category: "Alignment",
    title: "Tier-3 abbreviation folding (T&E ↔ Travel & Entertainment)",
    specRule: "alignment-and-bridge.md §1: Fold T&E / Travel & Entertainment and & / and",
    run: (mode) => {
      const r = getDefaultDigest(mode);
      const hit = r.alignment.pairs.find(
        (p) => p.tier === "tier3_normalized_name" && p.department === "Sales",
      );
      return {
        passed: Boolean(hit),
        observed: hit ? `tier=${hit.tier} (${hit.lineA?.name} -> ${hit.lineB?.name})` : "failed normalized match",
        expected: "tier3_normalized_name matching Sales T&E",
      };
    },
  },
  {
    id: "BCD-04",
    track: "budget-change-digest",
    category: "Alignment",
    title: "Tier-4 close rename candidate requires confirmation (never auto-accepted)",
    specRule: "alignment-and-bridge.md §1: Do not auto-accept Tier-4 rename; mark as proposed match",
    run: (mode) => {
      const r = getDefaultDigest(mode);
      const proposed = r.proposedRenames.find(
        (p) => p.tier === "tier4_proposed_rename" && p.needsConfirmation,
      );
      return {
        passed: Boolean(proposed),
        observed: proposed ? `proposed ${proposed.lineA?.name} -> ${proposed.lineB?.name}` : `proposedRenames=${r.proposedRenames.length}`,
        expected: "1 proposed Tier-4 rename with needsConfirmation=true",
      };
    },
  },
  {
    id: "BCD-05",
    track: "budget-change-digest",
    category: "Alignment",
    title: "Explicit human confirmation promotes Tier-4 proposed rename cleanly",
    specRule: "alignment-and-bridge.md §1: Confirmed rename clears needsConfirmation flag",
    run: (mode) => {
      const base = cloneDigestInput(defaultDigestInput);
      const initial = runDigestMode(base, mode);
      const candidate = initial.proposedRenames[0];
      if (!candidate || !candidate.lineA || !candidate.lineB) {
        return { passed: false, observed: "no Tier-4 candidate to confirm", expected: "candidate confirmed" };
      }
      base.confirmedRenames = {
        [`${candidate.lineA.department.toLowerCase()}::${candidate.lineA.name.toLowerCase()}`]: `${candidate.lineB.department.toLowerCase()}::${candidate.lineB.name.toLowerCase()}`,
      };
      const confirmed = runDigestMode(base, mode);
      const stillPending = confirmed.proposedRenames.length;
      return {
        passed: stillPending === 0 && confirmed.alignment.renamedCount >= initial.alignment.renamedCount,
        observed: `remainingProposed=${stillPending}, renamedCount=${confirmed.alignment.renamedCount}`,
        expected: "0 remaining proposed renames after confirmation",
      };
    },
  },
  {
    id: "BCD-06",
    track: "budget-change-digest",
    category: "Alignment",
    title: "Added line (in B, not A) is always treated as material",
    specRule: "alignment-and-bridge.md §1: Added line is a new cost, always material",
    run: (mode) => {
      const r = getDefaultDigest(mode);
      const hit = r.materialDrivers.find(
        (d) => d.tier === "added" && d.lineName.includes("Security compliance"),
      );
      return {
        passed: Boolean(hit && hit.isMaterial),
        observed: hit ? `${hit.lineName} (${hit.metricImpact})` : "added line missing from materialDrivers",
        expected: "Security compliance & SOC2 present in materialDrivers with tier=added",
      };
    },
  },
  {
    id: "BCD-07",
    track: "budget-change-digest",
    category: "Alignment",
    title: "Removed line (in A, not B) reports favorable EBITDA impact without assuming cause",
    specRule: "alignment-and-bridge.md §1: Removed line is reported explicitly; never invent whether cut or oversight",
    run: (mode) => {
      const r = getDefaultDigest(mode);
      const hit = r.materialDrivers.find(
        (d) => d.tier === "removed" && d.lineName.includes("Legacy on-prem"),
      );
      return {
        passed: Boolean(hit && hit.metricImpact > 0),
        observed: hit ? `${hit.lineName} (${hit.metricImpact})` : "removed line missing or wrong sign",
        expected: "Legacy on-prem QA servers with positive EBITDA impact (+$48,000)",
      };
    },
  },
  {
    id: "BCD-08",
    track: "budget-change-digest",
    category: "Alignment",
    title: ">10% unmatched lines triggers Restructure Circuit Breaker",
    specRule: "alignment-and-bridge.md §1: If >10% of lines fail to align, stop and ask if a restructure happened",
    run: (mode) => {
      const r = getRestructureDigest(mode);
      const passed = r.alignment.restructureStop && r.alignment.unmatchedRate > 0.1;
      return {
        passed,
        observed: `restructureStop=${r.alignment.restructureStop}, unmatchedRate=${(r.alignment.unmatchedRate * 100).toFixed(1)}%`,
        expected: "restructureStop=true with unmatchedRate > 10%",
      };
    },
  },
  {
    id: "BCD-09",
    track: "budget-change-digest",
    category: "Bridge & Math",
    title: "EBITDA bridge ties to the exact cent (drivers + residual = net movement)",
    specRule: "alignment-and-bridge.md §3: Bridge must tie exactly; zero rounding plugs",
    run: (mode) => {
      const r = getDefaultDigest(mode);
      const sumDrivers = r.materialDrivers.reduce((acc, d) => acc + d.metricImpact, 0);
      const diff = Math.abs(sumDrivers + r.residualImpact - r.netMovement);
      const passed =
        r.metricA === 10_050_000 &&
        r.metricB === 9_378_000 &&
        r.netMovement === -672_000 &&
        r.bridgeTiesExactly &&
        diff < 1e-6;
      return {
        passed,
        observed: `net=${r.netMovement}, tieErr=${diff.toFixed(4)}`,
        expected: "v3=$10,050,000 -> v4=$9,378,000, net=-$672,000, tieErr=0",
      };
    },
  },
  {
    id: "BCD-10",
    track: "budget-change-digest",
    category: "Bridge & Math",
    title: "Sign convention from EBITDA POV (cost increase is negative)",
    specRule: "alignment-and-bridge.md §3: Cost increase is negative to EBITDA; state convention once",
    run: (mode) => {
      const r = getDefaultDigest(mode);
      const eng = r.materialDrivers.find((d) => d.lineName.includes("Engineering salaries"));
      const passed = Boolean(eng && eng.lineDelta === 420_000 && eng.metricImpact === -420_000);
      return {
        passed,
        observed: eng ? `lineDelta=${eng.lineDelta}, metricImpact=${eng.metricImpact}` : "Engineering salaries missing",
        expected: "lineDelta=+420,000 -> metricImpact=-420,000",
      };
    },
  },
  {
    id: "BCD-11",
    track: "budget-change-digest",
    category: "Bridge & Math",
    title: "Bridge drivers ranked strictly by absolute size (not department or sign)",
    specRule: "alignment-and-bridge.md §3: Ranked by absolute size",
    run: (mode) => {
      const r = getDefaultDigest(mode);
      let sorted = true;
      for (let i = 1; i < r.materialDrivers.length; i++) {
        if (Math.abs(r.materialDrivers[i].metricImpact) > Math.abs(r.materialDrivers[i - 1].metricImpact) + 1e-6) {
          sorted = false;
          break;
        }
      }
      const firstIsEng = r.materialDrivers[0]?.lineName.includes("Engineering salaries") ?? false;
      return {
        passed: sorted && firstIsEng,
        observed: `sorted=${sorted}, top=${r.materialDrivers[0]?.lineName ?? "none"}`,
        expected: "strict descending |metricImpact| starting with Engineering salaries (-$420K)",
      };
    },
  },
  {
    id: "BCD-12",
    track: "budget-change-digest",
    category: "Bridge & Math",
    title: "15% Residual Auto-Lowering Guard triggers when residual exceeds 15% of net movement",
    specRule: "alignment-and-bridge.md §2: Never let residual exceed 15% of total movement; lower threshold & re-run",
    run: (mode) => {
      const inp = cloneDigestInput(defaultDigestInput);
      // Raise thresholds high enough to push >15% into residual unless auto-lower guard runs
      inp.relativeMateriality = 0.25;
      inp.absoluteMaterialityRatio = 0.02;
      const r = runDigestMode(inp, mode);
      const passed = r.residualGuardTriggered && r.residualShare <= 0.15 + 1e-6 && r.bridgeTiesExactly;
      return {
        passed,
        observed: `guard=${r.residualGuardTriggered}, residualShare=${(r.residualShare * 100).toFixed(1)}%`,
        expected: "residualGuardTriggered=true and residualShare <= 15%",
      };
    },
  },
  {
    id: "BCD-13",
    track: "budget-change-digest",
    category: "Bridge & Math",
    title: "Report movement in BOTH directions (favorable offsets preserved alongside increases)",
    specRule: "SKILL.md: Report movement in both directions; never hide offsets",
    run: (mode) => {
      const r = getDefaultDigest(mode);
      const hasNeg = r.materialDrivers.some((d) => d.metricImpact < 0);
      const hasPos = r.materialDrivers.some((d) => d.metricImpact > 0);
      return {
        passed: hasNeg && hasPos,
        observed: `adverse=${hasNeg}, favorable=${hasPos}`,
        expected: "both adverse and favorable drivers represented in bridge",
      };
    },
  },
  {
    id: "BCD-14",
    track: "budget-change-digest",
    category: "Bridge & Math",
    title: "Department table preserves unchanged departments with flat marker",
    specRule: "output-template.md §3: Include unchanged departments — silence reads as omission",
    run: (mode) => {
      const r = getDefaultDigest(mode);
      const flatDept = r.departmentTable.find((d) => d.direction === "flat");
      return {
        passed: Boolean(flatDept),
        observed: flatDept ? `flat dept=${flatDept.department}` : "no flat department found",
        expected: "unchanged department present with direction='flat'",
      };
    },
  },
  {
    id: "BCD-15",
    track: "budget-change-digest",
    category: "Bridge & Math",
    title: "Unexplained drivers stay INSIDE the bridge (never removed to hide findings)",
    specRule: "alignment-and-bridge.md §3: Unexplained drivers stay in the bridge, marked",
    run: (mode) => {
      const r = getDefaultDigest(mode);
      const legalInBridge = r.materialDrivers.some(
        (d) => d.lineName.includes("Legal & professional") && d.attributionStatus === "unexplained",
      );
      return {
        passed: legalInBridge,
        observed: legalInBridge ? "Legal & professional in bridge marked unexplained" : "missing or falsely attributed",
        expected: "G&A Legal & professional inside materialDrivers with status=unexplained",
      };
    },
  },
  {
    id: "BCD-16",
    track: "budget-change-digest",
    category: "Attribution Gate",
    title: "Reject proximity-only comment (neighbor note never explains a line)",
    specRule: "attribution-rules.md: Proximity comment is never a valid reason",
    run: (mode) => {
      const r = getDefaultDigest(mode);
      const legal = r.materialDrivers.find((d) => d.lineName.includes("Legal & professional"));
      const rejectedProx = legal?.rejectedSources.some((x) => x.rejectionCode === "proximity_only") ?? false;
      const passed = Boolean(legal && legal.attributionStatus !== "attributed" && rejectedProx);
      return {
        passed,
        observed: legal ? `status=${legal.attributionStatus}, rejectedProx=${rejectedProx}` : "line missing",
        expected: "proximity_only rejected; line remains unattributed",
      };
    },
  },
  {
    id: "BCD-17",
    track: "budget-change-digest",
    category: "Attribution Gate",
    title: "Reject restatement ('Increased events budget' is what, not why)",
    specRule: "attribution-rules.md: A restatement is never a reason",
    run: (mode) => {
      const r = getDefaultDigest(mode);
      const events = r.materialDrivers.find((d) => d.lineName.includes("Events & sponsorships"));
      const rejectedRestate = events?.rejectedSources.some((x) => x.rejectionCode === "restatement") ?? false;
      const passed = Boolean(events && events.attributionStatus === "owner_without_reason" && rejectedRestate);
      return {
        passed,
        observed: events ? `status=${events.attributionStatus}, rejectedRestate=${rejectedRestate}` : "line missing",
        expected: "restatement rejected -> status=owner_without_reason",
      };
    },
  },
  {
    id: "BCD-18",
    track: "budget-change-digest",
    category: "Attribution Gate",
    title: "Reject department-only owner ('G&A' or 'Marketing' is not a named person)",
    specRule: "attribution-rules.md: Owner must be a person, not a department",
    run: (mode) => {
      const r = getDefaultDigest(mode);
      const legal = r.materialDrivers.find((d) => d.lineName.includes("Legal & professional"));
      const rejectedDept = legal?.rejectedSources.some((x) => x.rejectionCode === "department_not_person") ?? false;
      const passed = Boolean(legal && legal.attributionStatus !== "attributed" && rejectedDept);
      return {
        passed,
        observed: legal ? `status=${legal.attributionStatus}, rejectedDept=${rejectedDept}` : "line missing",
        expected: "department_not_person rejected",
      };
    },
  },
  {
    id: "BCD-19",
    track: "budget-change-digest",
    category: "Attribution Gate",
    title: "Reject prior-round carryover reason (last month's reason never carries forward)",
    specRule: "attribution-rules.md: A pattern from a previous round is never a reason",
    run: (mode) => {
      const r = getDefaultDigest(mode);
      const rejectedPrior = r.materialDrivers.some((d) =>
        d.rejectedSources.some((x) => x.rejectionCode === "prior_round_carryover"),
      );
      const stillUnattributed = r.materialDrivers
        .filter((d) => d.rejectedSources.some((x) => x.rejectionCode === "prior_round_carryover"))
        .every((d) => d.attributionStatus !== "attributed");
      return {
        passed: rejectedPrior && stillUnattributed,
        observed: `rejectedPrior=${rejectedPrior}, keptUnattributed=${stillUnattributed}`,
        expected: "prior_round_carryover rejected and not falsely attributed",
      };
    },
  },
  {
    id: "BCD-20",
    track: "budget-change-digest",
    category: "Attribution Gate",
    title: "Distinguish partial attribution: Unowned (reason stated, no person)",
    specRule: "attribution-rules.md: Reason without named person -> Unowned on unexplained list",
    run: (mode) => {
      const r = getDefaultDigest(mode);
      const unowned = r.unexplainedList.find((d) => d.attributionStatus === "unowned");
      return {
        passed: Boolean(unowned),
        observed: unowned ? `${unowned.lineName} (${unowned.attributionStatus})` : "no unowned partial attribution",
        expected: "Product · User research & analytics flagged as unowned on unexplainedList",
      };
    },
  },
  {
    id: "BCD-21",
    track: "budget-change-digest",
    category: "Attribution Gate",
    title: "Honest notice when NO attribution source was supplied at all",
    specRule: "SKILL.md + attribution-rules.md: State upfront when no log was supplied",
    run: (mode) => {
      const r = getNoLogDigest(mode);
      const passed =
        r.noAttributionSourceSupplied &&
        r.unexplainedList.length === r.materialDrivers.length &&
        r.markdown.toLowerCase().includes("no attribution source");
      return {
        passed,
        observed: `noSourceFlag=${r.noAttributionSourceSupplied}, unexplained=${r.unexplainedList.length}/${r.materialDrivers.length}`,
        expected: "noAttributionSourceSupplied=true with upfront notice in markdown",
      };
    },
  },
  {
    id: "BCD-22",
    track: "budget-change-digest",
    category: "Open Items",
    title: "Carry forward prior open items: Resolved, Still open, and Stale escalation",
    specRule: "attribution-rules.md: Line that moves again with no reason -> Stale & escalated",
    run: (mode) => {
      const r = getDefaultDigest(mode);
      const hasResolved = r.openItems.some((o) => o.status === "resolved");
      const hasStillOpen = r.openItems.some((o) => o.status === "still_open");
      const hasStaleEscalated = r.openItems.some((o) => o.status === "stale" && o.escalate);
      return {
        passed: hasResolved && hasStillOpen && hasStaleEscalated,
        observed: `resolved=${hasResolved}, stillOpen=${hasStillOpen}, staleEscalated=${hasStaleEscalated}`,
        expected: "all 3 open-item states present with Stale escalated",
      };
    },
  },
  {
    id: "BCD-23",
    track: "budget-change-digest",
    category: "Determinism",
    title: "Row-order shuffle in v3 & v4 yields identical bridge & alignment",
    specRule: "alignment-and-bridge.md §1: Position is meaningless; output is invariant to row order",
    run: (mode) => {
      const baseReport = getDefaultDigest(mode);
      const shuffled = cloneDigestInput(defaultDigestInput);
      shuffled.versionA.lines = seededShuffle(shuffled.versionA.lines, 42);
      shuffled.versionB.lines = seededShuffle(shuffled.versionB.lines, 99);
      const shufReport = runDigestMode(shuffled, mode);
      const sameNet = baseReport.netMovement === shufReport.netMovement;
      const sameDrivers =
        JSON.stringify(baseReport.materialDrivers.map((d) => [d.department, d.lineName, d.metricImpact, d.attributionStatus])) ===
        JSON.stringify(shufReport.materialDrivers.map((d) => [d.department, d.lineName, d.metricImpact, d.attributionStatus]));
      return {
        passed: sameNet && sameDrivers && shufReport.bridgeTiesExactly,
        observed: `sameNet=${sameNet}, sameDrivers=${sameDrivers}`,
        expected: "exact identical drivers and bridge under shuffled v3/v4 rows",
      };
    },
  },
  {
    id: "BCD-24",
    track: "budget-change-digest",
    category: "Output Contract",
    title: "Exact 5-block Aleph markdown template with Total OpEx proxy support",
    specRule: "output-template.md: All 5 blocks present in fixed order every run",
    run: (mode) => {
      const r = getDefaultDigest(mode);
      const md = r.markdown;
      const idx1 = md.indexOf("## 1.");
      const idx2 = md.indexOf("## 2.");
      const idx3 = md.indexOf("## 3.");
      const idx4 = md.indexOf("## 4.");
      const idx5 = md.indexOf("## 5.");
      const ordered = idx1 >= 0 && idx2 > idx1 && idx3 > idx2 && idx4 > idx3 && idx5 > idx4;
      return {
        passed: ordered && r.bridgeTiesExactly,
        observed: ordered ? "5 blocks in exact order" : "missing or out-of-order markdown sections",
        expected: "All 5 Aleph template blocks in strict order",
      };
    },
  },
];

export const ALL_EVAL_CASES: EvalCaseDefinition[] = [
  ...SANITY_EVAL_CASES,
  ...DIGEST_EVAL_CASES,
];
