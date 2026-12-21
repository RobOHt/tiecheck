import type {
  BudgetDigestInput,
  EvalCaseOutcome,
  EvalEngineMode,
  EvalSuiteSummary,
  InvarianceRunSummary,
  WorkbookModel,
} from "../types.js";
import { auditWorkbook } from "../sanity/auditor.js";
import { buildBrokenPlanWorkbook } from "../workbook/fixtures.js";
import { buildBudgetChangeDigest } from "../digest/digest.js";
import { buildDefaultBudgetDigestInput } from "../digest/fixtures.js";
import { ALL_EVAL_CASES } from "./cases.js";

const MODES: Array<{ key: EvalEngineMode; label: string }> = [
  { key: "values_positional", label: "Values-Only / Positional" },
  { key: "permissive_unverified", label: "Permissive Unverified" },
  { key: "tiecheck", label: "TieCheck Deterministic" },
];

function fnv1aHex(str: string): string {
  let h = 0x811c9dc5;
  for (let i = 0; i < str.length; i++) {
    h ^= str.charCodeAt(i);
    h = Math.imul(h, 0x01000193);
  }
  return (h >>> 0).toString(16).padStart(8, "0");
}

function seededShuffle<T>(items: T[], seed: number): T[] {
  const arr = [...items];
  let s = seed >>> 0;
  for (let i = arr.length - 1; i > 0; i--) {
    s = (Math.imul(1664525, s) + 1013904223) >>> 0;
    const j = s % (i + 1);
    const tmp = arr[i];
    arr[i] = arr[j];
    arr[j] = tmp;
  }
  return arr;
}

function shuffleWorkbookCellInsertionOrder(wb: WorkbookModel, seed: number): WorkbookModel {
  const copy = JSON.parse(JSON.stringify(wb)) as WorkbookModel;
  copy.sheets = copy.sheets.map((sheet, idx) => {
    const entries = seededShuffle(Object.entries(sheet.cells), seed * 31 + idx + 7);
    const cells: typeof sheet.cells = {};
    for (const [k, v] of entries) {
      cells[k] = v;
    }
    return { ...sheet, cells };
  });
  return copy;
}

function shuffleDigestRows(input: BudgetDigestInput, seed: number): BudgetDigestInput {
  const copy = JSON.parse(JSON.stringify(input)) as BudgetDigestInput;
  copy.versionA.lines = seededShuffle(copy.versionA.lines, seed * 17 + 3);
  copy.versionB.lines = seededShuffle(copy.versionB.lines, seed * 29 + 11);
  copy.attributions = seededShuffle(copy.attributions, seed * 43 + 5);
  return copy;
}

export function runInvarianceStressTest(runs = 10): InvarianceRunSummary {
  const baseWb = buildBrokenPlanWorkbook();
  const baseDigestInput = buildDefaultBudgetDigestInput();

  const sanityFingerprints: string[] = [];
  const digestFingerprints: string[] = [];
  let allBridgesTieToZero = true;

  for (let i = 0; i < runs; i++) {
    const shuffledWb = shuffleWorkbookCellInsertionOrder(baseWb, 100 + i);
    const sReport = auditWorkbook(shuffledWb);
    const sSig = JSON.stringify(
      sReport.findings.map((f) => [f.severity, f.category, f.checkId, f.location, f.issue]),
    );
    sanityFingerprints.push(fnv1aHex(sSig));

    const shuffledDigest = shuffleDigestRows(baseDigestInput, 200 + i);
    const dReport = buildBudgetChangeDigest(shuffledDigest);
    if (!dReport.bridgeTiesExactly || dReport.bridgeTieError > 1e-6) {
      allBridgesTieToZero = false;
    }
    const dSig = JSON.stringify({
      net: dReport.netMovement,
      residual: dReport.residualImpact,
      drivers: dReport.materialDrivers.map((d) => [
        d.department,
        d.lineName,
        d.metricImpact,
        d.attributionStatus,
        d.owner ?? null,
      ]),
      unexplained: dReport.unexplainedList.map((u) => [u.department, u.lineName, u.metricImpact, u.attributionStatus]),
    });
    digestFingerprints.push(fnv1aHex(dSig));
  }

  const refSanity = sanityFingerprints[0] ?? "";
  const refDigest = digestFingerprints[0] ?? "";

  return {
    runs,
    sanityIdenticalRuns: sanityFingerprints.filter((fp) => fp === refSanity).length,
    digestIdenticalRuns: digestFingerprints.filter((fp) => fp === refDigest).length,
    allBridgesTieToZero,
    findingFingerprint: `fnv1a:${refSanity}`,
    bridgeFingerprint: `fnv1a:${refDigest}`,
  };
}

export function runAllEvals(): EvalSuiteSummary {
  const t0 = typeof performance !== "undefined" ? performance.now() : Date.now();

  const outcomes: EvalCaseOutcome[] = ALL_EVAL_CASES.map((def) => ({
    id: def.id,
    track: def.track,
    category: def.category,
    title: def.title,
    specRule: def.specRule,
    results: {
      values_positional: def.run("values_positional"),
      permissive_unverified: def.run("permissive_unverified"),
      tiecheck: def.run("tiecheck"),
    },
  }));

  const byMode = {} as EvalSuiteSummary["byMode"];
  for (const m of MODES) {
    let passed = 0;
    let sanityPassed = 0;
    let sanityTotal = 0;
    let digestPassed = 0;
    let digestTotal = 0;

    for (const o of outcomes) {
      const ok = o.results[m.key].passed;
      if (ok) passed++;
      if (o.track === "model-sanity-checker") {
        sanityTotal++;
        if (ok) sanityPassed++;
      } else {
        digestTotal++;
        if (ok) digestPassed++;
      }
    }

    byMode[m.key] = {
      label: m.label,
      passed,
      failed: outcomes.length - passed,
      passRate: outcomes.length > 0 ? passed / outcomes.length : 0,
      sanityPassed,
      sanityTotal,
      digestPassed,
      digestTotal,
    };
  }

  const invariance = runInvarianceStressTest(10);
  const t1 = typeof performance !== "undefined" ? performance.now() : Date.now();

  return {
    totalCases: outcomes.length,
    byMode,
    outcomes,
    invariance,
    durationMs: Math.max(1, Math.round(t1 - t0)),
  };
}
