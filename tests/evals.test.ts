import { describe, expect, it } from "vitest";
import { runAllEvals } from "../src/evals/runner.js";

describe("TieCheck 48-case adversarial FP&A Skill Eval Suite", () => {
  const summary = runAllEvals();

  it("contains exactly 48 cases (24 model-sanity-checker + 24 budget-change-digest)", () => {
    expect(summary.totalCases).toBe(48);
    expect(summary.byMode.tiecheck.sanityTotal).toBe(24);
    expect(summary.byMode.tiecheck.digestTotal).toBe(24);
  });

  it("passes 48/48 (100%) on TieCheck Deterministic engine", () => {
    const failures = summary.outcomes.filter((o) => !o.results.tiecheck.passed);
    expect(failures.map((f) => `${f.id}: ${f.results.tiecheck.observed}`)).toEqual([]);
    expect(summary.byMode.tiecheck.passed).toBe(48);
    expect(summary.byMode.tiecheck.passRate).toBe(1);
  });

  it("demonstrates honest failure modes in Values-Only/Positional and Permissive baselines", () => {
    expect(summary.byMode.values_positional.passRate).toBeLessThan(0.5);
    expect(summary.byMode.permissive_unverified.passRate).toBeLessThan(0.75);
    expect(summary.byMode.tiecheck.passed).toBeGreaterThan(summary.byMode.permissive_unverified.passed);
    expect(summary.byMode.permissive_unverified.passed).toBeGreaterThan(summary.byMode.values_positional.passed);
  });

  it("proves 10/10 invariance across shuffled cell/row order and exact $0.00 bridge ties", () => {
    expect(summary.invariance.runs).toBe(10);
    expect(summary.invariance.sanityIdenticalRuns).toBe(10);
    expect(summary.invariance.digestIdenticalRuns).toBe(10);
    expect(summary.invariance.allBridgesTieToZero).toBe(true);
    expect(summary.invariance.findingFingerprint).toMatch(/^fnv1a:[0-9a-f]{8}$/);
    expect(summary.invariance.bridgeFingerprint).toMatch(/^fnv1a:[0-9a-f]{8}$/);
  });
});
