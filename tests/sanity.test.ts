import { describe, expect, it } from "vitest";
import type { SanityCategory, SanityCheckId, WorkbookModel } from "../src/types.js";
import { auditWorkbook, formatSanityReportMarkdown } from "../src/sanity/auditor.js";
import {
  auditWorkbookPermissiveBaseline,
  auditWorkbookValuesOnlyBaseline,
} from "../src/sanity/baselines.js";
import {
  SANITY_FIXTURE_PRESETS,
  buildBrokenPlanWorkbook,
  buildCleanPlanWorkbook,
  buildValuesOnlyCsvWorkbook,
} from "../src/workbook/fixtures.js";
import { evaluateWorkbook } from "../src/workbook/evaluator.js";

const ALL_FIVE_CATEGORIES: SanityCategory[] = [
  "Formula integrity",
  "Buried hardcodes",
  "Ties & totals",
  "Cross-tab consistency",
  "Hygiene",
];

describe("Aleph model-sanity-checker v1.0.0 — Clean Plan Fixture", () => {
  it("audits clean FY27 operating plan to 0 findings, clean verdict, and all 5 categories reviewedClean", () => {
    const cleanWb = buildCleanPlanWorkbook();
    const report = auditWorkbook(cleanWb);

    expect(report.findings).toEqual([]);
    expect(report.verdict).toBe("clean");
    expect(report.verdictLabel).toBe("✅ Ties clean, safe to send");
    expect(report.reviewedClean).toEqual(ALL_FIVE_CATEGORIES);
    expect(report.categoryStatuses.every((c) => c.state === "clean")).toBe(true);
    expect(report.fixFirst).toEqual([]);
    expect(report.stats.wrongNow).toBe(0);
    expect(report.stats.fragile).toBe(0);
    expect(report.stats.staleCacheCells).toBe(0);
    expect(report.markdown).toContain("## 🔎 Model Sanity Report");
    expect(report.markdown).toContain("No findings");
    expect(report.markdown).toContain("Nothing — no findings.");
    expect(report.markdown).toContain("### What this pass can't see");
  });
});

describe("Aleph model-sanity-checker v1.0.0 — Broken Plan Fixture", () => {
  it("detects defects across ALL 5 Aleph categories and all 20 checkIds deterministically", () => {
    const brokenWb = buildBrokenPlanWorkbook();
    const report = auditWorkbook(brokenWb);

    expect(report.verdict).toBe("dont_send");
    expect(report.verdictLabel).toBe("🔴 Don't send yet — it produces wrong numbers");
    expect(report.stats.wrongNow).toBeGreaterThan(0);
    expect(report.stats.fragile).toBeGreaterThan(0);
    expect(report.reviewedClean).toEqual([]);
    expect(report.fixFirst).toHaveLength(3);
    expect(report.fixFirst.every((f) => f.severity === "wrong_now")).toBe(true);

    // Every category has findings
    for (const cat of ALL_FIVE_CATEGORIES) {
      const status = report.categoryStatuses.find((cs) => cs.category === cat);
      expect(status?.state, `Expected findings in category ${cat}`).toBe("findings");
    }

    // All 20 Aleph check IDs are detected
    const foundChecks = new Set<SanityCheckId>(report.findings.map((f) => f.checkId));
    const expectedChecks: SanityCheckId[] = [
      "error_value",
      "pattern_break",
      "wrong_anchor",
      "off_by_one_sum",
      "buried_hardcode",
      "magic_number",
      "assumption_bypass",
      "stale_cache",
      "subtotal_mismatch",
      "cross_tab_tie",
      "percent_row_mismatch",
      "row_col_grid_mismatch",
      "duplicated_assumption",
      "period_alignment",
      "unit_mismatch",
      "stated_vs_used",
      "hidden_live_value",
      "stale_label",
      "sign_flip",
      "external_link",
    ];
    for (const checkId of expectedChecks) {
      expect(foundChecks.has(checkId), `Expected checkId "${checkId}" to be detected`).toBe(true);
    }

    // Spot-check key specific locations
    expect(report.findings.some((f) => f.checkId === "buried_hardcode" && f.location === "Summary P&L!D15")).toBe(true);
    expect(report.findings.some((f) => f.checkId === "off_by_one_sum" && f.sheet === "Summary P&L" && f.issue.includes("Cloud & Infrastructure"))).toBe(true);
    expect(report.findings.some((f) => f.checkId === "wrong_anchor" && f.sheet === "Revenue Build" && f.issue.includes("$B$4"))).toBe(true);
    expect(report.findings.some((f) => f.checkId === "external_link" && f.location === "Summary P&L!B18")).toBe(true);
    expect(report.findings.some((f) => f.checkId === "hidden_live_value" && f.sheet === "Summary P&L" && f.cell.includes("19"))).toBe(true);
    expect(report.findings.some((f) => f.checkId === "stale_cache" && f.location === "Summary P&L!F21")).toBe(true);
    expect(report.findings.some((f) => f.checkId === "stale_label" && f.location === "Assumptions!A1")).toBe(true);
    expect(report.findings.some((f) => f.checkId === "sign_flip" && f.location === "Summary P&L!E16")).toBe(true);
    expect(report.findings.some((f) => f.checkId === "period_alignment" && f.sheet === "Headcount")).toBe(true);
    expect(report.findings.some((f) => f.checkId === "stated_vs_used" && f.location === "Assumptions!C13")).toBe(true);
  });

  it("enforces deterministic ordering (wrong_now first, then sheet/row/col) and byte-identical repeat runs", () => {
    const wb = buildBrokenPlanWorkbook();
    const first = auditWorkbook(wb);

    // Ordering check: all wrong_now appear before all fragile
    let seenFragile = false;
    for (const f of first.findings) {
      if (f.severity === "fragile") seenFragile = true;
      if (f.severity === "wrong_now") {
        expect(seenFragile).toBe(false);
      }
    }

    // 10 consecutive runs produce byte-identical output
    const baselineJson = JSON.stringify(first);
    for (let i = 0; i < 10; i++) {
      const next = auditWorkbook(buildBrokenPlanWorkbook());
      expect(JSON.stringify(next)).toBe(baselineJson);
      expect(next.markdown).toBe(first.markdown);
    }
  });
});

describe("Values-Only CSV Limited Pass & Fragile-Only Verdict", () => {
  it("returns limited_pass on values-only CSV and never puts not_assessable categories in reviewedClean", () => {
    const csvWb = buildValuesOnlyCsvWorkbook();
    expect(csvWb.sourceKind).toBe("csv");
    expect(csvWb.hasFormulas).toBe(false);

    const report = auditWorkbook(csvWb);
    expect(report.verdict).toBe("limited_pass");
    expect(report.verdictLabel).toContain("⚪ Limited pass");
    expect(report.findings).toEqual([]);

    // Only Ties & totals actually ran cleanly; formula-dependent categories MUST be not_assessable
    expect(report.reviewedClean).toEqual(["Ties & totals"]);
    const notAssessable = report.categoryStatuses
      .filter((c) => c.state === "not_assessable")
      .map((c) => c.category);
    expect(notAssessable).toEqual([
      "Formula integrity",
      "Buried hardcodes",
      "Cross-tab consistency",
      "Hygiene",
    ]);
    expect(report.whatPassCantSee.some((s) => s.includes("Formula integrity"))).toBe(true);
    expect(report.whatPassCantSee.some((s) => s.includes("Buried hardcodes"))).toBe(true);
  });

  it("returns sendable_after_fixes when only fragile findings exist", () => {
    const clean = buildCleanPlanWorkbook();
    // Introduce ONLY a stale label (fragile) without breaking any number
    clean.sheets[3].cells["A1"].cachedValue = "Acme Cloud Inc. — Model Assumptions (FY26 Draft v1)";
    const report = auditWorkbook(clean);

    expect(report.verdict).toBe("sendable_after_fixes");
    expect(report.verdictLabel).toBe("🟡 Sendable after the fixes below");
    expect(report.stats.wrongNow).toBe(0);
    expect(report.stats.fragile).toBe(1);
    expect(report.findings[0].checkId).toBe("stale_label");
    expect(report.reviewedClean).toHaveLength(4);
  });

  it("exports all 3 SANITY_FIXTURE_PRESETS", () => {
    expect(SANITY_FIXTURE_PRESETS.map((p) => p.id)).toEqual([
      "broken-fy27",
      "clean-fy27",
      "values-only-csv",
    ]);
    for (const preset of SANITY_FIXTURE_PRESETS) {
      const wb = preset.build();
      expect(wb.sheets.length).toBeGreaterThan(0);
    }
  });
});

describe("Generic auditor behavior on arbitrary custom workbook", () => {
  it("works on arbitrary tab names and layouts without hardcoding fixture names", () => {
    const customWb: WorkbookModel = evaluateWorkbook({
      fileName: "Custom_Model.xlsx",
      sourceKind: "xlsx",
      hasFormulas: true,
      missingCachedValuesCount: 0,
      staleCachedValuesCount: 0,
      sheets: [
        {
          name: "Forecast",
          maxRow: 6,
          maxCol: 6,
          hiddenRows: [],
          hiddenCols: [],
          cells: {
            A1: { address: "A1", row: 1, col: 1, cachedValue: "Widget Corp Forecast ($K) — FY28" },
            A2: { address: "A2", row: 2, col: 1, cachedValue: "Item" },
            B2: { address: "B2", row: 2, col: 2, cachedValue: "Q1 FY28" },
            C2: { address: "C2", row: 2, col: 3, cachedValue: "Q2 FY28" },
            D2: { address: "D2", row: 2, col: 4, cachedValue: "Q3 FY28" },
            E2: { address: "E2", row: 2, col: 5, cachedValue: "Q4 FY28" },
            F2: { address: "F2", row: 2, col: 6, cachedValue: "FY28 Total" },
            A3: { address: "A3", row: 3, col: 1, cachedValue: "Units Sold" },
            B3: { address: "B3", row: 3, col: 2, cachedValue: 100 },
            C3: { address: "C3", row: 3, col: 3, cachedValue: 120 },
            D3: { address: "D3", row: 3, col: 4, cachedValue: 140 },
            E3: { address: "E3", row: 3, col: 5, cachedValue: 160 },
            F3: { address: "F3", row: 3, col: 6, formula: "SUM(B3:E3)", cachedValue: 520 },
            A4: { address: "A4", row: 4, col: 1, cachedValue: "Product Revenue" },
            B4: { address: "B4", row: 4, col: 2, formula: "B3*Drivers!$B$3", cachedValue: 500 },
            C4: { address: "C4", row: 4, col: 3, formula: "C3*Drivers!$B$3", cachedValue: 600 },
            D4: { address: "D4", row: 4, col: 4, cachedValue: 750 }, // buried hardcode!
            E4: { address: "E4", row: 4, col: 5, formula: "E3*Drivers!$B$3", cachedValue: 800 },
            F4: { address: "F4", row: 4, col: 6, formula: "SUM(B4:E4)", cachedValue: 2650 },
          },
        },
        {
          name: "Drivers",
          maxRow: 4,
          maxCol: 2,
          hiddenRows: [],
          hiddenCols: [],
          cells: {
            A1: { address: "A1", row: 1, col: 1, cachedValue: "Drivers FY28" },
            A2: { address: "A2", row: 2, col: 1, cachedValue: "Name" },
            B2: { address: "B2", row: 2, col: 2, cachedValue: "Value" },
            A3: { address: "A3", row: 3, col: 1, cachedValue: "Unit Price" },
            B3: { address: "B3", row: 3, col: 2, cachedValue: 5 },
            A4: { address: "A4", row: 4, col: 1, cachedValue: "Unused Discount Rate" },
            B4: { address: "B4", row: 4, col: 2, cachedValue: 0.1, numberFormat: "0.0%" },
          },
        },
      ],
    });

    const report = auditWorkbook(customWb);
    expect(report.findings.some((f) => f.checkId === "buried_hardcode" && f.location === "Forecast!D4")).toBe(true);
    expect(report.findings.some((f) => f.checkId === "stated_vs_used" && f.location === "Drivers!B4")).toBe(true);
  });
});

describe("Honest baseline comparisons (values-only & permissive)", () => {
  it("values-only baseline misses formula-level defects that TieCheck catches", () => {
    const broken = buildBrokenPlanWorkbook();
    const tiecheck = auditWorkbook(broken);
    const valuesOnly = auditWorkbookValuesOnlyBaseline(broken);

    expect(tiecheck.findings.length).toBeGreaterThan(valuesOnly.findings.length);
    expect(valuesOnly.findings.some((f) => f.checkId === "buried_hardcode")).toBe(false);
    expect(valuesOnly.findings.some((f) => f.checkId === "stale_cache")).toBe(false);
    expect(valuesOnly.findings.some((f) => f.checkId === "wrong_anchor")).toBe(false);
    expect(valuesOnly.findings.some((f) => f.checkId === "hidden_live_value")).toBe(false);
    expect(valuesOnly.findings.some((f) => f.checkId === "external_link")).toBe(false);
    expect(valuesOnly.findings.some((f) => f.checkId === "assumption_bypass")).toBe(false);
  });

  it("permissive baseline misses deep defects AND falsely issues clean verdict on values-only CSV", () => {
    const broken = buildBrokenPlanWorkbook();
    const permBroken = auditWorkbookPermissiveBaseline(broken);
    expect(permBroken.findings.some((f) => f.checkId === "stale_cache")).toBe(false);
    expect(permBroken.findings.some((f) => f.checkId === "hidden_live_value")).toBe(false);
    expect(permBroken.findings.some((f) => f.checkId === "assumption_bypass")).toBe(false);
    expect(permBroken.findings.some((f) => f.checkId === "wrong_anchor")).toBe(false);
    expect(permBroken.findings.some((f) => f.checkId === "period_alignment")).toBe(false);

    const csvWb = buildValuesOnlyCsvWorkbook();
    const permCsv = auditWorkbookPermissiveBaseline(csvWb);
    expect(permCsv.verdict).toBe("clean");
    expect(permCsv.reviewedClean).toEqual(ALL_FIVE_CATEGORIES);

    // Markdown formatter smoke test
    expect(formatSanityReportMarkdown(permCsv)).toContain("## 🔎 Model Sanity Report");
  });
});
