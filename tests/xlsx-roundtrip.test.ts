import { describe, expect, it } from "vitest";
import type { WorkbookModel } from "../src/types.js";
import { auditWorkbook } from "../src/sanity/auditor.js";
import { evaluateWorkbook } from "../src/workbook/evaluator.js";
import {
  buildBrokenPlanWorkbook,
  buildCleanPlanWorkbook,
} from "../src/workbook/fixtures.js";
import {
  parseBudgetFile,
  parseCsvText,
  parseWorkbookBuffer,
  serializeWorkbookToCsv,
  serializeWorkbookToXlsx,
} from "../src/workbook/parser.js";

describe("XLSX & CSV serialization and parsing roundtrip", () => {
  it("roundtrips clean FY27 workbook through real .xlsx preserving formulas, values, formats, and 0 findings", () => {
    const original = buildCleanPlanWorkbook();
    const bytes = serializeWorkbookToXlsx(original);
    expect(bytes.byteLength).toBeGreaterThan(2000);

    const parsed = parseWorkbookBuffer(bytes, "Acme_FY27_Operating_Plan_Clean.xlsx");
    expect(parsed.sourceKind).toBe("xlsx");
    expect(parsed.hasFormulas).toBe(true);
    expect(parsed.sheets.map((s) => s.name)).toEqual(original.sheets.map((s) => s.name));
    expect(parsed.sheets[0].cells["B3"].formula).toBe("'Revenue Build'!B8");
    expect(parsed.sheets[0].cells["B11"].numberFormat).toBe("0.0%");
    expect(parsed.missingCachedValuesCount).toBe(0);

    const report = auditWorkbook(parsed);
    expect(report.verdict).toBe("clean");
    expect(report.findings).toEqual([]);
  });

  it("roundtrips broken FY27 workbook through real .xlsx preserving hidden rows, stale caches, #REF!, external links, and identical audit findings", () => {
    const original = buildBrokenPlanWorkbook();
    const originalReport = auditWorkbook(original);

    const bytes = serializeWorkbookToXlsx(original);
    const parsed = parseWorkbookBuffer(bytes, "Acme_FY27_Operating_Plan_Broken.xlsx");

    expect(parsed.sheets[0].hiddenRows).toEqual([19]);
    expect(parsed.sheets[0].cells["B18"].formula).toBe("'[Q3_Actuals_Final.xlsx]ERP'!C14");
    expect(parsed.sheets[0].cells["B18"].cachedValue).toBe(85);
    expect(parsed.sheets[1].cells["B13"].error).toBe("#REF!");

    const roundtripReport = auditWorkbook(parsed);
    expect(roundtripReport.verdict).toBe(originalReport.verdict);
    expect(roundtripReport.findings.map((f) => `${f.checkId}@${f.location}`)).toEqual(
      originalReport.findings.map((f) => `${f.checkId}@${f.location}`),
    );
  });

  it("preserves missing cached values (cachedValue: null), cell comments, hidden cols, and .xlsm sourceKind on roundtrip", () => {
    const wb: WorkbookModel = {
      fileName: "NoCache.xlsm",
      sourceKind: "xlsm",
      hasFormulas: true,
      missingCachedValuesCount: 1,
      staleCachedValuesCount: 0,
      sheets: [
        {
          name: "Sheet1",
          maxRow: 3,
          maxCol: 3,
          hiddenRows: [2],
          hiddenCols: [3],
          cells: {
            A1: { address: "A1", row: 1, col: 1, cachedValue: 100, comment: "Q1 baseline" },
            A2: { address: "A2", row: 2, col: 1, cachedValue: 250 },
            A3: {
              address: "A3",
              row: 3,
              col: 1,
              formula: "SUM(A1:A2)",
              cachedValue: null,
              numberFormat: "$#,##0",
            },
            C1: { address: "C1", row: 1, col: 3, cachedValue: 99 },
          },
        },
      ],
    };

    const bytes = serializeWorkbookToXlsx(wb);
    const parsed = parseWorkbookBuffer(bytes, "NoCache.xlsm");
    expect(parsed.sourceKind).toBe("xlsm");
    expect(parsed.sheets[0].hiddenRows).toEqual([2]);
    expect(parsed.sheets[0].hiddenCols).toEqual([3]);
    expect(parsed.sheets[0].cells["A1"].comment).toBe("Q1 baseline");
    expect(parsed.sheets[0].cells["A3"].formula).toBe("SUM(A1:A2)");
    expect(parsed.sheets[0].cells["A3"].cachedValue).toBeNull();
    expect(parsed.missingCachedValuesCount).toBe(1);

    const evaluated = evaluateWorkbook(parsed);
    expect(evaluated.sheets[0].cells["A3"].computedValue).toBe(350);
    expect(evaluated.missingCachedValuesCount).toBe(1);
    expect(evaluated.staleCachedValuesCount).toBe(0);
  });

  it("roundtrips CSV text and parses CSV buffers cleanly with sourceKind='csv' and hasFormulas=false", () => {
    const clean = buildCleanPlanWorkbook();
    const csv = serializeWorkbookToCsv(clean, 0);
    const bytes = new TextEncoder().encode(csv);

    const parsedFromBuf = parseWorkbookBuffer(bytes, "Summary_Export.csv");
    expect(parsedFromBuf.sourceKind).toBe("csv");
    expect(parsedFromBuf.hasFormulas).toBe(false);
    expect(parsedFromBuf.sheets).toHaveLength(1);
    expect(parsedFromBuf.sheets[0].cells["B11"].numberFormat).toBe("0.0%");

    const parsedText = parseCsvText('Item,Amount,Margin\n"Cloud, Infra","$1,250",14.5%\nRefund,($200),0.0%', "Quotes.csv");
    expect(parsedText.sheets[0].cells["A2"].cachedValue).toBe("Cloud, Infra");
    expect(parsedText.sheets[0].cells["B2"].cachedValue).toBe(1250);
    expect(parsedText.sheets[0].cells["C2"].cachedValue).toBeCloseTo(0.145, 6);
    expect(parsedText.sheets[0].cells["B3"].cachedValue).toBe(-200);
  });

  it("parses budget files from both CSV and XLSX into BudgetVersion", () => {
    const csvBudget = [
      "As of: 2026-11-15",
      "Account,Department,Line Item,Type,Amount,Comment",
      "GL-4000,Sales,Subscription Revenue,Revenue,24000,Core ARR plan",
      "GL-5100,Infra,Cloud Hosting,COGS,3200,AWS committed tier",
      "GL-6100,Engineering,Salaries & Wages,OpEx,6500,48 FTEs",
      ",Summary,Total OpEx,OpEx,6500,Should be skipped",
    ].join("\n");

    const csvVer = parseBudgetFile(new TextEncoder().encode(csvBudget), "budget_v1.csv", "v1");
    expect(csvVer.versionName).toBe("v1");
    expect(csvVer.asOfDate).toBe("2026-11-15");
    expect(csvVer.lines).toHaveLength(3);
    expect(csvVer.lines[0]).toMatchObject({
      id: "GL-4000",
      department: "Sales",
      name: "Subscription Revenue",
      kind: "revenue",
      amount: 24000,
      comment: "Core ARR plan",
    });
    expect(csvVer.lines[1].kind).toBe("cogs");
    expect(csvVer.lines[2].kind).toBe("opex");

    // Now test XLSX budget table with cell comment fallback
    const xlsxWb: WorkbookModel = {
      fileName: "budget_v2.xlsx",
      sourceKind: "xlsx",
      hasFormulas: false,
      missingCachedValuesCount: 0,
      staleCachedValuesCount: 0,
      sheets: [
        {
          name: "Budget",
          maxRow: 3,
          maxCol: 5,
          hiddenRows: [],
          hiddenCols: [],
          cells: {
            A1: { address: "A1", row: 1, col: 1, cachedValue: "Code" },
            B1: { address: "B1", row: 1, col: 2, cachedValue: "Department" },
            C1: { address: "C1", row: 1, col: 3, cachedValue: "Line Item" },
            D1: { address: "D1", row: 1, col: 4, cachedValue: "Kind" },
            E1: { address: "E1", row: 1, col: 5, cachedValue: "Amount" },
            A2: { address: "A2", row: 2, col: 1, cachedValue: "GL-6200" },
            B2: { address: "B2", row: 2, col: 2, cachedValue: "Marketing" },
            C2: { address: "C2", row: 2, col: 3, cachedValue: "Paid Search" },
            D2: { address: "D2", row: 2, col: 4, cachedValue: "OpEx" },
            E2: {
              address: "E2",
              row: 2,
              col: 5,
              cachedValue: 1850,
              comment: "Sarah Chen: Q4 pipeline push",
            },
          },
        },
      ],
    };

    const xlsxBytes = serializeWorkbookToXlsx(xlsxWb);
    const xlsxVer = parseBudgetFile(xlsxBytes, "budget_v2.xlsx", "v2");
    expect(xlsxVer.versionName).toBe("v2");
    expect(xlsxVer.lines).toHaveLength(1);
    expect(xlsxVer.lines[0]).toMatchObject({
      id: "GL-6200",
      department: "Marketing",
      name: "Paid Search",
      kind: "opex",
      amount: 1850,
      comment: "Sarah Chen: Q4 pipeline push",
    });
  });
});
