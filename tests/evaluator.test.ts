import { describe, expect, it } from "vitest";
import type { CellRecord, SheetModel, WorkbookModel } from "../src/types.js";
import {
  analyzeFormula,
  evaluateWorkbook,
  normalizeFormulaR1C1,
} from "../src/workbook/evaluator.js";
import {
  colToIndex,
  formatCellRef,
  indexToCol,
  parseCellRef,
} from "../src/workbook/parser.js";

function makeWorkbook(
  sheetsSpec: Array<{
    name: string;
    cells: Record<string, { v?: CellRecord["cachedValue"]; f?: string; z?: string }>;
  }>,
): WorkbookModel {
  const sheets: SheetModel[] = sheetsSpec.map((spec) => {
    const cells: Record<string, CellRecord> = {};
    let maxRow = 0;
    let maxCol = 0;
    for (const [addr, def] of Object.entries(spec.cells)) {
      const coord = parseCellRef(addr);
      if (!coord) throw new Error(`Bad addr ${addr}`);
      const up = formatCellRef(coord.row, coord.col);
      cells[up] = {
        address: up,
        row: coord.row,
        col: coord.col,
        formula: def.f,
        cachedValue: def.v !== undefined ? def.v : null,
        numberFormat: def.z,
      };
      if (coord.row > maxRow) maxRow = coord.row;
      if (coord.col > maxCol) maxCol = coord.col;
    }
    return {
      name: spec.name,
      maxRow,
      maxCol,
      cells,
      hiddenRows: [],
      hiddenCols: [],
    };
  });

  return {
    fileName: "test.xlsx",
    sourceKind: "xlsx",
    sheets,
    hasFormulas: true,
    missingCachedValuesCount: 0,
    staleCachedValuesCount: 0,
  };
}

describe("Cell reference & column coordinate helpers", () => {
  it("converts columns and indices accurately across single and multi-letter columns", () => {
    expect(colToIndex("A")).toBe(1);
    expect(colToIndex("Z")).toBe(26);
    expect(colToIndex("AA")).toBe(27);
    expect(colToIndex("AZ")).toBe(52);
    expect(colToIndex("ba")).toBe(53);

    expect(indexToCol(1)).toBe("A");
    expect(indexToCol(26)).toBe("Z");
    expect(indexToCol(27)).toBe("AA");
    expect(indexToCol(52)).toBe("AZ");
    expect(indexToCol(53)).toBe("BA");
  });

  it("parses and formats A1 cell references with or without $ anchors", () => {
    expect(parseCellRef("B5")).toEqual({ row: 5, col: 2 });
    expect(parseCellRef("$B$5")).toEqual({ row: 5, col: 2 });
    expect(parseCellRef("aa$12")).toEqual({ row: 12, col: 27 });
    expect(parseCellRef("invalid")).toBeNull();
    expect(parseCellRef("A0")).toBeNull();
    expect(formatCellRef(14, 3)).toBe("C14");
  });
});

describe("Deterministic Excel formula evaluator", () => {
  it("evaluates arithmetic, unary operators, precedence, parentheses, exponentiation, and percentages", () => {
    const wb = makeWorkbook([
      {
        name: "Calc",
        cells: {
          A1: { f: "2 + 3 * 4" },
          A2: { f: "(2 + 3) * 4" },
          A3: { f: "-10 + 25" },
          A4: { f: "2 ^ 3 + 1" },
          A5: { f: "1000 * 6.5%" },
          A6: { f: "-(5 + 5) * -2" },
          A7: { f: "10 / 4" },
          A8: { f: "+42" },
        },
      },
    ]);

    const res = evaluateWorkbook(wb);
    const c = res.sheets[0].cells;
    expect(c.A1.computedValue).toBe(14);
    expect(c.A2.computedValue).toBe(20);
    expect(c.A3.computedValue).toBe(15);
    expect(c.A4.computedValue).toBe(9);
    expect(c.A5.computedValue).toBeCloseTo(65, 8);
    expect(c.A6.computedValue).toBe(20);
    expect(c.A7.computedValue).toBe(2.5);
    expect(c.A8.computedValue).toBe(42);
  });

  it("evaluates comparisons, booleans, strings, and logical functions", () => {
    const wb = makeWorkbook([
      {
        name: "Logic",
        cells: {
          A1: { v: 10 },
          A2: { v: 20 },
          B1: { f: "A1 < A2" },
          B2: { f: "A1 >= A2" },
          B3: { f: "A1 <> A2" },
          B4: { f: '"SaaS" = "saas"' },
          B5: { f: "AND(TRUE, A1=10, A2>5)" },
          B6: { f: "OR(FALSE, A1=99, A2=20)" },
          B7: { f: "AND(TRUE, FALSE)" },
          B8: { f: "OR(FALSE, 0)" },
        },
      },
    ]);

    const res = evaluateWorkbook(wb);
    const c = res.sheets[0].cells;
    expect(c.B1.computedValue).toBe(true);
    expect(c.B2.computedValue).toBe(false);
    expect(c.B3.computedValue).toBe(true);
    expect(c.B4.computedValue).toBe(true);
    expect(c.B5.computedValue).toBe(true);
    expect(c.B6.computedValue).toBe(true);
    expect(c.B7.computedValue).toBe(false);
    expect(c.B8.computedValue).toBe(false);
  });

  it("evaluates cross-sheet refs, quoted sheet names, ranges, and all required FP&A functions", () => {
    const wb = makeWorkbook([
      {
        name: "Summary P&L",
        cells: {
          A1: { v: "Rev" },
          B1: { v: 100 },
          A2: { v: "Rev" },
          B2: { v: 250 },
          A3: { v: "COGS" },
          B3: { v: 80 },
          A4: { v: "OpEx" },
          B4: { v: 120 },
          C1: { v: "East" },
          C2: { v: "West" },
          C3: { v: "East" },
          C4: { v: "East" },
          D14: { f: "SUM(B1:B4)" },
        },
      },
      {
        name: "Assumptions",
        cells: {
          C6: { v: 0.065 },
          D1: { f: "'Summary P&L'!$D$14 * C6" },
          D2: { f: "average('Summary P&L'!B1:B4)" },
          D3: { f: "MIN('Summary P&L'!B1:B4)" },
          D4: { f: "MAX('Summary P&L'!B1:B4)" },
          D5: { f: "COUNT('Summary P&L'!A1:B4)" },
          D6: { f: "COUNTA('Summary P&L'!A1:B4)" },
          D7: { f: "ABS(-123.45)" },
          D8: { f: "ROUND(3.145, 2)" },
          D9: { f: "ROUND(-1.5, 0)" },
          D10: { f: "PRODUCT(2, 3, 4)" },
          D11: { f: 'SUMIF(\'Summary P&L\'!A1:A4, "Rev", \'Summary P&L\'!B1:B4)' },
          D12: { f: 'SUMIF(\'Summary P&L\'!B1:B4, ">100")' },
          D13: {
            f: 'SUMIFS(\'Summary P&L\'!B1:B4, \'Summary P&L\'!A1:A4, "Rev", \'Summary P&L\'!C1:C4, "East")',
          },
        },
      },
    ]);

    const res = evaluateWorkbook(wb);
    const a = res.sheets[1].cells;
    expect(res.sheets[0].cells.D14.computedValue).toBe(550);
    expect(a.D1.computedValue).toBeCloseTo(35.75, 8);
    expect(a.D2.computedValue).toBe(137.5);
    expect(a.D3.computedValue).toBe(80);
    expect(a.D4.computedValue).toBe(250);
    expect(a.D5.computedValue).toBe(4);
    expect(a.D6.computedValue).toBe(8);
    expect(a.D7.computedValue).toBe(123.45);
    expect(a.D8.computedValue).toBe(3.15);
    expect(a.D9.computedValue).toBe(-2);
    expect(a.D10.computedValue).toBe(24);
    expect(a.D11.computedValue).toBe(350);
    expect(a.D12.computedValue).toBe(370);
    expect(a.D13.computedValue).toBe(100);
  });

  it("supports lazy IF, IFERROR, ISERROR, error propagation, and circular cycle detection", () => {
    const wb = makeWorkbook([
      {
        name: "Errors",
        cells: {
          A1: { v: 0 },
          A2: { f: "10 / A1" },
          A3: { f: "IF(A1=0, 99, 10/A1)" }, // lazy IF must NOT divide by zero
          A4: { f: "IFERROR(A2, -1)" },
          A5: { f: "ISERROR(A2)" },
          A6: { f: "ISERROR(A3)" },
          B1: { f: "#REF! + 5" },
          B2: { f: "SUM(B1:B1)" }, // propagates #REF!
          C1: { f: "C2 + 1" },
          C2: { f: "C1 + 1" }, // indirect cycle
          D1: { f: "NoSuchSheet!A1" },
          D2: { f: "UNKNOWNFUNC(1)" },
        },
      },
    ]);

    const res = evaluateWorkbook(wb);
    const c = res.sheets[0].cells;
    expect(c.A2.error).toBe("#DIV/0!");
    expect(c.A3.computedValue).toBe(99);
    expect(c.A3.error).toBeUndefined();
    expect(c.A4.computedValue).toBe(-1);
    expect(c.A4.error).toBeUndefined();
    expect(c.A5.computedValue).toBe(true);
    expect(c.A6.computedValue).toBe(false);
    expect(c.B1.error).toBe("#REF!");
    expect(c.B2.error).toBe("#REF!");
    expect(c.C1.error).toBe("#CYCLE!");
    expect(c.C2.error).toBe("#CYCLE!");
    expect(c.D1.error).toBe("#REF!");
    expect(c.D2.error).toBe("#NAME?");
  });

  it("handles external workbook links cleanly without crashing and preserves cachedValue", () => {
    const wb = makeWorkbook([
      {
        name: "Ext",
        cells: {
          A1: { f: "'[Q3_Actuals_Final.xlsx]ERP'!C14", v: 85 },
          A2: { f: "[Q3_Actuals.xlsx]ERP!C15", v: null },
          A3: { f: "A1 + 15", v: 100 },
        },
      },
    ]);

    const res = evaluateWorkbook(wb);
    const c = res.sheets[0].cells;
    expect(c.A1.error).toBeUndefined();
    expect(c.A1.computedValue).toBe(85);
    expect(c.A2.error).toBeUndefined();
    expect(c.A2.computedValue).toBeNull();
    expect(c.A3.computedValue).toBe(100);
    expect(res.staleCachedValuesCount).toBe(0);
    expect(analyzeFormula("'[Q3_Actuals_Final.xlsx]ERP'!C14", "Ext").externalLinks).toHaveLength(1);
  });

  it("assigns provenance colors and counts missing & stale cached values accurately", () => {
    const wb = makeWorkbook([
      {
        name: "Model",
        cells: {
          A1: { v: "Revenue" }, // label
          B1: { v: 1000 }, // input
          B2: { f: "B1 * 2", v: 2000 }, // formula_same_tab (fresh)
          B3: { f: "B1 * 3", v: 2999.995 }, // diff 0.005 <= 0.01 -> NOT stale
          B4: { f: "B1 * 4", v: 3500 }, // diff 500 > 0.01 -> STALE
          B5: { f: "B1 * 5", v: null }, // MISSING cache
          B6: { f: "Drivers!A1 * B1", v: 500 }, // formula_cross_tab
          B7: { f: "1 / 0", v: "#DIV/0!" }, // error
        },
      },
      {
        name: "Drivers",
        cells: {
          A1: { v: 0.5 },
        },
      },
    ]);

    const res = evaluateWorkbook(wb);
    const m = res.sheets[0].cells;
    expect(m.A1.provenance).toBe("label");
    expect(m.B1.provenance).toBe("input");
    expect(m.B2.provenance).toBe("formula_same_tab");
    expect(m.B6.provenance).toBe("formula_cross_tab");
    expect(m.B7.provenance).toBe("error");
    expect(res.staleCachedValuesCount).toBe(1);
    expect(res.missingCachedValuesCount).toBe(1);
  });

  it("normalizes formulas to R1C1 accurately for pattern-break checks", () => {
    expect(normalizeFormulaR1C1("B3*Assumptions!$C$5", 5, 2)).toBe(
      "R[-2]C[0]*ASSUMPTIONS!R5C3",
    );
    expect(normalizeFormulaR1C1("C3*Assumptions!$C$5", 5, 3)).toBe(
      "R[-2]C[0]*ASSUMPTIONS!R5C3",
    );
    expect(normalizeFormulaR1C1("D3*Assumptions!$C$5", 5, 5)).toBe(
      "R[-2]C[-1]*ASSUMPTIONS!R5C3",
    );
  });
});
