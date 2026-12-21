import type { CellRecord, CellValue, SheetModel, WorkbookModel } from "../types.js";
import { evaluateWorkbook } from "./evaluator.js";
import { formatCellRef, parseCsvText, serializeWorkbookToCsv } from "./parser.js";

const FMT_CURRENCY = "$#,##0;($#,##0)";
const FMT_PCT = "0.0%";
const FMT_INT = "#,##0";

class SheetBuilder {
  private readonly cells: Record<string, CellRecord> = {};
  private maxRow = 0;
  private maxCol = 0;
  private readonly hiddenRows: number[] = [];
  private readonly hiddenCols: number[] = [];

  constructor(private readonly name: string) {}

  setVal(
    row: number,
    col: number,
    value: CellValue,
    numberFormat?: string,
    comment?: string,
  ): this {
    const address = formatCellRef(row, col);
    const rec: CellRecord = {
      address,
      row,
      col,
      cachedValue: value,
    };
    if (numberFormat) rec.numberFormat = numberFormat;
    if (comment) rec.comment = comment;
    this.cells[address] = rec;
    if (row > this.maxRow) this.maxRow = row;
    if (col > this.maxCol) this.maxCol = col;
    return this;
  }

  setFormula(
    row: number,
    col: number,
    formula: string,
    numberFormat?: string,
    cachedValue: CellValue = null,
    comment?: string,
  ): this {
    const address = formatCellRef(row, col);
    const rec: CellRecord = {
      address,
      row,
      col,
      formula: formula.replace(/^=/, ""),
      cachedValue,
    };
    if (numberFormat) rec.numberFormat = numberFormat;
    if (comment) rec.comment = comment;
    this.cells[address] = rec;
    if (row > this.maxRow) this.maxRow = row;
    if (col > this.maxCol) this.maxCol = col;
    return this;
  }

  hideRow(row: number): this {
    if (!this.hiddenRows.includes(row)) {
      this.hiddenRows.push(row);
      this.hiddenRows.sort((a, b) => a - b);
    }
    return this;
  }

  hideCol(col: number): this {
    if (!this.hiddenCols.includes(col)) {
      this.hiddenCols.push(col);
      this.hiddenCols.sort((a, b) => a - b);
    }
    return this;
  }

  build(): SheetModel {
    return {
      name: this.name,
      maxRow: this.maxRow,
      maxCol: this.maxCol,
      cells: this.cells,
      hiddenRows: [...this.hiddenRows],
      hiddenCols: [...this.hiddenCols],
    };
  }
}

function hydrateCachedValues(wb: WorkbookModel): WorkbookModel {
  const evaluated = evaluateWorkbook(wb);
  for (const sheet of evaluated.sheets) {
    for (const cell of Object.values(sheet.cells)) {
      if (cell.formula && cell.cachedValue === null && cell.computedValue !== undefined) {
        cell.cachedValue = cell.computedValue;
      }
    }
  }
  return evaluateWorkbook(evaluated);
}

function buildOperatingPlanCore(broken: boolean): WorkbookModel {
  /* ---------------- Tab 1: Summary P&L ---------------- */
  const pl = new SheetBuilder("Summary P&L");
  pl.setVal(1, 1, "Acme Cloud Inc. — FY27 Operating Plan Summary P&L ($K)");
  pl.setVal(2, 1, "Line Item ($K)")
    .setVal(2, 2, "Q1 FY27")
    .setVal(2, 3, "Q2 FY27")
    .setVal(2, 4, "Q3 FY27")
    .setVal(2, 5, "Q4 FY27")
    .setVal(2, 6, "FY27 Total");

  // Row 3: Subscription Revenue
  pl.setVal(3, 1, "Subscription Revenue");
  for (let c = 2; c <= 5; c++) {
    const colL = ["", "A", "B", "C", "D", "E"][c];
    pl.setFormula(3, c, `'Revenue Build'!${colL}8`, FMT_CURRENCY);
  }
  pl.setFormula(3, 6, "SUM(B3:E3)", FMT_CURRENCY);

  // Row 4: Services & Onboarding Revenue
  pl.setVal(4, 1, "Services & Onboarding Revenue");
  for (let c = 2; c <= 5; c++) {
    const colL = ["", "A", "B", "C", "D", "E"][c];
    pl.setFormula(4, c, `'Revenue Build'!${colL}9`, FMT_CURRENCY);
  }
  pl.setFormula(4, 6, "SUM(B4:E4)", FMT_CURRENCY);

  // Row 5: Total Revenue
  pl.setVal(5, 1, "Total Revenue");
  for (let c = 2; c <= 5; c++) {
    const colL = ["", "A", "B", "C", "D", "E"][c];
    pl.setFormula(5, c, `SUM(${colL}3:${colL}4)`, FMT_CURRENCY);
  }
  pl.setFormula(5, 6, "SUM(B5:E5)", FMT_CURRENCY);

  // Row 7: Cloud Hosting COGS
  pl.setVal(7, 1, "Cloud Hosting COGS");
  for (let c = 2; c <= 5; c++) {
    const colL = ["", "A", "B", "C", "D", "E"][c];
    pl.setFormula(7, c, `${colL}5*Assumptions!$C$7`, FMT_CURRENCY);
  }
  pl.setFormula(7, 6, "SUM(B7:E7)", FMT_CURRENCY);

  // Row 8: Customer Support COGS
  pl.setVal(8, 1, "Customer Support COGS");
  for (let c = 2; c <= 5; c++) {
    const colL = ["", "A", "B", "C", "D", "E"][c];
    pl.setFormula(8, c, `${colL}5*Assumptions!$C$8`, FMT_CURRENCY);
  }
  pl.setFormula(8, 6, "SUM(B8:E8)", FMT_CURRENCY);

  // Row 9: Total COGS
  pl.setVal(9, 1, "Total COGS");
  for (let c = 2; c <= 5; c++) {
    const colL = ["", "A", "B", "C", "D", "E"][c];
    pl.setFormula(9, c, `SUM(${colL}7:${colL}8)`, FMT_CURRENCY);
  }
  pl.setFormula(9, 6, "SUM(B9:E9)", FMT_CURRENCY);

  // Row 10: Gross Profit
  pl.setVal(10, 1, "Gross Profit");
  for (let c = 2; c <= 5; c++) {
    const colL = ["", "A", "B", "C", "D", "E"][c];
    pl.setFormula(10, c, `${colL}5-${colL}9`, FMT_CURRENCY);
  }
  pl.setFormula(10, 6, "SUM(B10:E10)", FMT_CURRENCY);

  // Row 11: Gross Margin %
  pl.setVal(11, 1, "Gross Margin %");
  for (let c = 2; c <= 5; c++) {
    const colL = ["", "A", "B", "C", "D", "E"][c];
    pl.setFormula(11, c, `${colL}10/${colL}5`, FMT_PCT);
  }
  // Defect (percent_row_mismatch): divides Gross Profit by Subscription Revenue instead of Total Revenue
  pl.setFormula(11, 6, broken ? "F10/F3" : "F10/F5", FMT_PCT);

  // Row 13: Payroll & Benefits
  pl.setVal(13, 1, "Payroll & Benefits");
  if (broken) {
    // Defect (cross_tab_tie): pasted hardcoded values that don't tie to Headcount!B10:F10
    pl.setVal(13, 2, 2050, FMT_CURRENCY)
      .setVal(13, 3, 2210, FMT_CURRENCY)
      .setVal(13, 4, 2400, FMT_CURRENCY)
      .setVal(13, 5, 2600, FMT_CURRENCY);
  } else {
    for (let c = 2; c <= 5; c++) {
      const colL = ["", "A", "B", "C", "D", "E"][c];
      pl.setFormula(13, c, `Headcount!${colL}10`, FMT_CURRENCY);
    }
  }
  pl.setFormula(13, 6, "SUM(B13:E13)", FMT_CURRENCY);

  // Row 14: Sales Commissions
  pl.setVal(14, 1, "Sales Commissions");
  for (let c = 2; c <= 5; c++) {
    const colL = ["", "A", "B", "C", "D", "E"][c];
    // Defect (assumption_bypass): hardcodes 0.07 instead of Assumptions!$C$6 (6.5%)
    pl.setFormula(14, c, broken ? `${colL}3*0.07` : `${colL}3*Assumptions!$C$6`, FMT_CURRENCY);
  }
  pl.setFormula(14, 6, "SUM(B14:E14)", FMT_CURRENCY);

  // Row 15: Marketing & Demand Gen
  pl.setVal(15, 1, "Marketing & Demand Gen");
  for (let c = 2; c <= 5; c++) {
    const colL = ["", "A", "B", "C", "D", "E"][c];
    if (broken && c === 4) {
      // Defect (buried_hardcode): hardcoded number typed into Summary P&L!D15 inside a row of formulas
      pl.setVal(15, 4, 1250, FMT_CURRENCY);
    } else {
      pl.setFormula(15, c, `${colL}5*Assumptions!$C$11`, FMT_CURRENCY);
    }
  }
  pl.setFormula(15, 6, "SUM(B15:E15)", FMT_CURRENCY);

  // Row 16: G&A & Facilities
  pl.setVal(16, 1, "G&A & Facilities");
  for (let c = 2; c <= 5; c++) {
    // Defect (sign_flip): flips sign to negative in Q4 (E16)
    pl.setFormula(
      16,
      c,
      broken && c === 5 ? "-Assumptions!$C$12" : "Assumptions!$C$12",
      FMT_CURRENCY,
    );
  }
  pl.setFormula(16, 6, "SUM(B16:E16)", FMT_CURRENCY);

  // Row 17: Partner & Channel Fees
  pl.setVal(17, 1, "Partner & Channel Fees");
  for (let c = 2; c <= 5; c++) {
    const colL = ["", "A", "B", "C", "D", "E"][c];
    // Defect (magic_number) + leaves Assumptions!C13 unused (stated_vs_used)
    pl.setFormula(
      17,
      c,
      broken ? `${colL}9*1.18*0.96` : `${colL}3*Assumptions!$C$13`,
      FMT_CURRENCY,
    );
  }
  pl.setFormula(17, 6, "SUM(B17:E17)", FMT_CURRENCY);

  // Row 18: ERP & Vendor Licenses
  pl.setVal(18, 1, "ERP & Vendor Licenses");
  if (broken) {
    // Defect (external_link): external workbook reference
    pl.setFormula(18, 2, `'[Q3_Actuals_Final.xlsx]ERP'!C14`, FMT_CURRENCY, 85);
  } else {
    pl.setVal(18, 2, 85, FMT_CURRENCY);
  }
  pl.setVal(18, 3, 85, FMT_CURRENCY)
    .setVal(18, 4, 90, FMT_CURRENCY)
    .setVal(18, 5, 90, FMT_CURRENCY)
    .setFormula(18, 6, "SUM(B18:E18)", FMT_CURRENCY);

  // Row 19: Travel & Events (clean) vs Hidden Executive Offsite Reserve (broken)
  if (broken) {
    // Defect (hidden_live_value): hidden row carrying live spend feeding visible Total OpEx
    pl.setVal(19, 1, "Executive Offsite Reserve")
      .setVal(19, 2, 75, FMT_CURRENCY)
      .setVal(19, 3, 75, FMT_CURRENCY)
      .setVal(19, 4, 75, FMT_CURRENCY)
      .setVal(19, 5, 75, FMT_CURRENCY)
      .setFormula(19, 6, "SUM(B19:E19)", FMT_CURRENCY)
      .hideRow(19);
  } else {
    pl.setVal(19, 1, "Travel & Events")
      .setVal(19, 2, 60, FMT_CURRENCY)
      .setVal(19, 3, 65, FMT_CURRENCY)
      .setVal(19, 4, 65, FMT_CURRENCY)
      .setVal(19, 5, 70, FMT_CURRENCY)
      .setFormula(19, 6, "SUM(B19:E19)", FMT_CURRENCY);
  }

  // Row 20: Cloud & Infrastructure
  pl.setVal(20, 1, "Cloud & Infrastructure")
    .setVal(20, 2, 140, FMT_CURRENCY)
    .setVal(20, 3, 155, FMT_CURRENCY)
    .setVal(20, 4, 170, FMT_CURRENCY)
    .setVal(20, 5, 185, FMT_CURRENCY)
    .setFormula(20, 6, "SUM(B20:E20)", FMT_CURRENCY);

  // Row 21: Total OpEx
  pl.setVal(21, 1, "Total OpEx");
  for (let c = 2; c <= 5; c++) {
    const colL = ["", "A", "B", "C", "D", "E"][c];
    // Defect (off_by_one_sum): clips Row 20 (Cloud & Infrastructure)
    pl.setFormula(21, c, broken ? `SUM(${colL}13:${colL}19)` : `SUM(${colL}13:${colL}20)`, FMT_CURRENCY);
  }
  // Defect (row_col_grid_mismatch): F21 sums vertically F13:F20 (including Cloud & Infra) while B21:E21 clip Row 20
  pl.setFormula(21, 6, broken ? "SUM(F13:F20)" : "SUM(B21:E21)", FMT_CURRENCY);

  // Row 22: EBITDA
  pl.setVal(22, 1, "EBITDA");
  for (let c = 2; c <= 5; c++) {
    const colL = ["", "A", "B", "C", "D", "E"][c];
    pl.setFormula(22, c, `${colL}10-${colL}21`, FMT_CURRENCY);
  }
  pl.setFormula(22, 6, broken ? "F10-F21" : "SUM(B22:E22)", FMT_CURRENCY);

  // Row 23: EBITDA Margin %
  pl.setVal(23, 1, "EBITDA Margin %");
  for (let c = 2; c <= 5; c++) {
    const colL = ["", "A", "B", "C", "D", "E"][c];
    pl.setFormula(23, c, `${colL}22/${colL}5`, FMT_PCT);
  }
  pl.setFormula(23, 6, "F22/F5", FMT_PCT);

  // Row 24: Capitalized Software ($K) — memo line
  pl.setVal(24, 1, "Capitalized Software ($K)");
  if (broken) {
    // Defect (unit_mismatch): raw dollars ($110,000-$125,000) typed in a $K schedule
    pl.setVal(24, 2, 110000, FMT_CURRENCY)
      .setVal(24, 3, 115000, FMT_CURRENCY)
      .setVal(24, 4, 120000, FMT_CURRENCY)
      .setVal(24, 5, 125000, FMT_CURRENCY);
  } else {
    pl.setVal(24, 2, 110, FMT_CURRENCY)
      .setVal(24, 3, 115, FMT_CURRENCY)
      .setVal(24, 4, 120, FMT_CURRENCY)
      .setVal(24, 5, 125, FMT_CURRENCY);
  }
  pl.setFormula(24, 6, "SUM(B24:E24)", FMT_CURRENCY);

  /* ---------------- Tab 2: Revenue Build ---------------- */
  const rev = new SheetBuilder("Revenue Build");
  rev.setVal(1, 1, "Revenue Build ($K) — FY27");
  rev.setVal(2, 1, "Metric ($K)")
    .setVal(2, 2, "Q1 FY27")
    .setVal(2, 3, "Q2 FY27")
    .setVal(2, 4, "Q3 FY27")
    .setVal(2, 5, "Q4 FY27")
    .setVal(2, 6, "FY27 Total");

  // Row 3: Beginning ARR
  rev.setVal(3, 1, "Beginning ARR")
    .setFormula(3, 2, "Assumptions!C3", FMT_CURRENCY)
    .setFormula(3, 3, "B7", FMT_CURRENCY)
    .setFormula(3, 4, "C7", FMT_CURRENCY)
    .setFormula(3, 5, "D7", FMT_CURRENCY);

  // Row 4: New Logo ARR
  rev.setVal(4, 1, "New Logo ARR")
    .setVal(4, 2, 2000, FMT_CURRENCY)
    .setVal(4, 3, 2200, FMT_CURRENCY)
    .setVal(4, 4, 2500, FMT_CURRENCY)
    .setVal(4, 5, 2800, FMT_CURRENCY)
    .setFormula(4, 6, "SUM(B4:E4)", FMT_CURRENCY);

  // Row 5: Expansion ARR
  rev.setVal(5, 1, "Expansion ARR")
    .setFormula(5, 2, "B3*Assumptions!$C$5", FMT_CURRENCY)
    .setFormula(5, 3, "C3*Assumptions!$C$5", FMT_CURRENCY)
    .setFormula(5, 4, "D3*Assumptions!$C$5", FMT_CURRENCY)
    // Defect (pattern_break): copy-paste in Q4 points back to D3 instead of E3
    .setFormula(5, 5, broken ? "D3*Assumptions!$C$5" : "E3*Assumptions!$C$5", FMT_CURRENCY)
    .setFormula(5, 6, "SUM(B5:E5)", FMT_CURRENCY);

  // Row 6: Churned ARR
  rev.setVal(6, 1, "Churned ARR")
    .setFormula(6, 2, "-B3*Assumptions!$C$4", FMT_CURRENCY)
    .setFormula(6, 3, "-C3*Assumptions!$C$4", FMT_CURRENCY)
    .setFormula(6, 4, "-D3*Assumptions!$C$4", FMT_CURRENCY)
    .setFormula(6, 5, "-E3*Assumptions!$C$4", FMT_CURRENCY)
    .setFormula(6, 6, "SUM(B6:E6)", FMT_CURRENCY);

  // Row 7: Ending ARR
  rev.setVal(7, 1, "Ending ARR")
    .setFormula(7, 2, "SUM(B3:B6)", FMT_CURRENCY)
    .setFormula(7, 3, "SUM(C3:C6)", FMT_CURRENCY)
    .setFormula(7, 4, "SUM(D3:D6)", FMT_CURRENCY)
    .setFormula(7, 5, "SUM(E3:E6)", FMT_CURRENCY);

  // Row 8: Subscription Revenue
  rev.setVal(8, 1, "Subscription Revenue")
    .setFormula(8, 2, "((B3+B7)/2)/4", FMT_CURRENCY)
    .setFormula(8, 3, "((C3+C7)/2)/4", FMT_CURRENCY)
    .setFormula(8, 4, "((D3+D7)/2)/4", FMT_CURRENCY)
    .setFormula(8, 5, "((E3+E7)/2)/4", FMT_CURRENCY)
    .setFormula(8, 6, "SUM(B8:E8)", FMT_CURRENCY);

  // Row 9: Services & Onboarding Revenue
  rev.setVal(9, 1, "Services & Onboarding Revenue");
  for (let c = 2; c <= 5; c++) {
    const colL = ["", "A", "B", "C", "D", "E"][c];
    // Defect (wrong_anchor): locks $B$4 across Q1-Q4 instead of relative B4..E4
    rev.setFormula(
      9,
      c,
      broken ? "$B$4*Assumptions!$C$14" : `${colL}4*Assumptions!$C$14`,
      FMT_CURRENCY,
    );
  }
  rev.setFormula(9, 6, "SUM(B9:E9)", FMT_CURRENCY);

  // Row 10: Total Revenue
  rev.setVal(10, 1, "Total Revenue")
    .setFormula(10, 2, "SUM(B8:B9)", FMT_CURRENCY)
    .setFormula(10, 3, "SUM(C8:C9)", FMT_CURRENCY)
    .setFormula(10, 4, "SUM(D8:D9)", FMT_CURRENCY)
    .setFormula(10, 5, "SUM(E8:E9)", FMT_CURRENCY);
  if (broken) {
    // Defect (subtotal_mismatch): stale hardcoded FY27 Total Revenue that doesn't foot to B10:E10
    rev.setVal(10, 6, 29500, FMT_CURRENCY);
  } else {
    rev.setFormula(10, 6, "SUM(B10:E10)", FMT_CURRENCY);
  }

  if (broken) {
    // Defect (duplicated_assumption): local hardcoded Churn Rate (3.2%) contradicting Assumptions!C4 (4.0%)
    rev.setVal(12, 1, "Quarterly Gross Churn Rate")
      .setVal(12, 2, 0.032, FMT_PCT)
      .setVal(12, 3, "Board cohort memo assumption");
    // Defect (error_value): broken #REF! formula in supporting cohort line
    rev.setVal(13, 1, "Legacy Cohort Adjustment")
      .setFormula(13, 2, "#REF!+100", FMT_CURRENCY, "#REF!");
  }

  /* ---------------- Tab 3: Headcount ---------------- */
  const hc = new SheetBuilder("Headcount");
  hc.setVal(1, 1, "Headcount & Payroll Plan ($K) — FY27");
  hc.setVal(2, 1, "Department / Cost ($K)");
  if (broken) {
    // Defect (period_alignment): shifted by 1 quarter vs Summary P&L & Revenue Build
    hc.setVal(2, 2, "Q2 FY27")
      .setVal(2, 3, "Q3 FY27")
      .setVal(2, 4, "Q4 FY27")
      .setVal(2, 5, "Q1 FY28")
      .setVal(2, 6, "FY27 Total");
  } else {
    hc.setVal(2, 2, "Q1 FY27")
      .setVal(2, 3, "Q2 FY27")
      .setVal(2, 4, "Q3 FY27")
      .setVal(2, 5, "Q4 FY27")
      .setVal(2, 6, "FY27 Total");
  }

  hc.setVal(3, 1, "R&D Headcount (FTE)")
    .setVal(3, 2, 24, FMT_INT)
    .setVal(3, 3, 26, FMT_INT)
    .setVal(3, 4, 28, FMT_INT)
    .setVal(3, 5, 30, FMT_INT);

  hc.setVal(4, 1, "S&M Headcount (FTE)")
    .setVal(4, 2, 18, FMT_INT)
    .setVal(4, 3, 20, FMT_INT)
    .setVal(4, 4, 22, FMT_INT)
    .setVal(4, 5, 24, FMT_INT);

  hc.setVal(5, 1, "G&A Headcount (FTE)")
    .setVal(5, 2, 10, FMT_INT)
    .setVal(5, 3, 10, FMT_INT)
    .setVal(5, 4, 11, FMT_INT)
    .setVal(5, 5, 12, FMT_INT);

  hc.setVal(6, 1, "Total Headcount (FTE)")
    .setFormula(6, 2, "SUM(B3:B5)", FMT_INT)
    .setFormula(6, 3, "SUM(C3:C5)", FMT_INT)
    .setFormula(6, 4, "SUM(D3:D5)", FMT_INT)
    .setFormula(6, 5, "SUM(E3:E5)", FMT_INT);

  hc.setVal(8, 1, "Base Salaries ($K)")
    .setFormula(8, 2, "B6*Assumptions!$C$10", FMT_CURRENCY)
    .setFormula(8, 3, "C6*Assumptions!$C$10", FMT_CURRENCY)
    .setFormula(8, 4, "D6*Assumptions!$C$10", FMT_CURRENCY)
    .setFormula(8, 5, "E6*Assumptions!$C$10", FMT_CURRENCY)
    .setFormula(8, 6, "SUM(B8:E8)", FMT_CURRENCY);

  hc.setVal(9, 1, "Benefits & Payroll Tax ($K)")
    .setFormula(9, 2, "B8*Assumptions!$C$9", FMT_CURRENCY)
    .setFormula(9, 3, "C8*Assumptions!$C$9", FMT_CURRENCY)
    .setFormula(9, 4, "D8*Assumptions!$C$9", FMT_CURRENCY)
    .setFormula(9, 5, "E8*Assumptions!$C$9", FMT_CURRENCY)
    .setFormula(9, 6, "SUM(B9:E9)", FMT_CURRENCY);

  hc.setVal(10, 1, "Total Payroll & Benefits ($K)")
    .setFormula(10, 2, "SUM(B8:B9)", FMT_CURRENCY)
    .setFormula(10, 3, "SUM(C8:C9)", FMT_CURRENCY)
    .setFormula(10, 4, "SUM(D8:D9)", FMT_CURRENCY)
    .setFormula(10, 5, "SUM(E8:E9)", FMT_CURRENCY)
    .setFormula(10, 6, "SUM(B10:E10)", FMT_CURRENCY);

  /* ---------------- Tab 4: Assumptions ---------------- */
  const asmp = new SheetBuilder("Assumptions");
  // Defect (stale_label): header refers to FY26 Draft v2 inside FY27 workbook
  asmp.setVal(
    1,
    1,
    broken
      ? "Acme Cloud Inc. — Model Assumptions (FY26 Draft v2)"
      : "Acme Cloud Inc. — FY27 Model Assumptions",
  );
  asmp.setVal(2, 1, "Parameter")
    .setVal(2, 2, "Unit")
    .setVal(2, 3, "FY27 Value")
    .setVal(2, 4, "Notes");

  const rows: Array<[string, string, number, string, string]> = [
    ["Beginning ARR", "$K", 24000, FMT_CURRENCY, "Opening FY27 ARR"],
    ["Quarterly Gross Churn Rate", "%", 0.04, FMT_PCT, "Quarterly gross ARR churn"],
    ["Quarterly Expansion Rate", "%", 0.055, FMT_PCT, "Quarterly net seat & tier expansion"],
    ["Sales Commission Rate", "%", 0.065, FMT_PCT, "Commission % of Subscription Revenue"],
    ["Cloud Hosting % of Revenue", "%", 0.14, FMT_PCT, "AWS / Infrastructure COGS rate"],
    ["Customer Support % of Revenue", "%", 0.08, FMT_PCT, "Support COGS rate"],
    ["Benefits & Payroll Tax Load", "%", 0.18, FMT_PCT, "Loaded on base salaries"],
    ["Avg Quarterly Base Salary", "$K", 35, FMT_CURRENCY, "Blended quarterly salary per FTE ($140K/yr)"],
    ["Marketing % of Revenue", "%", 0.15, FMT_PCT, "Demand gen & brand spend"],
    ["G&A Fixed Quarterly Base", "$K", 420, FMT_CURRENCY, "Legal, audit, finance ops"],
    ["Partner Referral Fee Rate", "%", 0.025, FMT_PCT, "Channel partner fee (% of Subscription Rev)"],
    ["Onboarding % of New ARR", "%", 0.2, FMT_PCT, "Services & implementation attach rate"],
  ];

  rows.forEach(([param, unit, val, fmt, note], idx) => {
    const r = idx + 3;
    asmp.setVal(r, 1, param).setVal(r, 2, unit).setVal(r, 3, val, fmt).setVal(r, 4, note);
  });

  const rawWb: WorkbookModel = {
    fileName: broken ? "Acme_FY27_Operating_Plan_Broken.xlsx" : "Acme_FY27_Operating_Plan_Clean.xlsx",
    sourceKind: "xlsx",
    periodLabel: "FY27 (Q1–Q4)",
    sheets: [pl.build(), rev.build(), hc.build(), asmp.build()],
    hasFormulas: true,
    missingCachedValuesCount: 0,
    staleCachedValuesCount: 0,
  };

  const hydrated = hydrateCachedValues(rawWb);

  if (broken) {
    // Defect (stale_cache): cached display values on Total OpEx (F21) & EBITDA (F22) diverge from live recomputation
    const summarySheet = hydrated.sheets[0];
    const f21 = summarySheet.cells["F21"];
    if (f21 && typeof f21.computedValue === "number") {
      f21.cachedValue = Math.round((f21.computedValue - 420) * 100) / 100;
    }
    const f22 = summarySheet.cells["F22"];
    if (f22 && typeof f22.computedValue === "number") {
      f22.cachedValue = Math.round((f22.computedValue + 420) * 100) / 100;
    }
    return evaluateWorkbook(hydrated);
  }

  return hydrated;
}

export function buildBrokenPlanWorkbook(): WorkbookModel {
  return buildOperatingPlanCore(true);
}

export function buildCleanPlanWorkbook(): WorkbookModel {
  return buildOperatingPlanCore(false);
}

export function buildValuesOnlyCsvWorkbook(): WorkbookModel {
  const clean = buildCleanPlanWorkbook();
  const csv = serializeWorkbookToCsv(clean, 0);
  const parsed = parseCsvText(csv, "Acme_FY27_Summary_PL_Export.csv");
  return evaluateWorkbook(parsed);
}

export interface SanityFixturePreset {
  id: "broken-fy27" | "clean-fy27" | "values-only-csv";
  name: string;
  description: string;
  fileName: string;
  sourceKind: "xlsx" | "csv";
  build: () => WorkbookModel;
}

export const SANITY_FIXTURE_PRESETS: SanityFixturePreset[] = [
  {
    id: "broken-fy27",
    name: "FY27 Operating Plan (Broken — 20 planted defects)",
    description:
      "4-tab SaaS FY27 Operating Plan containing realistic FP&A defects across all 5 Aleph sanity categories: #REF!, pattern break, wrong-anchor $B$4, off-by-one SUM, buried hardcode, magic numbers, assumption bypass, stale cached totals, cross-tab tie break, margin mismatch, grid mismatch, duplicated churn, shifted periods, $K vs $ unit mismatch, unused assumption, hidden live spend, stale FY26 Draft v2 label, sign flip, and external workbook link.",
    fileName: "Acme_FY27_Operating_Plan_Broken.xlsx",
    sourceKind: "xlsx",
    build: buildBrokenPlanWorkbook,
  },
  {
    id: "clean-fy27",
    name: "FY27 Operating Plan (Clean — Ties to Zero)",
    description:
      "Exact same 4-tab SaaS FY27 Operating Plan with every defect resolved: all formulas intact, cached values matching live recomputation, all cross-tab ties footing cleanly, and 0 findings across all 5 Aleph categories.",
    fileName: "Acme_FY27_Operating_Plan_Clean.xlsx",
    sourceKind: "xlsx",
    build: buildCleanPlanWorkbook,
  },
  {
    id: "values-only-csv",
    name: "FY27 Summary P&L (Values-Only CSV Export)",
    description:
      "Values-only CSV export of Summary P&L without formulas. Demonstrates honest Limited Pass verdict with formula-dependent categories marked not_assessable and never reported as Reviewed clean.",
    fileName: "Acme_FY27_Summary_PL_Export.csv",
    sourceKind: "csv",
    build: buildValuesOnlyCsvWorkbook,
  },
];
