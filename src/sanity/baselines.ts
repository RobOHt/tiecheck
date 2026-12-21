import type {
  CategoryStatus,
  CellRecord,
  SanityCategory,
  SanityFinding,
  SanityReport,
  SanityVerdictCode,
  SheetModel,
  WorkbookModel,
} from "../types.js";
import { isExcelError } from "../workbook/evaluator.js";
import { formatCellRef } from "../workbook/parser.js";
import { ALL_SANITY_CATEGORIES, formatSanityReportMarkdown } from "./auditor.js";

function findHeaderAndCols(sheet: SheetModel): {
  headerRow: number;
  periodCols: number[];
  totalCol: number | null;
} {
  for (let r = 1; r <= Math.min(6, sheet.maxRow); r++) {
    const periodCols: number[] = [];
    let totalCol: number | null = null;
    for (let c = 1; c <= sheet.maxCol; c++) {
      const cell = sheet.cells[formatCellRef(r, c)];
      if (!cell || typeof cell.cachedValue !== "string") continue;
      const txt = cell.cachedValue.trim();
      if (/^Q[1-4](?:[\s\-_/']*(?:FY)?\d{2,4})?$/i.test(txt)) {
        periodCols.push(c);
      } else if (/\b(total|fy\d{2,4}|annual)\b/i.test(txt)) {
        totalCol = c;
      }
    }
    if (periodCols.length >= 2) {
      return { headerRow: r, periodCols, totalCol };
    }
  }
  return { headerRow: -1, periodCols: [], totalCol: null };
}

function getRowLabel(sheet: SheetModel, row: number): string {
  const c1 = sheet.cells[formatCellRef(row, 1)];
  if (c1 && typeof c1.cachedValue === "string") return c1.cachedValue.trim();
  return "";
}

/**
 * Honest simulation of loading a workbook with `data_only=True` ONLY:
 * - Reads only cached display values (never inspects formulas, never recomputes live values)
 * - Blind to buried hardcodes, magic numbers, assumption bypasses, pattern breaks, wrong anchors,
 *   stale cached values, hidden rows/cols, external links, duplicated assumptions, and period shifts.
 * - Only checks visible error strings (#REF!, #DIV/0!, etc.) and basic visible cached subtotal sums.
 */
export function auditWorkbookValuesOnlyBaseline(wb: WorkbookModel): SanityReport {
  const findings: SanityFinding[] = [];
  let totalCells = 0;

  wb.sheets.forEach((sheet, sheetIndex) => {
    const hiddenRows = new Set(sheet.hiddenRows);
    const hiddenCols = new Set(sheet.hiddenCols);
    const { headerRow, periodCols, totalCol } = findHeaderAndCols(sheet);

    const ordered = Object.values(sheet.cells).sort((a, b) =>
      a.row !== b.row ? a.row - b.row : a.col - b.col,
    );

    for (const cell of ordered) {
      totalCells++;
      if (hiddenRows.has(cell.row) || hiddenCols.has(cell.col)) continue;
      if (isExcelError(cell.cachedValue)) {
        findings.push({
          id: `V-${String(findings.length + 1).padStart(3, "0")}`,
          category: "Formula integrity",
          checkId: "error_value",
          severity: "wrong_now",
          sheet: sheet.name,
          cell: cell.address,
          location: `${sheet.name}!${cell.address}`,
          issue: `Visible cached error value ${cell.cachedValue}.`,
          fix: `Inspect ${sheet.name}!${cell.address}.`,
          evidence: { cachedValue: cell.cachedValue },
        });
      }
    }

    // Basic visible total-column arithmetic check on cached values only
    if (totalCol && periodCols.length >= 2) {
      for (let r = headerRow + 1; r <= sheet.maxRow; r++) {
        if (hiddenRows.has(r)) continue;
        const label = getRowLabel(sheet, r);
        if (!label || /\b(beginning|ending|margin|%|fte|headcount)\b/i.test(label)) continue;
        const totCell = sheet.cells[formatCellRef(r, totalCol)];
        if (!totCell || typeof totCell.cachedValue !== "number") continue;
        if (totCell.numberFormat?.includes("%")) continue;

        const pVals: number[] = [];
        for (const c of periodCols) {
          if (hiddenCols.has(c)) continue;
          const pc = sheet.cells[formatCellRef(r, c)];
          if (pc && typeof pc.cachedValue === "number") pVals.push(pc.cachedValue);
        }
        if (pVals.length !== periodCols.length) continue;
        const sum = pVals.reduce((a, b) => a + b, 0);
        if (Math.abs(totCell.cachedValue - sum) > 0.05) {
          findings.push({
            id: `V-${String(findings.length + 1).padStart(3, "0")}`,
            category: "Ties & totals",
            checkId: "subtotal_mismatch",
            severity: "wrong_now",
            sheet: sheet.name,
            cell: totCell.address,
            location: `${sheet.name}!${totCell.address}`,
            issue: `Cached total ${totCell.cachedValue} does not equal sum of visible period values (${sum.toFixed(1)}).`,
            fix: `Check total in ${sheet.name}!${totCell.address}.`,
            evidence: { cachedValue: totCell.cachedValue },
          });
        }
      }
    }

    // Silence unused sheetIndex warning while keeping tab order deterministic
    void sheetIndex;
  });

  const categoryStatuses: CategoryStatus[] = ALL_SANITY_CATEGORIES.map((category) => {
    const count = findings.filter((f) => f.category === category).length;
    if (count > 0) return { category, state: "findings", findingCount: count };
    if (category === "Ties & totals") {
      return { category, state: "clean", findingCount: 0 };
    }
    return {
      category,
      state: "not_assessable",
      findingCount: 0,
      reason: "Values-only baseline loaded cached values only (data_only=True); formulas and workbook metadata were not inspected.",
    };
  });

  const reviewedClean = categoryStatuses
    .filter((cs) => cs.state === "clean")
    .map((cs) => cs.category);

  const wrongNow = findings.filter((f) => f.severity === "wrong_now").length;
  const fragile = findings.filter((f) => f.severity === "fragile").length;
  const verdict: SanityVerdictCode = wrongNow > 0 ? "dont_send" : "limited_pass";
  const verdictLabel =
    verdict === "dont_send"
      ? "🔴 Don't send yet — it produces wrong numbers"
      : "⚪ Limited pass — values-only input; formula-level checks did not run";

  const report: SanityReport = {
    modelName: wb.fileName,
    tabs: wb.sheets.map((s) => s.name),
    periodCovered: wb.periodLabel ?? "Unspecified period",
    sourceKind: wb.sourceKind,
    verdict,
    verdictLabel,
    verdictRationale:
      wrongNow > 0
        ? `Values-only scan found ${wrongNow} visible error/total issue(s); formula-level checks did not run.`
        : "Values-only scan checked visible cached totals only; formulas were not inspected.",
    findings,
    categoryStatuses,
    reviewedClean,
    fixFirst: findings.slice(0, 3),
    whatPassCantSee: [
      "Values-only baseline read cached values only (data_only=True); formula integrity, buried hardcodes, stale caches, hidden rows, and cross-tab links were not inspected.",
    ],
    markdown: "",
    stats: {
      wrongNow,
      fragile,
      totalCells,
      formulaCells: 0,
      staleCacheCells: 0,
      missingCacheCells: 0,
    },
  };

  report.markdown = formatSanityReportMarkdown(report);
  return report;
}

/**
 * Honest simulation of a permissive, superficial unverified pass:
 * - Checks only obvious visible #REF!/#DIV/0! errors and simple vertical cached sum mismatches
 * - Misses stale cached values, hidden live rows, assumption bypasses, wrong-anchor drags,
 *   pattern breaks, period header shifts, buried hardcodes, magic numbers, external links,
 *   unit mismatches, and sign flips.
 * - Erroneously marks unrun CSV/values-only categories as "clean" in `reviewedClean` and
 *   issues a ✅ "clean" verdict on clean CSVs (violating Aleph's Limited Pass rule).
 */
export function auditWorkbookPermissiveBaseline(wb: WorkbookModel): SanityReport {
  const findings: SanityFinding[] = [];
  let totalCells = 0;
  let formulaCells = 0;

  for (const sheet of wb.sheets) {
    const hiddenRows = new Set(sheet.hiddenRows);
    const hiddenCols = new Set(sheet.hiddenCols);
    const { headerRow, periodCols, totalCol } = findHeaderAndCols(sheet);

    const ordered = Object.values(sheet.cells).sort((a, b) =>
      a.row !== b.row ? a.row - b.row : a.col - b.col,
    );

    for (const cell of ordered) {
      totalCells++;
      if (cell.formula) formulaCells++;
      if (hiddenRows.has(cell.row) || hiddenCols.has(cell.col)) continue;

      if (
        cell.cachedValue === "#REF!" ||
        cell.cachedValue === "#DIV/0!" ||
        cell.formula?.includes("#REF!")
      ) {
        findings.push({
          id: `P-${String(findings.length + 1).padStart(3, "0")}`,
          category: "Formula integrity",
          checkId: "error_value",
          severity: "wrong_now",
          sheet: sheet.name,
          cell: cell.address,
          location: `${sheet.name}!${cell.address}`,
          issue: `Obvious formula error ${String(cell.cachedValue ?? "#REF!")}.`,
          fix: `Fix broken reference in ${sheet.name}!${cell.address}.`,
          evidence: {
            formula: cell.formula ? `=${cell.formula}` : undefined,
            cachedValue: cell.cachedValue,
          },
        });
      }
    }

    // Simple horizontal cached-value check on Total rows only
    if (totalCol && periodCols.length >= 2) {
      for (let r = headerRow + 1; r <= sheet.maxRow; r++) {
        if (hiddenRows.has(r)) continue;
        const label = getRowLabel(sheet, r);
        if (!/^total\b/i.test(label)) continue;
        const totCell = sheet.cells[formatCellRef(r, totalCol)];
        if (!totCell || typeof totCell.cachedValue !== "number") continue;

        const pVals: number[] = [];
        for (const c of periodCols) {
          const pc = sheet.cells[formatCellRef(r, c)];
          if (pc && typeof pc.cachedValue === "number") pVals.push(pc.cachedValue);
        }
        if (pVals.length !== periodCols.length) continue;
        const sum = pVals.reduce((a, b) => a + b, 0);
        if (Math.abs(totCell.cachedValue - sum) > 0.5) {
          findings.push({
            id: `P-${String(findings.length + 1).padStart(3, "0")}`,
            category: "Ties & totals",
            checkId: "subtotal_mismatch",
            severity: "wrong_now",
            sheet: sheet.name,
            cell: totCell.address,
            location: `${sheet.name}!${totCell.address}`,
            issue: `Total row "${label}" cached value ${totCell.cachedValue} differs from row sum ${sum.toFixed(1)}.`,
            fix: `Fix total at ${sheet.name}!${totCell.address}.`,
            evidence: { cachedValue: totCell.cachedValue },
          });
        }
      }
    }
  }

  // Permissive anti-pattern: marks every category without findings as "clean" even when checks couldn't run (e.g. CSV)
  const categoryStatuses: CategoryStatus[] = ALL_SANITY_CATEGORIES.map((category) => {
    const count = findings.filter((f) => f.category === category).length;
    if (count > 0) return { category, state: "findings", findingCount: count };
    return { category, state: "clean", findingCount: 0 };
  });

  const reviewedClean: SanityCategory[] = categoryStatuses
    .filter((cs) => cs.state === "clean")
    .map((cs) => cs.category);

  const wrongNow = findings.filter((f) => f.severity === "wrong_now").length;
  const fragile = findings.filter((f) => f.severity === "fragile").length;
  const verdict: SanityVerdictCode = wrongNow > 0 ? "dont_send" : "clean";
  const verdictLabel =
    verdict === "dont_send"
      ? "🔴 Don't send yet — it produces wrong numbers"
      : "✅ Ties clean, safe to send";

  const report: SanityReport = {
    modelName: wb.fileName,
    tabs: wb.sheets.map((s) => s.name),
    periodCovered: wb.periodLabel ?? "Unspecified period",
    sourceKind: wb.sourceKind,
    verdict,
    verdictLabel,
    verdictRationale:
      wrongNow > 0
        ? `Superficial scan found ${wrongNow} obvious error(s).`
        : "Looks clean based on visible totals.",
    findings,
    categoryStatuses,
    reviewedClean,
    fixFirst: findings.slice(0, 3),
    whatPassCantSee: [
      "Internal consistency does not verify agreement with external source systems.",
    ],
    markdown: "",
    stats: {
      wrongNow,
      fragile,
      totalCells,
      formulaCells,
      staleCacheCells: 0,
      missingCacheCells: 0,
    },
  };

  report.markdown = formatSanityReportMarkdown(report);
  return report;
}
