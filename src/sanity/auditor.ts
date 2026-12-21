import type {
  CategoryStatus,
  CellRecord,
  CellValue,
  SanityCategory,
  SanityCheckId,
  SanityFinding,
  SanityReport,
  SanitySeverity,
  SanityVerdictCode,
  SheetModel,
  WorkbookModel,
} from "../types.js";
import {
  analyzeFormula,
  evaluateWorkbook,
  isExcelError,
  normalizeFormulaR1C1,
} from "../workbook/evaluator.js";
import { formatCellRef, parseCellRef } from "../workbook/parser.js";

export const ALL_SANITY_CATEGORIES: readonly SanityCategory[] = [
  "Formula integrity",
  "Buried hardcodes",
  "Ties & totals",
  "Cross-tab consistency",
  "Hygiene",
] as const;

const BENIGN_MAGIC_NUMBERS = new Set<number>([0, 1, -1, 2, 4, 12, 100, 365]);

interface SheetContext {
  sheetIndex: number;
  sheet: SheetModel;
  isAssumptionsTab: boolean;
  unitHint: "K" | "M" | null;
  headerRow: number;
  periodCols: number[]; // sorted 1-indexed columns with period headers
  periodLabels: Map<number, string>; // col -> normalized period label
  totalCol: number | null;
  rowLabels: Map<number, string>;
}

interface AssumptionEntry {
  sheetName: string;
  sheetIndex: number;
  row: number;
  col: number;
  address: string;
  label: string;
  normLabel: string;
  tokens: string[];
  value: number;
  isPercent: boolean;
  isOnAssumptionsTab: boolean;
}

interface DraftFinding {
  category: SanityCategory;
  checkId: SanityCheckId;
  severity: SanitySeverity;
  sheetIndex: number;
  sheet: string;
  startRow: number;
  startCol: number;
  cell: string;
  issue: string;
  fix: string;
  evidence?: SanityFinding["evidence"];
}

/* ===========================
 * Normalization & Layout Helpers
 * =========================== */

function getLiveValue(cell: CellRecord | undefined): CellValue {
  if (!cell) return null;
  if (cell.computedValue !== undefined) return cell.computedValue;
  return cell.cachedValue;
}

function getNumericValue(cell: CellRecord | undefined): number | null {
  const v = getLiveValue(cell);
  return typeof v === "number" && Number.isFinite(v) ? v : null;
}

function fmtNum(n: number): string {
  const abs = Math.abs(n);
  if (abs >= 1000) {
    return n.toLocaleString("en-US", { maximumFractionDigits: 1 });
  }
  if (Number.isInteger(n)) return String(n);
  return n.toFixed(2);
}

function fmtPct(n: number): string {
  return `${(n * 100).toFixed(1)}%`;
}

function normalizeLabel(text: string): string {
  return text
    .toLowerCase()
    .replace(/\([^)]*\)/g, " ")
    .replace(/[^a-z0-9%]+/g, " ")
    .replace(/\s+/g, " ")
    .trim();
}

function stemToken(token: string): string {
  if (token.length > 4 && token.endsWith("s") && !token.endsWith("ss")) {
    return token.slice(0, -1);
  }
  return token;
}

const STOP_WORDS = new Set([
  "of",
  "the",
  "and",
  "for",
  "to",
  "in",
  "on",
  "a",
  "an",
  "per",
  "rate",
  "total",
  "subtotal",
  "quarterly",
  "annual",
  "monthly",
  "avg",
  "average",
  "fixed",
  "base",
  "load",
]);

function extractMeaningfulTokens(text: string): string[] {
  const norm = normalizeLabel(text);
  return norm
    .split(" ")
    .map((t) => stemToken(t))
    .filter((t) => t.length >= 2 && !STOP_WORDS.has(t));
}

function isPeriodHeaderText(text: string): boolean {
  const t = text.trim();
  if (!t) return false;
  return (
    /^Q[1-4](?:[\s\-_/']*(?:FY)?\d{2,4})?$/i.test(t) ||
    /^FY\d{2,4}[\s\-_/]*Q[1-4]$/i.test(t) ||
    /^(?:Jan|Feb|Mar|Apr|May|Jun|Jul|Aug|Sep|Oct|Nov|Dec)(?:[\s\-_/']*\d{2,4})?$/i.test(t) ||
    /^20\d{2}[-/]Q[1-4]$/i.test(t) ||
    /^20\d{2}[-/](?:0?[1-9]|1[0-2])$/i.test(t) ||
    /^Month\s*\d+$/i.test(t) ||
    /^M[1-9]\d?$/i.test(t)
  );
}

function normalizePeriodHeader(text: string): string {
  const t = text.trim().toUpperCase().replace(/\s+/g, " ");
  const qFy = /^Q([1-4])[\s\-_/']*(?:FY)?(\d{2,4})$/.exec(t);
  if (qFy) {
    const yr = qFy[2].length === 4 ? qFy[2].slice(2) : qFy[2];
    return `Q${qFy[1]} FY${yr}`;
  }
  const fyQ = /^FY(\d{2,4})[\s\-_/]*Q([1-4])$/.exec(t);
  if (fyQ) {
    const yr = fyQ[1].length === 4 ? fyQ[1].slice(2) : fyQ[1];
    return `Q${fyQ[2]} FY${yr}`;
  }
  return t;
}

function isTotalHeaderText(text: string): boolean {
  const t = text.trim();
  if (isPeriodHeaderText(t)) return false;
  return /\b(total|fy\d{2,4}|full\s*year|annual|ytd)\b/i.test(t);
}

function isTotalRowLabel(label: string): boolean {
  return /^(total|subtotal|grand\s+total)\b/i.test(label.trim());
}

function isDerivedProfitRowLabel(label: string): boolean {
  return /^(gross\s+profit|ebitda|operating\s+income|ebit|net\s+income)\b/i.test(label.trim());
}

function isBalanceOrNonFlowRowLabel(label: string): boolean {
  return /\b(beginning|opening|ending|closing|headcount|fte|margin|%|rate|ratio|price|arpu|acv|cac|ltv)\b/i.test(
    label,
  );
}

function formatRange(sheet: string, r1: number, c1: number, r2: number, c2: number): string {
  const a = formatCellRef(r1, c1);
  const b = formatCellRef(r2, c2);
  return a === b ? `${sheet}!${a}` : `${sheet}!${a}:${b}`;
}

function rangeCellStr(r1: number, c1: number, r2: number, c2: number): string {
  const a = formatCellRef(r1, c1);
  const b = formatCellRef(r2, c2);
  return a === b ? a : `${a}:${b}`;
}

function buildSheetContext(sheet: SheetModel, sheetIndex: number): SheetContext {
  const isAssumptionsTab = /assumption|driver|input|param|config/i.test(sheet.name);

  let unitHint: "K" | "M" | null = null;
  if (/\(\$K\)|in\s+thousands|\(\$000s?\)/i.test(sheet.name)) unitHint = "K";
  else if (/\(\$M\)|in\s+millions/i.test(sheet.name)) unitHint = "M";

  const rowLabels = new Map<number, string>();
  for (let r = 1; r <= sheet.maxRow; r++) {
    for (let c = 1; c <= Math.min(2, sheet.maxCol); c++) {
      const cell = sheet.cells[formatCellRef(r, c)];
      if (cell && typeof cell.cachedValue === "string" && cell.cachedValue.trim().length > 0) {
        const txt = cell.cachedValue.trim();
        rowLabels.set(r, txt);
        if (r <= 3 && !unitHint) {
          if (/\(\$K\)|in\s+thousands|\(\$000s?\)/i.test(txt)) unitHint = "K";
          else if (/\(\$M\)|in\s+millions/i.test(txt)) unitHint = "M";
        }
        break;
      }
    }
  }

  let headerRow = -1;
  let periodCols: number[] = [];
  let periodLabels = new Map<number, string>();
  let totalCol: number | null = null;

  for (let r = 1; r <= Math.min(6, sheet.maxRow); r++) {
    const foundPeriodCols: number[] = [];
    const foundLabels = new Map<number, string>();
    let foundTotalCol: number | null = null;

    for (let c = 1; c <= sheet.maxCol; c++) {
      const cell = sheet.cells[formatCellRef(r, c)];
      if (!cell || typeof cell.cachedValue !== "string") continue;
      const txt = cell.cachedValue.trim();
      if (isPeriodHeaderText(txt)) {
        foundPeriodCols.push(c);
        foundLabels.set(c, normalizePeriodHeader(txt));
      } else if (isTotalHeaderText(txt)) {
        foundTotalCol = c;
      }
    }

    if (foundPeriodCols.length >= 2) {
      headerRow = r;
      periodCols = foundPeriodCols;
      periodLabels = foundLabels;
      totalCol = foundTotalCol;
      break;
    }
  }

  return {
    sheetIndex,
    sheet,
    isAssumptionsTab,
    unitHint,
    headerRow,
    periodCols,
    periodLabels,
    totalCol,
    rowLabels,
  };
}

function getDataColsForRow(ctx: SheetContext, row: number): number[] {
  if (ctx.periodCols.length > 0) return ctx.periodCols;
  const cols: number[] = [];
  for (let c = 2; c <= ctx.sheet.maxCol; c++) {
    if (c === ctx.totalCol) continue;
    const cell = ctx.sheet.cells[formatCellRef(row, c)];
    if (cell && (cell.formula || typeof cell.cachedValue === "number")) {
      cols.push(c);
    }
  }
  return cols;
}

function extractAssumptions(contexts: SheetContext[]): AssumptionEntry[] {
  const entries: AssumptionEntry[] = [];

  for (const ctx of contexts) {
    for (let r = 1; r <= ctx.sheet.maxRow; r++) {
      if (r === ctx.headerRow || r === 1) continue;
      const label = ctx.rowLabels.get(r);
      if (!label) continue;
      if (isTotalRowLabel(label) || isDerivedProfitRowLabel(label)) continue;

      if (ctx.isAssumptionsTab) {
        // Find the numeric scalar input cell in this row (typically col 3 or col 2)
        for (let c = 2; c <= Math.min(4, ctx.sheet.maxCol); c++) {
          const cell = ctx.sheet.cells[formatCellRef(r, c)];
          if (cell && !cell.formula && typeof cell.cachedValue === "number") {
            const unitCell = ctx.sheet.cells[formatCellRef(r, 2)];
            const isPercent =
              Boolean(cell.numberFormat?.includes("%")) ||
              (typeof unitCell?.cachedValue === "string" && unitCell.cachedValue.trim() === "%");
            entries.push({
              sheetName: ctx.sheet.name,
              sheetIndex: ctx.sheetIndex,
              row: r,
              col: c,
              address: cell.address,
              label,
              normLabel: normalizeLabel(label),
              tokens: extractMeaningfulTokens(label),
              value: cell.cachedValue,
              isPercent,
              isOnAssumptionsTab: true,
            });
            break;
          }
        }
      } else {
        // Standalone scalar parameter row on a non-Assumptions tab:
        // Exactly ONE numeric input cell in the row (not a multi-period time series), and no formula cells in the row
        const numericInputs: CellRecord[] = [];
        let hasFormulaInRow = false;
        for (let c = 2; c <= ctx.sheet.maxCol; c++) {
          const cell = ctx.sheet.cells[formatCellRef(r, c)];
          if (!cell) continue;
          if (cell.formula) hasFormulaInRow = true;
          else if (typeof cell.cachedValue === "number") numericInputs.push(cell);
        }
        if (!hasFormulaInRow && numericInputs.length === 1) {
          const cell = numericInputs[0];
          entries.push({
            sheetName: ctx.sheet.name,
            sheetIndex: ctx.sheetIndex,
            row: r,
            col: cell.col,
            address: cell.address,
            label,
            normLabel: normalizeLabel(label),
            tokens: extractMeaningfulTokens(label),
            value: cell.cachedValue as number,
            isPercent: Boolean(cell.numberFormat?.includes("%")),
            isOnAssumptionsTab: false,
          });
        }
      }
    }
  }

  return entries;
}

function buildReferenceGraph(wb: WorkbookModel, contexts: SheetContext[]) {
  // Map of targetCellKey ("sheetlower!ADDR") -> array of referencing cells
  const referencedBy = new Map<
    string,
    Array<{
      sheetIndex: number;
      sheetName: string;
      row: number;
      col: number;
      address: string;
      isVisible: boolean;
    }>
  >();

  const sheetByLower = new Map<string, SheetContext>();
  for (const ctx of contexts) {
    sheetByLower.set(ctx.sheet.name.toLowerCase(), ctx);
  }

  const addEdge = (
    targetSheet: string,
    targetAddr: string,
    source: {
      sheetIndex: number;
      sheetName: string;
      row: number;
      col: number;
      address: string;
      isVisible: boolean;
    },
  ) => {
    const key = `${targetSheet.toLowerCase()}!${targetAddr.toUpperCase()}`;
    const list = referencedBy.get(key);
    if (list) list.push(source);
    else referencedBy.set(key, [source]);
  };

  for (const ctx of contexts) {
    const hiddenRowSet = new Set(ctx.sheet.hiddenRows);
    const hiddenColSet = new Set(ctx.sheet.hiddenCols);

    for (const cell of Object.values(ctx.sheet.cells)) {
      if (!cell.formula) continue;
      const meta = analyzeFormula(cell.formula, ctx.sheet.name);
      const isVisible = !hiddenRowSet.has(cell.row) && !hiddenColSet.has(cell.col);
      const src = {
        sheetIndex: ctx.sheetIndex,
        sheetName: ctx.sheet.name,
        row: cell.row,
        col: cell.col,
        address: cell.address,
        isVisible,
      };

      for (const ref of meta.cellRefs) {
        if (ref.isExternal) continue;
        if (!sheetByLower.has(ref.sheet.toLowerCase())) continue;
        addEdge(ref.sheet, formatCellRef(ref.row, ref.col), src);
      }
      for (const rng of meta.rangeRefs) {
        if (rng.isExternal) continue;
        if (!sheetByLower.has(rng.sheet.toLowerCase())) continue;
        // Cap expansion to prevent blowup on giant ranges
        const maxCells = 5000;
        let expanded = 0;
        for (let r = rng.startRow; r <= rng.endRow && expanded < maxCells; r++) {
          for (let c = rng.startCol; c <= rng.endCol && expanded < maxCells; c++) {
            addEdge(rng.sheet, formatCellRef(r, c), src);
            expanded++;
          }
        }
      }
    }
  }

  return referencedBy;
}

function getDominantFiscalYear(contexts: SheetContext[]): number | null {
  const counts = new Map<number, number>();
  for (const ctx of contexts) {
    for (const label of ctx.periodLabels.values()) {
      const m = /FY(\d{2})/.exec(label);
      if (m) {
        const yr = 2000 + Number.parseInt(m[1], 10);
        counts.set(yr, (counts.get(yr) ?? 0) + 1);
      }
      const m4 = /\b(20\d{2})\b/.exec(label);
      if (m4) {
        const yr = Number.parseInt(m4[1], 10);
        counts.set(yr, (counts.get(yr) ?? 0) + 1);
      }
    }
    if (ctx.totalCol && ctx.headerRow > 0) {
      const hdr = ctx.sheet.cells[formatCellRef(ctx.headerRow, ctx.totalCol)];
      if (hdr && typeof hdr.cachedValue === "string") {
        const m = /\bFY(\d{2,4})\b/i.exec(hdr.cachedValue);
        if (m) {
          const yr = m[1].length === 4 ? Number.parseInt(m[1], 10) : 2000 + Number.parseInt(m[1], 10);
          counts.set(yr, (counts.get(yr) ?? 0) + 2);
        }
      }
    }
  }

  let bestYr: number | null = null;
  let bestCount = 0;
  for (const [yr, count] of counts.entries()) {
    if (count > bestCount) {
      bestYr = yr;
      bestCount = count;
    }
  }
  return bestYr;
}

/* ===========================
 * Main Audit Engine
 * =========================== */

export function auditWorkbook(wb: WorkbookModel): SanityReport {
  const evaluated = evaluateWorkbook(wb);
  const contexts = evaluated.sheets.map((s, idx) => buildSheetContext(s, idx));
  const assumptions = extractAssumptions(contexts);
  const referencedBy = buildReferenceGraph(evaluated, contexts);

  const drafts: DraftFinding[] = [];
  const offByOneCells = new Set<string>(); // "sheetIdx!row,col"
  const wrongAnchorRows = new Set<string>(); // "sheetIdx!row"
  const signFlipCells = new Set<string>(); // "sheetIdx!row,col"
  const assumptionBypassCells = new Set<string>(); // "sheetIdx!row,col"
  const externalLinkCells = new Set<string>(); // "sheetIdx!row,col"
  const gridMismatchCells = new Set<string>(); // "sheetIdx!row,col"

  /* -------------------------------------------------
   * Pre-pass: Detect external links & sign flips
   * (so Formula Integrity doesn't duplicate them as pattern breaks)
   * ------------------------------------------------- */
  if (evaluated.hasFormulas) {
    for (const ctx of contexts) {
      for (const cell of Object.values(ctx.sheet.cells)) {
        if (!cell.formula) continue;
        const meta = analyzeFormula(cell.formula, ctx.sheet.name);
        if (meta.externalLinks.length > 0) {
          externalLinkCells.add(`${ctx.sheetIndex}!${cell.row},${cell.col}`);
        }
      }
    }
  }

  // Detect sign flips across period rows
  for (const ctx of contexts) {
    if (ctx.isAssumptionsTab) continue;
    for (let r = 1; r <= ctx.sheet.maxRow; r++) {
      if (r === ctx.headerRow || r === 1) continue;
      const label = ctx.rowLabels.get(r) ?? "";
      // Skip profit/cash/variance/growth rows that legitimately cross zero
      if (
        /\b(ebitda|net\s+income|operating\s+income|ebit|cash\s+flow|fcf|variance|delta|change|net\s+new|profit|margin|growth|adjustment|burn)\b/i.test(
          label,
        )
      ) {
        continue;
      }
      const cols = getDataColsForRow(ctx, r);
      if (cols.length < 3) continue;

      const positives: CellRecord[] = [];
      const negatives: CellRecord[] = [];
      for (const c of cols) {
        const cell = ctx.sheet.cells[formatCellRef(r, c)];
        const val = getNumericValue(cell);
        if (val === null || Math.abs(val) < 1e-6) continue;
        if (val > 0) positives.push(cell!);
        else negatives.push(cell!);
      }

      if (positives.length >= 2 && negatives.length === 1) {
        const flipped = negatives[0];
        signFlipCells.add(`${ctx.sheetIndex}!${flipped.row},${flipped.col}`);
        drafts.push({
          category: "Hygiene",
          checkId: "sign_flip",
          severity: "wrong_now",
          sheetIndex: ctx.sheetIndex,
          sheet: ctx.sheet.name,
          startRow: flipped.row,
          startCol: flipped.col,
          cell: flipped.address,
          issue: `"${label || `Row ${r}`}" flips sign to ${fmtNum(getNumericValue(flipped) ?? 0)} while sibling periods are positive (${positives.map((p) => fmtNum(getNumericValue(p) ?? 0)).join(", ")}).`,
          fix: `Align ${ctx.sheet.name}!${flipped.address} to the positive sign convention used in ${positives[0].address}:${positives[positives.length - 1].address}.`,
          evidence: {
            formula: flipped.formula ? `=${flipped.formula}` : undefined,
            computedValue: getLiveValue(flipped),
            neighborSample: positives.map((p) => `${p.address}=${fmtNum(getNumericValue(p) ?? 0)}`),
          },
        });
      } else if (negatives.length >= 2 && positives.length === 1) {
        const flipped = positives[0];
        signFlipCells.add(`${ctx.sheetIndex}!${flipped.row},${flipped.col}`);
        drafts.push({
          category: "Hygiene",
          checkId: "sign_flip",
          severity: "wrong_now",
          sheetIndex: ctx.sheetIndex,
          sheet: ctx.sheet.name,
          startRow: flipped.row,
          startCol: flipped.col,
          cell: flipped.address,
          issue: `"${label || `Row ${r}`}" flips sign to +${fmtNum(getNumericValue(flipped) ?? 0)} while sibling periods are negative.`,
          fix: `Align ${ctx.sheet.name}!${flipped.address} to the negative sign convention used across the rest of the row.`,
          evidence: {
            formula: flipped.formula ? `=${flipped.formula}` : undefined,
            computedValue: getLiveValue(flipped),
            neighborSample: negatives.map((n) => `${n.address}=${fmtNum(getNumericValue(n) ?? 0)}`),
          },
        });
      }
    }
  }

  /* =================================================
   * CATEGORY 1: FORMULA INTEGRITY
   * ================================================= */

  // 1a. Error values (runs on all cells including hidden rows/cols, even in CSV)
  for (const ctx of contexts) {
    const hiddenRowSet = new Set(ctx.sheet.hiddenRows);
    const hiddenColSet = new Set(ctx.sheet.hiddenCols);
    const orderedCells = Object.values(ctx.sheet.cells).sort((a, b) =>
      a.row !== b.row ? a.row - b.row : a.col - b.col,
    );
    for (const cell of orderedCells) {
      const err =
        cell.error ??
        (isExcelError(cell.computedValue) ? cell.computedValue : undefined) ??
        (isExcelError(cell.cachedValue) ? cell.cachedValue : undefined);
      if (!err) continue;

      const isHidden = hiddenRowSet.has(cell.row) || hiddenColSet.has(cell.col);
      drafts.push({
        category: "Formula integrity",
        checkId: "error_value",
        severity: "wrong_now",
        sheetIndex: ctx.sheetIndex,
        sheet: ctx.sheet.name,
        startRow: cell.row,
        startCol: cell.col,
        cell: cell.address,
        issue: `Cell evaluates to ${err}${isHidden ? " (in hidden row/column)" : ""}${cell.formula ? ` from formula =${cell.formula}` : ""}.`,
        fix: `Repair the broken reference or divisor in ${ctx.sheet.name}!${cell.address} and confirm dependent totals recalculate cleanly.`,
        evidence: {
          formula: cell.formula ? `=${cell.formula}` : undefined,
          cachedValue: cell.cachedValue,
          computedValue: cell.computedValue,
        },
      });
    }
  }

  if (evaluated.hasFormulas) {
    // 1b. Wrong-anchor references across dragged rows
    for (const ctx of contexts) {
      if (ctx.isAssumptionsTab) continue;
      for (let r = 1; r <= ctx.sheet.maxRow; r++) {
        if (r === ctx.headerRow || r === 1) continue;
        const cols = getDataColsForRow(ctx, r);
        if (cols.length < 3) continue;

        const formulaCells = cols
          .map((c) => ctx.sheet.cells[formatCellRef(r, c)])
          .filter((c): c is CellRecord => Boolean(c?.formula));
        if (formulaCells.length < 3) continue;

        // Find same-sheet absolute-column references ($B$4 or $B4) repeated across >=2 columns
        // where the referenced row actually contains distinct numeric values across those columns
        const lockedRefCounts = new Map<
          string,
          { refRow: number; refCol: number; rawRef: string; cells: CellRecord[] }
        >();

        for (const cell of formulaCells) {
          const meta = analyzeFormula(cell.formula!, ctx.sheet.name);
          for (const ref of meta.cellRefs) {
            if (ref.isCrossSheet || ref.isExternal) continue;
            if (!ref.absCol) continue;
            const key = `${ref.row},${ref.col}`;
            const existing = lockedRefCounts.get(key);
            if (existing) {
              if (!existing.cells.includes(cell)) existing.cells.push(cell);
            } else {
              lockedRefCounts.set(key, {
                refRow: ref.row,
                refCol: ref.col,
                rawRef: ref.rawRef,
                cells: [cell],
              });
            }
          }
        }

        for (const entry of lockedRefCounts.values()) {
          if (entry.cells.length < 2) continue;
          // Check if entry.refRow has a numeric series across the same period columns with varying values
          const seriesVals = cols
            .map((c) => getNumericValue(ctx.sheet.cells[formatCellRef(entry.refRow, c)]))
            .filter((v): v is number => v !== null);
          const uniqueSeriesVals = new Set(seriesVals.map((v) => Math.round(v * 10000)));
          if (seriesVals.length >= 3 && uniqueSeriesVals.size >= 2 && cols.includes(entry.refCol)) {
            const first = entry.cells[0];
            const last = entry.cells[entry.cells.length - 1];
            const rowLabel = ctx.rowLabels.get(r) ?? `Row ${r}`;
            const refRowLabel = ctx.rowLabels.get(entry.refRow) ?? `Row ${entry.refRow}`;
            wrongAnchorRows.add(`${ctx.sheetIndex}!${r}`);
            drafts.push({
              category: "Formula integrity",
              checkId: "wrong_anchor",
              severity: "wrong_now",
              sheetIndex: ctx.sheetIndex,
              sheet: ctx.sheet.name,
              startRow: r,
              startCol: first.col,
              cell: rangeCellStr(r, first.col, r, last.col),
              issue: `"${rowLabel}" locks column anchor ${entry.rawRef} across ${first.address}:${last.address}, freezing "${refRowLabel}" at ${formatCellRef(entry.refRow, entry.refCol)} for every period.`,
              fix: `Remove the column lock on ${entry.rawRef} (use relative ${formatCellRef(entry.refRow, first.col)}..${formatCellRef(entry.refRow, last.col)}) across ${ctx.sheet.name}!${first.address}:${last.address}.`,
              evidence: {
                formula: `=${first.formula}`,
                expectedPattern: first.formula!.replace(
                  entry.rawRef,
                  formatCellRef(entry.refRow, first.col),
                ),
                neighborSample: entry.cells.map((c) => `${c.address}: =${c.formula}`),
              },
            });
          }
        }
      }
    }

    // 1c. Pattern breaks in rows of repeated formulas (R1C1-normalized)
    for (const ctx of contexts) {
      if (ctx.isAssumptionsTab) continue;
      for (let r = 1; r <= ctx.sheet.maxRow; r++) {
        if (r === ctx.headerRow || r === 1) continue;
        if (wrongAnchorRows.has(`${ctx.sheetIndex}!${r}`)) continue;

        const cols = getDataColsForRow(ctx, r);
        if (cols.length < 3) continue;

        const formulaCells = cols
          .map((c) => ctx.sheet.cells[formatCellRef(r, c)])
          .filter(
            (c): c is CellRecord =>
              Boolean(c?.formula) &&
              !externalLinkCells.has(`${ctx.sheetIndex}!${c!.row},${c!.col}`) &&
              !signFlipCells.has(`${ctx.sheetIndex}!${c!.row},${c!.col}`),
          );
        if (formulaCells.length < 3) continue;

        const patternGroups = new Map<string, CellRecord[]>();
        for (const cell of formulaCells) {
          const pat = normalizeFormulaR1C1(cell.formula!, cell.row, cell.col);
          const group = patternGroups.get(pat);
          if (group) group.push(cell);
          else patternGroups.set(pat, [cell]);
        }

        if (patternGroups.size <= 1) continue;

        // Sort patterns by frequency desc
        const sorted = Array.from(patternGroups.entries()).sort((a, b) => b[1].length - a[1].length);
        const [majPattern, majCells] = sorted[0];
        if (majCells.length < 2 || majCells.length < Math.ceil(formulaCells.length / 2)) {
          continue;
        }
        // Require a clear majority (no tie with second group)
        if (sorted[1] && sorted[1][1].length === majCells.length) continue;

        for (let g = 1; g < sorted.length; g++) {
          const [, outliers] = sorted[g];
          for (const outlier of outliers) {
            // Roll-forward opening period exception:
            // First period column pulling opening balance while cols 2..N roll forward via C[-1]
            const isFirstPeriodCol = outlier.col === cols[0];
            const majIsRollForward = majPattern.includes("C[-1]");
            if (isFirstPeriodCol && majIsRollForward) {
              continue;
            }

            const rowLabel = ctx.rowLabels.get(r) ?? `Row ${r}`;
            const neighbor = majCells[0];
            drafts.push({
              category: "Formula integrity",
              checkId: "pattern_break",
              severity: "wrong_now",
              sheetIndex: ctx.sheetIndex,
              sheet: ctx.sheet.name,
              startRow: outlier.row,
              startCol: outlier.col,
              cell: outlier.address,
              issue: `Formula =${outlier.formula} in "${rowLabel}" breaks the row pattern established by neighbors (e.g. ${neighbor.address} uses =${neighbor.formula}).`,
              fix: `Copy the consistent formula from ${neighbor.address} across to ${ctx.sheet.name}!${outlier.address}.`,
              evidence: {
                formula: `=${outlier.formula}`,
                expectedPattern: majPattern,
                computedValue: outlier.computedValue,
                neighborSample: majCells.slice(0, 3).map((c) => `${c.address}: =${c.formula}`),
              },
            });
          }
        }
      }
    }

    // 1d. Off-by-one SUM ranges (clipping first/last row/col or including header/subtotal)
    for (const ctx of contexts) {
      const groupedByRow = new Map<
        string,
        {
          row: number;
          cells: CellRecord[];
          detail: string;
          fixHint: string;
        }
      >();

      for (const cell of Object.values(ctx.sheet.cells)) {
        if (!cell.formula) continue;
        if (!/\bSUM\s*\(/i.test(cell.formula)) continue;
        const meta = analyzeFormula(cell.formula, ctx.sheet.name);

        for (const rng of meta.rangeRefs) {
          if (rng.isCrossSheet || rng.isExternal) continue;

          // Vertical SUM above the cell
          if (rng.startCol === rng.endCol && rng.startCol === cell.col && rng.endRow < cell.row) {
            const clippedBelowRow = rng.endRow + 1;
            if (clippedBelowRow < cell.row) {
              const belowCell = ctx.sheet.cells[formatCellRef(clippedBelowRow, cell.col)];
              const belowVal = getNumericValue(belowCell);
              const belowLabel = ctx.rowLabels.get(clippedBelowRow) ?? `Row ${clippedBelowRow}`;
              if (
                belowVal !== null &&
                !isTotalRowLabel(belowLabel) &&
                !isDerivedProfitRowLabel(belowLabel) &&
                !isBalanceOrNonFlowRowLabel(belowLabel)
              ) {
                offByOneCells.add(`${ctx.sheetIndex}!${cell.row},${cell.col}`);
                const key = `below:${cell.row}:${rng.startRow}-${rng.endRow}:${clippedBelowRow}`;
                const existing = groupedByRow.get(key);
                if (existing) existing.cells.push(cell);
                else {
                  groupedByRow.set(key, {
                    row: cell.row,
                    cells: [cell],
                    detail: `SUM range clips Row ${clippedBelowRow} ("${belowLabel}") immediately above "${ctx.rowLabels.get(cell.row) ?? `Row ${cell.row}`}".`,
                    fixHint: `Extend the SUM range end row from ${rng.endRow} to ${clippedBelowRow} to include "${belowLabel}".`,
                  });
                }
              }
            }

            const clippedAboveRow = rng.startRow - 1;
            if (clippedAboveRow >= 1 && clippedAboveRow !== ctx.headerRow && clippedAboveRow !== 1) {
              const aboveCell = ctx.sheet.cells[formatCellRef(clippedAboveRow, cell.col)];
              const aboveVal = getNumericValue(aboveCell);
              const aboveLabel = ctx.rowLabels.get(clippedAboveRow) ?? "";
              if (
                aboveVal !== null &&
                aboveLabel.length > 0 &&
                !isTotalRowLabel(aboveLabel) &&
                !isDerivedProfitRowLabel(aboveLabel) &&
                !isBalanceOrNonFlowRowLabel(aboveLabel)
              ) {
                offByOneCells.add(`${ctx.sheetIndex}!${cell.row},${cell.col}`);
                const key = `above:${cell.row}:${rng.startRow}-${rng.endRow}:${clippedAboveRow}`;
                const existing = groupedByRow.get(key);
                if (existing) existing.cells.push(cell);
                else {
                  groupedByRow.set(key, {
                    row: cell.row,
                    cells: [cell],
                    detail: `SUM range starts at Row ${rng.startRow}, clipping Row ${clippedAboveRow} ("${aboveLabel}") immediately above.`,
                    fixHint: `Extend the SUM range start row from ${rng.startRow} up to ${clippedAboveRow}.`,
                  });
                }
              }
            }

            // Header or subtotal included inside vertical SUM
            if (rng.startRow === ctx.headerRow) {
              offByOneCells.add(`${ctx.sheetIndex}!${cell.row},${cell.col}`);
              const key = `hdr:${cell.row}:${rng.startRow}-${rng.endRow}`;
              const existing = groupedByRow.get(key);
              if (existing) existing.cells.push(cell);
              else {
                groupedByRow.set(key, {
                  row: cell.row,
                  cells: [cell],
                  detail: `SUM range includes header Row ${ctx.headerRow}.`,
                  fixHint: `Start the SUM range at Row ${ctx.headerRow + 1} instead of the header row.`,
                });
              }
            }
          }

          // Horizontal SUM to the left of the cell
          if (rng.startRow === rng.endRow && rng.startRow === cell.row && rng.endCol < cell.col) {
            if (ctx.periodCols.length >= 2) {
              const firstP = ctx.periodCols[0];
              const lastP = ctx.periodCols[ctx.periodCols.length - 1];
              if (rng.startCol >= firstP && rng.endCol < lastP) {
                const clippedCol = rng.endCol + 1;
                const clippedCell = ctx.sheet.cells[formatCellRef(cell.row, clippedCol)];
                if (getNumericValue(clippedCell) !== null) {
                  offByOneCells.add(`${ctx.sheetIndex}!${cell.row},${cell.col}`);
                  const key = `hbelow:${cell.row}:${rng.startCol}-${rng.endCol}`;
                  const existing = groupedByRow.get(key);
                  if (existing) existing.cells.push(cell);
                  else {
                    groupedByRow.set(key, {
                      row: cell.row,
                      cells: [cell],
                      detail: `Horizontal SUM(${rng.rawRange}) clips period column ${formatCellRef(cell.row, clippedCol)}.`,
                      fixHint: `Extend the SUM range to include ${formatCellRef(cell.row, lastP)}.`,
                    });
                  }
                }
              }
            }
          }
        }
      }

      for (const group of groupedByRow.values()) {
        group.cells.sort((a, b) => a.col - b.col);
        const first = group.cells[0];
        const last = group.cells[group.cells.length - 1];
        drafts.push({
          category: "Formula integrity",
          checkId: "off_by_one_sum",
          severity: "wrong_now",
          sheetIndex: ctx.sheetIndex,
          sheet: ctx.sheet.name,
          startRow: group.row,
          startCol: first.col,
          cell: rangeCellStr(group.row, first.col, group.row, last.col),
          issue: group.detail,
          fix: group.fixHint,
          evidence: {
            formula: `=${first.formula}`,
            neighborSample: group.cells.slice(0, 4).map((c) => `${c.address}: =${c.formula}`),
          },
        });
      }
    }
  }

  /* =================================================
   * CATEGORY 2: BURIED HARDCODES
   * ================================================= */

  if (evaluated.hasFormulas) {
    const tabAssumptions = assumptions.filter((a) => a.isOnAssumptionsTab);

    // 2a. Hardcoded cells sitting inside a formula row
    for (const ctx of contexts) {
      if (ctx.isAssumptionsTab) continue;
      for (let r = 1; r <= ctx.sheet.maxRow; r++) {
        if (r === ctx.headerRow || r === 1) continue;
        const cols = getDataColsForRow(ctx, r);
        if (cols.length < 3) continue;

        const formulaCells: CellRecord[] = [];
        const numericInputs: CellRecord[] = [];
        for (const c of cols) {
          const cell = ctx.sheet.cells[formatCellRef(r, c)];
          if (!cell) continue;
          if (cell.formula) formulaCells.push(cell);
          else if (typeof cell.cachedValue === "number") numericInputs.push(cell);
        }

        if (formulaCells.length >= 2 && numericInputs.length > 0 && formulaCells.length >= numericInputs.length) {
          // Check roll-forward exception if single input is col 0
          const majRollForward = formulaCells.every((fc) =>
            normalizeFormulaR1C1(fc.formula!, fc.row, fc.col).includes("C[-1]"),
          );
          for (const hard of numericInputs) {
            if (majRollForward && hard.col === cols[0]) continue;
            const rowLabel = ctx.rowLabels.get(r) ?? `Row ${r}`;
            const neighbor = formulaCells[0];
            drafts.push({
              category: "Buried hardcodes",
              checkId: "buried_hardcode",
              severity: "fragile",
              sheetIndex: ctx.sheetIndex,
              sheet: ctx.sheet.name,
              startRow: hard.row,
              startCol: hard.col,
              cell: hard.address,
              issue: `Hardcoded constant ${fmtNum(hard.cachedValue as number)} typed into "${rowLabel}" inside a row of formulas (neighbors use e.g. =${neighbor.formula}).`,
              fix: `Replace ${ctx.sheet.name}!${hard.address} with the row formula from ${neighbor.address} (or move override to a labeled assumption cell).`,
              evidence: {
                cachedValue: hard.cachedValue,
                expectedPattern: `=${neighbor.formula}`,
                neighborSample: formulaCells.slice(0, 3).map((c) => `${c.address}: =${c.formula}`),
              },
            });
          }
        }
      }
    }

    // 2b. Assumption bypass & 2c. Magic numbers inside formulas
    for (const ctx of contexts) {
      if (ctx.isAssumptionsTab) continue;

      const bypassByRow = new Map<
        string,
        {
          row: number;
          cells: CellRecord[];
          literalRaw: string;
          literalVal: number;
          assumption: AssumptionEntry;
          differs: boolean;
        }
      >();

      const magicByRow = new Map<
        string,
        {
          row: number;
          cells: CellRecord[];
          literals: string[];
        }
      >();

      for (let r = 1; r <= ctx.sheet.maxRow; r++) {
        if (r === ctx.headerRow || r === 1) continue;
        const rowLabel = ctx.rowLabels.get(r) ?? "";
        const rowTokens = extractMeaningfulTokens(rowLabel);
        const cols = ctx.totalCol ? [...getDataColsForRow(ctx, r), ctx.totalCol] : getDataColsForRow(ctx, r);

        for (const c of cols) {
          const cell = ctx.sheet.cells[formatCellRef(r, c)];
          if (!cell?.formula) continue;
          if (cell.error) continue;

          const meta = analyzeFormula(cell.formula, ctx.sheet.name);
          if (meta.numericLiterals.length === 0) continue;

          const nonBenign = meta.numericLiterals.filter(
            (lit) => !BENIGN_MAGIC_NUMBERS.has(lit.value),
          );
          if (nonBenign.length === 0) continue;

          // Check assumption bypass first
          const remainingMagic: string[] = [];
          for (const lit of nonBenign) {
            let matchedAssumption: AssumptionEntry | null = null;
            let bestScore = 0;

            for (const asmp of tabAssumptions) {
              const exactValMatch = Math.abs(lit.value - asmp.value) <= 1e-4;
              const overlap = rowTokens.filter((t) => asmp.tokens.includes(t)).length;
              const sameOrder =
                asmp.value !== 0 &&
                lit.value > 0 &&
                asmp.value > 0 &&
                Math.max(lit.value / asmp.value, asmp.value / lit.value) <= 1.5;

              let score = 0;
              if (overlap > 0 && sameOrder) score = 2 + overlap;
              else if (exactValMatch && Math.abs(asmp.value) < 1 && Math.abs(asmp.value) > 0) {
                score = 1.5;
              }
              if (score > bestScore) {
                bestScore = score;
                matchedAssumption = asmp;
              }
            }

            if (matchedAssumption) {
              assumptionBypassCells.add(`${ctx.sheetIndex}!${cell.row},${cell.col}`);
              const differs = Math.abs(lit.value - matchedAssumption.value) > 1e-4;
              const key = `${r}:${lit.raw}:${matchedAssumption.address}`;
              const existing = bypassByRow.get(key);
              if (existing) existing.cells.push(cell);
              else {
                bypassByRow.set(key, {
                  row: r,
                  cells: [cell],
                  literalRaw: lit.raw,
                  literalVal: lit.value,
                  assumption: matchedAssumption,
                  differs,
                });
              }
            } else {
              remainingMagic.push(lit.raw);
            }
          }

          if (remainingMagic.length > 0) {
            const sig = remainingMagic.join(",");
            const key = `${r}:${sig}`;
            const existing = magicByRow.get(key);
            if (existing) existing.cells.push(cell);
            else {
              magicByRow.set(key, {
                row: r,
                cells: [cell],
                literals: remainingMagic,
              });
            }
          }
        }
      }

      for (const b of bypassByRow.values()) {
        b.cells.sort((a, bCell) => a.col - bCell.col);
        const first = b.cells[0];
        const last = b.cells[b.cells.length - 1];
        const rowLabel = ctx.rowLabels.get(b.row) ?? `Row ${b.row}`;
        const asmpFmt = b.assumption.isPercent
          ? fmtPct(b.assumption.value)
          : fmtNum(b.assumption.value);
        const litFmt = b.assumption.isPercent ? fmtPct(b.literalVal) : b.literalRaw;
        drafts.push({
          category: "Buried hardcodes",
          checkId: "assumption_bypass",
          severity: b.differs ? "wrong_now" : "fragile",
          sheetIndex: ctx.sheetIndex,
          sheet: ctx.sheet.name,
          startRow: b.row,
          startCol: first.col,
          cell: rangeCellStr(b.row, first.col, b.row, last.col),
          issue: `"${rowLabel}" hardcodes ${b.literalRaw} (${litFmt}) in formula instead of referencing ${b.assumption.sheetName}!${b.assumption.address} ("${b.assumption.label}" = ${asmpFmt}).`,
          fix: `Replace literal ${b.literalRaw} with ${b.assumption.sheetName}!$${b.assumption.address.replace(/([A-Z]+)(\d+)/, "$1$$$2")} across ${ctx.sheet.name}!${first.address}:${last.address}.`,
          evidence: {
            formula: `=${first.formula}`,
            expectedPattern: `${b.assumption.sheetName}!${b.assumption.address}`,
          },
        });
      }

      for (const m of magicByRow.values()) {
        m.cells.sort((a, bCell) => a.col - bCell.col);
        const first = m.cells[0];
        const last = m.cells[m.cells.length - 1];
        const rowLabel = ctx.rowLabels.get(m.row) ?? `Row ${m.row}`;
        const sampleCell = m.cells.find((c) => c.col === 4) ?? first;
        drafts.push({
          category: "Buried hardcodes",
          checkId: "magic_number",
          severity: "fragile",
          sheetIndex: ctx.sheetIndex,
          sheet: ctx.sheet.name,
          startRow: m.row,
          startCol: first.col,
          cell: rangeCellStr(m.row, first.col, m.row, last.col),
          issue: `"${rowLabel}" embeds unlabeled magic constant${m.literals.length > 1 ? "s" : ""} (${m.literals.join(", ")}) directly in formula =${sampleCell.formula}.`,
          fix: `Move constant${m.literals.length > 1 ? "s" : ""} (${m.literals.join(", ")}) to labeled cell${m.literals.length > 1 ? "s" : ""} on the Assumptions tab and reference them.`,
          evidence: {
            formula: `=${sampleCell.formula}`,
            neighborSample: m.cells.slice(0, 4).map((c) => `${c.address}: =${c.formula}`),
          },
        });
      }
    }
  }

  /* =================================================
   * CATEGORY 3: TIES & TOTALS
   * ================================================= */

  // 3a. Stale cached values (only when formulas exist)
  if (evaluated.hasFormulas) {
    for (const ctx of contexts) {
      const orderedCells = Object.values(ctx.sheet.cells).sort((a, b) =>
        a.row !== b.row ? a.row - b.row : a.col - b.col,
      );
      for (const cell of orderedCells) {
        if (!cell.formula || cell.error) continue;
        if (externalLinkCells.has(`${ctx.sheetIndex}!${cell.row},${cell.col}`)) continue;
        if (
          typeof cell.cachedValue === "number" &&
          typeof cell.computedValue === "number" &&
          Math.abs(cell.cachedValue - cell.computedValue) > 0.01
        ) {
          const rowLabel = ctx.rowLabels.get(cell.row) ?? `Row ${cell.row}`;
          const delta = cell.computedValue - cell.cachedValue;
          drafts.push({
            category: "Ties & totals",
            checkId: "stale_cache",
            severity: "wrong_now",
            sheetIndex: ctx.sheetIndex,
            sheet: ctx.sheet.name,
            startRow: cell.row,
            startCol: cell.col,
            cell: cell.address,
            issue: `Stale cached value on "${rowLabel}": file displays ${fmtNum(cell.cachedValue)}, but live formula =${cell.formula} evaluates to ${fmtNum(cell.computedValue)} (diff ${delta >= 0 ? "+" : ""}${fmtNum(delta)}).`,
            fix: `Recalculate and re-save workbook in Excel (Ctrl+Alt+F9) so ${ctx.sheet.name}!${cell.address} cached display matches live formula value ${fmtNum(cell.computedValue)}.`,
            evidence: {
              formula: `=${cell.formula}`,
              cachedValue: cell.cachedValue,
              computedValue: cell.computedValue,
            },
          });
        }
      }
    }
  }

  // Helper: find contiguous component rows directly above a vertical Total row
  const getComponentRowsAbove = (ctx: SheetContext, totalRow: number): number[] => {
    const compRows: number[] = [];
    for (let r = totalRow - 1; r >= 1; r--) {
      if (r === ctx.headerRow || r === 1) break;
      const lbl = ctx.rowLabels.get(r);
      const hasNumeric = ctx.periodCols.some(
        (c) => getNumericValue(ctx.sheet.cells[formatCellRef(r, c)]) !== null,
      );
      if (!lbl && !hasNumeric) break; // blank separator row
      if (
        lbl &&
        (isTotalRowLabel(lbl) ||
          isDerivedProfitRowLabel(lbl) ||
          isBalanceOrNonFlowRowLabel(lbl) ||
          /margin|%/i.test(lbl))
      ) {
        break;
      }
      if (hasNumeric) compRows.push(r);
    }
    compRows.reverse();
    return compRows;
  };

  // 3b. Row-vs-column grid total mismatch (runs on both formula workbooks and CSV!)
  for (const ctx of contexts) {
    if (!ctx.totalCol || ctx.periodCols.length < 2) continue;
    for (let r = 1; r <= ctx.sheet.maxRow; r++) {
      if (r === ctx.headerRow || r === 1) continue;
      const label = ctx.rowLabels.get(r) ?? "";
      if (!isTotalRowLabel(label)) continue;

      const cornerCell = ctx.sheet.cells[formatCellRef(r, ctx.totalCol)];
      const cornerVal = getNumericValue(cornerCell);
      if (cornerVal === null) continue;

      const compRows = getComponentRowsAbove(ctx, r);
      if (compRows.length < 2) continue;

      const periodVals = ctx.periodCols
        .map((c) => getNumericValue(ctx.sheet.cells[formatCellRef(r, c)]))
        .filter((v): v is number => v !== null);
      const colVals = compRows
        .map((cr) => getNumericValue(ctx.sheet.cells[formatCellRef(cr, ctx.totalCol!)]))
        .filter((v): v is number => v !== null);

      if (periodVals.length === ctx.periodCols.length && colVals.length === compRows.length) {
        const horizSum = periodVals.reduce((a, b) => a + b, 0);
        const vertSum = colVals.reduce((a, b) => a + b, 0);

        if (Math.abs(horizSum - vertSum) > 0.05) {
          gridMismatchCells.add(`${ctx.sheetIndex}!${r},${ctx.totalCol}`);
          drafts.push({
            category: "Ties & totals",
            checkId: "row_col_grid_mismatch",
            severity: "wrong_now",
            sheetIndex: ctx.sheetIndex,
            sheet: ctx.sheet.name,
            startRow: r,
            startCol: ctx.totalCol,
            cell: cornerCell!.address,
            issue: `Grid total "${label}" disagrees by way summed: horizontal sum across periods is ${fmtNum(horizSum)} vs vertical sum of component totals ${fmtNum(vertSum)} (diff ${fmtNum(vertSum - horizSum)}).`,
            fix: `Reconcile the component rows and quarterly totals feeding ${ctx.sheet.name}!${cornerCell!.address} so row-way and column-way totals agree.`,
            evidence: {
              formula: cornerCell?.formula ? `=${cornerCell.formula}` : undefined,
              computedValue: cornerVal,
              neighborSample: [
                `Horizontal sum=${fmtNum(horizSum)}`,
                `Vertical sum=${fmtNum(vertSum)}`,
              ],
            },
          });
        }
      }
    }
  }

  // 3c. Subtotals vs components (independent recomputation — works on BOTH formulas & CSV!)
  for (const ctx of contexts) {
    if (ctx.periodCols.length < 2) continue;

    // Horizontal Total column check
    if (ctx.totalCol) {
      for (let r = 1; r <= ctx.sheet.maxRow; r++) {
        if (r === ctx.headerRow || r === 1) continue;
        if (gridMismatchCells.has(`${ctx.sheetIndex}!${r},${ctx.totalCol}`)) continue;
        if (offByOneCells.has(`${ctx.sheetIndex}!${r},${ctx.totalCol}`)) continue;

        const label = ctx.rowLabels.get(r) ?? "";
        if (isBalanceOrNonFlowRowLabel(label)) continue;

        const totalCell = ctx.sheet.cells[formatCellRef(r, ctx.totalCol)];
        const totalVal = getNumericValue(totalCell);
        if (totalVal === null) continue;
        if (totalCell?.numberFormat?.includes("%")) continue;

        const periodVals = ctx.periodCols
          .map((c) => getNumericValue(ctx.sheet.cells[formatCellRef(r, c)]))
          .filter((v): v is number => v !== null);
        if (periodVals.length !== ctx.periodCols.length) continue;

        const expectedSum = periodVals.reduce((a, b) => a + b, 0);
        if (Math.abs(totalVal - expectedSum) > 0.05) {
          // If totalCell is a derived profit row (EBITDA) whose mismatch is purely caused by a gridMismatch row above, still report accurately
          drafts.push({
            category: "Ties & totals",
            checkId: "subtotal_mismatch",
            severity: "wrong_now",
            sheetIndex: ctx.sheetIndex,
            sheet: ctx.sheet.name,
            startRow: r,
            startCol: ctx.totalCol,
            cell: totalCell!.address,
            issue: `"${label || `Row ${r}`}" total is ${fmtNum(totalVal)}, but period components sum to ${fmtNum(expectedSum)} (diff ${fmtNum(totalVal - expectedSum)}).`,
            fix: `Replace ${ctx.sheet.name}!${totalCell!.address} with =SUM(${formatCellRef(r, ctx.periodCols[0])}:${formatCellRef(r, ctx.periodCols[ctx.periodCols.length - 1])}) so the total foots cleanly.`,
            evidence: {
              formula: totalCell?.formula ? `=${totalCell.formula}` : undefined,
              cachedValue: totalCell?.cachedValue,
              computedValue: totalVal,
              neighborSample: [`Independent sum=${fmtNum(expectedSum)}`],
            },
          });
        }
      }
    }

    // Vertical Total row check (especially catches value-level mismatches in CSV or hardcoded subtotals!)
    for (let r = 1; r <= ctx.sheet.maxRow; r++) {
      if (r === ctx.headerRow || r === 1) continue;
      const label = ctx.rowLabels.get(r) ?? "";
      if (!isTotalRowLabel(label)) continue;

      const compRows = getComponentRowsAbove(ctx, r);
      if (compRows.length < 2) continue;

      const badCols: Array<{ cell: CellRecord; actual: number; expected: number }> = [];
      for (const c of ctx.periodCols) {
        if (offByOneCells.has(`${ctx.sheetIndex}!${r},${c}`)) continue;
        const totalCell = ctx.sheet.cells[formatCellRef(r, c)];
        const actual = getNumericValue(totalCell);
        if (actual === null) continue;
        const compVals = compRows
          .map((cr) => getNumericValue(ctx.sheet.cells[formatCellRef(cr, c)]))
          .filter((v): v is number => v !== null);
        if (compVals.length !== compRows.length) continue;
        const expected = compVals.reduce((a, b) => a + b, 0);
        if (Math.abs(actual - expected) > 0.05) {
          badCols.push({ cell: totalCell!, actual, expected });
        }
      }

      if (badCols.length > 0) {
        const first = badCols[0];
        const last = badCols[badCols.length - 1];
        drafts.push({
          category: "Ties & totals",
          checkId: "subtotal_mismatch",
          severity: "wrong_now",
          sheetIndex: ctx.sheetIndex,
          sheet: ctx.sheet.name,
          startRow: r,
          startCol: first.cell.col,
          cell: rangeCellStr(r, first.cell.col, r, last.cell.col),
          issue: `"${label}" equals ${fmtNum(first.actual)} in ${first.cell.address}, but components directly above sum to ${fmtNum(first.expected)} (diff ${fmtNum(first.actual - first.expected)}).`,
          fix: `Update ${ctx.sheet.name}!${first.cell.address}:${last.cell.address} to sum all component rows (${compRows[0]}:${compRows[compRows.length - 1]}).`,
          evidence: {
            formula: first.cell.formula ? `=${first.cell.formula}` : undefined,
            computedValue: first.actual,
            neighborSample: [`Component sum=${fmtNum(first.expected)}`],
          },
        });
      }
    }
  }

  // 3d. Cross-tab ties (summary rows vs matching detail-tab Total rows)
  if (contexts.length > 1) {
    const detailTotals: Array<{
      ctx: SheetContext;
      row: number;
      label: string;
      cleanKey: string;
      totalVal: number;
      totalAddr: string;
    }> = [];

    for (const ctx of contexts) {
      if (ctx.isAssumptionsTab) continue;
      const isSummary = /summary|p&l|income|consol/i.test(ctx.sheet.name) || ctx.sheetIndex === 0;
      if (isSummary) continue;

      for (let r = 1; r <= ctx.sheet.maxRow; r++) {
        const label = ctx.rowLabels.get(r);
        if (!label || !isTotalRowLabel(label)) continue;
        if (isBalanceOrNonFlowRowLabel(label)) continue;
        const cleanKey = normalizeLabel(label.replace(/^total\s+/i, ""));
        if (!cleanKey) continue;

        let totalVal: number | null = null;
        let totalAddr = "";
        if (ctx.totalCol) {
          const tc = ctx.sheet.cells[formatCellRef(r, ctx.totalCol)];
          totalVal = getNumericValue(tc);
          totalAddr = `${ctx.sheet.name}!${formatCellRef(r, ctx.totalCol)}`;
        }
        if (totalVal === null && ctx.periodCols.length > 0) {
          const vals = ctx.periodCols
            .map((c) => getNumericValue(ctx.sheet.cells[formatCellRef(r, c)]))
            .filter((v): v is number => v !== null);
          if (vals.length === ctx.periodCols.length) {
            totalVal = vals.reduce((a, b) => a + b, 0);
            totalAddr = formatRange(
              ctx.sheet.name,
              r,
              ctx.periodCols[0],
              r,
              ctx.periodCols[ctx.periodCols.length - 1],
            );
          }
        }

        if (totalVal !== null) {
          detailTotals.push({ ctx, row: r, label, cleanKey, totalVal, totalAddr });
        }
      }
    }

    for (const ctx of contexts) {
      const isSummary = /summary|p&l|income|consol/i.test(ctx.sheet.name) || ctx.sheetIndex === 0;
      if (!isSummary || ctx.isAssumptionsTab) continue;

      for (let r = 1; r <= ctx.sheet.maxRow; r++) {
        const label = ctx.rowLabels.get(r);
        if (!label) continue;
        const cleanKey = normalizeLabel(label.replace(/^total\s+/i, ""));
        if (!cleanKey) continue;

        const match = detailTotals.find((d) => d.cleanKey === cleanKey);
        if (!match) continue;

        // Compare period sum / total col
        const summaryTotalCell = ctx.totalCol
          ? ctx.sheet.cells[formatCellRef(r, ctx.totalCol)]
          : undefined;
        let summaryVal = getNumericValue(summaryTotalCell);
        if (summaryVal === null && ctx.periodCols.length > 0) {
          const vals = ctx.periodCols
            .map((c) => getNumericValue(ctx.sheet.cells[formatCellRef(r, c)]))
            .filter((v): v is number => v !== null);
          if (vals.length === ctx.periodCols.length) {
            summaryVal = vals.reduce((a, b) => a + b, 0);
          }
        }
        if (summaryVal === null) continue;

        const periodCells = ctx.periodCols
          .map((c) => ctx.sheet.cells[formatCellRef(r, c)])
          .filter((c): c is CellRecord => Boolean(c));
        const hasCrossLinkToDetail = periodCells.some((c) =>
          Boolean(
            c.formula &&
              analyzeFormula(c.formula, ctx.sheet.name).cellRefs.some(
                (ref) => ref.sheet.toLowerCase() === match.ctx.sheet.name.toLowerCase(),
              ),
          ),
        );

        // Skip if already flagged on the detail tab total itself as subtotal_mismatch (e.g. Revenue Build!F10 hardcoded)
        const detailTotalIsHardcodedWrong =
          match.ctx.totalCol !== null &&
          !match.ctx.sheet.cells[formatCellRef(match.row, match.ctx.totalCol)]?.formula &&
          hasCrossLinkToDetail;
        if (detailTotalIsHardcodedWrong) continue;

        if (Math.abs(summaryVal - match.totalVal) > 0.05) {
          const startCol = ctx.periodCols[0] ?? 2;
          const endCol = ctx.totalCol ?? ctx.periodCols[ctx.periodCols.length - 1] ?? startCol;
          const hasAnyFormula = periodCells.some((c) => Boolean(c.formula));
          const pastedNote = !hasAnyFormula
            ? " (pasted values instead of linked formula)"
            : !hasCrossLinkToDetail
              ? " (summed locally without direct detail-tab total link)"
              : "";
          const fixAction = !hasAnyFormula
            ? `Link ${ctx.sheet.name}!${rangeCellStr(r, startCol, r, ctx.periodCols[ctx.periodCols.length - 1] ?? endCol)} directly to ${match.ctx.sheet.name} row ${match.row} instead of pasting values.`
            : `Reconcile ${ctx.sheet.name}!${rangeCellStr(r, startCol, r, endCol)} against ${match.totalAddr} so summary and detail tab totals tie.`;
          drafts.push({
            category: "Ties & totals",
            checkId: "cross_tab_tie",
            severity: "wrong_now",
            sheetIndex: ctx.sheetIndex,
            sheet: ctx.sheet.name,
            startRow: r,
            startCol,
            cell: rangeCellStr(r, startCol, r, endCol),
            issue: `"${label}" totals ${fmtNum(summaryVal)}${pastedNote}, which fails to tie to ${match.totalAddr} (${fmtNum(match.totalVal)}, diff ${fmtNum(summaryVal - match.totalVal)}).`,
            fix: fixAction,
            evidence: {
              computedValue: summaryVal,
              neighborSample: [`${match.totalAddr}=${fmtNum(match.totalVal)}`],
            },
          });
        }
      }
    }
  }

  // 3e. Percent / margin rows independent recomputation (works on formulas AND CSV!)
  for (const ctx of contexts) {
    if (ctx.isAssumptionsTab) continue;
    const revRow = Array.from(ctx.rowLabels.entries()).find(([, lbl]) =>
      /^total\s+revenue$|^revenue$/i.test(lbl.trim()),
    )?.[0];
    if (!revRow) continue;

    const allCols = ctx.totalCol ? [...ctx.periodCols, ctx.totalCol] : [...ctx.periodCols];
    if (allCols.length === 0) continue;

    for (let r = 1; r <= ctx.sheet.maxRow; r++) {
      const label = ctx.rowLabels.get(r);
      if (!label || !/margin/i.test(label)) continue;

      // Identify numerator row: Gross Margin -> Gross Profit, EBITDA Margin -> EBITDA, Operating Margin -> Operating Income
      let numRow: number | undefined;
      if (/gross\s+margin/i.test(label)) {
        numRow = Array.from(ctx.rowLabels.entries()).find(([, l]) =>
          /^gross\s+profit$/i.test(l.trim()),
        )?.[0];
      } else if (/ebitda\s+margin/i.test(label)) {
        numRow = Array.from(ctx.rowLabels.entries()).find(([, l]) =>
          /^ebitda$/i.test(l.trim()),
        )?.[0];
      } else if (/operating\s+margin/i.test(label)) {
        numRow = Array.from(ctx.rowLabels.entries()).find(([, l]) =>
          /^operating\s+income$|^ebit$/i.test(l.trim()),
        )?.[0];
      } else if (/net\s+margin/i.test(label)) {
        numRow = Array.from(ctx.rowLabels.entries()).find(([, l]) =>
          /^net\s+income$/i.test(l.trim()),
        )?.[0];
      }
      if (!numRow) continue;

      for (const c of allCols) {
        const pctCell = ctx.sheet.cells[formatCellRef(r, c)];
        const actualPct = getNumericValue(pctCell);
        const numVal = getNumericValue(ctx.sheet.cells[formatCellRef(numRow, c)]);
        const revVal = getNumericValue(ctx.sheet.cells[formatCellRef(revRow, c)]);
        if (actualPct === null || numVal === null || revVal === null || Math.abs(revVal) < 1e-6) {
          continue;
        }
        const expectedPct = numVal / revVal;
        if (Math.abs(actualPct - expectedPct) > 0.001) {
          const numAddr = formatCellRef(numRow, c);
          const revAddr = formatCellRef(revRow, c);
          drafts.push({
            category: "Ties & totals",
            checkId: "percent_row_mismatch",
            severity: "wrong_now",
            sheetIndex: ctx.sheetIndex,
            sheet: ctx.sheet.name,
            startRow: r,
            startCol: c,
            cell: pctCell!.address,
            issue: `"${label}" reports ${fmtPct(actualPct)}, but ${ctx.rowLabels.get(numRow)} / Total Revenue (${numAddr}/${revAddr}) is ${fmtPct(expectedPct)}.`,
            fix: `Set ${ctx.sheet.name}!${pctCell!.address} to =${numAddr}/${revAddr}.`,
            evidence: {
              formula: pctCell?.formula ? `=${pctCell.formula}` : undefined,
              computedValue: actualPct,
              expectedPattern: `=${numAddr}/${revAddr}`,
            },
          });
        }
      }
    }
  }

  /* =================================================
   * CATEGORY 4: CROSS-TAB CONSISTENCY
   * ================================================= */

  if (contexts.length > 1) {
    // 4a. Duplicated assumptions across tabs
    for (let i = 0; i < assumptions.length; i++) {
      for (let j = i + 1; j < assumptions.length; j++) {
        const a = assumptions[i];
        const b = assumptions[j];
        if (a.sheetIndex === b.sheetIndex) continue;

        const exactName = a.normLabel === b.normLabel && a.normLabel.length > 0;
        const sharedTokens = a.tokens.filter((t) => b.tokens.includes(t));
        const minLen = Math.min(a.tokens.length, b.tokens.length);
        const strongOverlap = minLen >= 2 && sharedTokens.length / minLen >= 0.75;
        if (!exactName && !strongOverlap) continue;

        // Place finding on the non-Assumptions tab (or later tab)
        const primary = a.isOnAssumptionsTab ? a : b.isOnAssumptionsTab ? b : a;
        const duplicate = primary === a ? b : a;
        const differs = Math.abs(primary.value - duplicate.value) > 1e-4;
        const fmt = primary.isPercent || duplicate.isPercent ? fmtPct : fmtNum;

        drafts.push({
          category: "Cross-tab consistency",
          checkId: "duplicated_assumption",
          severity: differs ? "wrong_now" : "fragile",
          sheetIndex: duplicate.sheetIndex,
          sheet: duplicate.sheetName,
          startRow: duplicate.row,
          startCol: duplicate.col,
          cell: duplicate.address,
          issue: `"${duplicate.label}" is hardcoded as ${fmt(duplicate.value)} on ${duplicate.sheetName}, ${differs ? "contradicting" : "duplicating"} ${primary.sheetName}!${primary.address} (${fmt(primary.value)}).`,
          fix: `Remove the duplicate hardcode at ${duplicate.sheetName}!${duplicate.address} and link to =${primary.sheetName}!${primary.address}.`,
          evidence: {
            cachedValue: duplicate.value,
            neighborSample: [`${primary.sheetName}!${primary.address}=${fmt(primary.value)}`],
          },
        });
      }
    }

    // 4b. Period header alignment across tabs
    const tabPeriods = contexts.filter((ctx) => ctx.periodCols.length >= 2);
    if (tabPeriods.length >= 2) {
      // Pick canonical period signature by majority (tie-break: earliest tab in workbook)
      const sigCounts = new Map<string, { count: number; ctx: SheetContext }>();
      for (const ctx of tabPeriods) {
        const sig = ctx.periodCols.map((c) => `${c}:${ctx.periodLabels.get(c)}`).join("|");
        const existing = sigCounts.get(sig);
        if (existing) existing.count++;
        else sigCounts.set(sig, { count: 1, ctx });
      }
      const canonical = Array.from(sigCounts.values()).sort((a, b) =>
        b.count !== a.count ? b.count - a.count : a.ctx.sheetIndex - b.ctx.sheetIndex,
      )[0].ctx;
      const canonicalSig = canonical.periodCols
        .map((c) => `${c}:${canonical.periodLabels.get(c)}`)
        .join("|");

      for (const ctx of tabPeriods) {
        if (ctx.sheetIndex === canonical.sheetIndex) continue;
        const sig = ctx.periodCols.map((c) => `${c}:${ctx.periodLabels.get(c)}`).join("|");
        if (sig === canonicalSig) continue;

        const firstCol = ctx.periodCols[0];
        const lastCol = ctx.periodCols[ctx.periodCols.length - 1];
        const actualSeq = ctx.periodCols.map((c) => ctx.periodLabels.get(c)).join(", ");
        const expectedSeq = canonical.periodCols
          .map((c) => canonical.periodLabels.get(c))
          .join(", ");

        drafts.push({
          category: "Cross-tab consistency",
          checkId: "period_alignment",
          severity: "wrong_now",
          sheetIndex: ctx.sheetIndex,
          sheet: ctx.sheet.name,
          startRow: ctx.headerRow,
          startCol: firstCol,
          cell: rangeCellStr(ctx.headerRow, firstCol, ctx.headerRow, lastCol),
          issue: `Period headers (${actualSeq}) are misaligned vs ${canonical.sheet.name} (${expectedSeq}), causing cross-tab links to pull shifted quarters.`,
          fix: `Align ${ctx.sheet.name}!${rangeCellStr(ctx.headerRow, firstCol, ctx.headerRow, lastCol)} columns to match ${canonical.sheet.name} (${expectedSeq}).`,
          evidence: {
            expectedPattern: expectedSeq,
            neighborSample: [`${ctx.sheet.name}: ${actualSeq}`],
          },
        });
      }
    }

    // 4d. Stated vs. used assumptions (Assumptions tab parameters never referenced on calc tabs)
    if (evaluated.hasFormulas) {
      const tabAssumptions = assumptions.filter((a) => a.isOnAssumptionsTab);
      for (const asmp of tabAssumptions) {
        const key = `${asmp.sheetName.toLowerCase()}!${asmp.address.toUpperCase()}`;
        const refs = referencedBy.get(key) ?? [];
        const usedOnCalcTab = refs.some((ref) => ref.sheetIndex !== asmp.sheetIndex);
        if (!usedOnCalcTab) {
          const fmt = asmp.isPercent ? fmtPct : fmtNum;
          drafts.push({
            category: "Cross-tab consistency",
            checkId: "stated_vs_used",
            severity: "fragile",
            sheetIndex: asmp.sheetIndex,
            sheet: asmp.sheetName,
            startRow: asmp.row,
            startCol: asmp.col,
            cell: asmp.address,
            issue: `Stated assumption "${asmp.label}" (${fmt(asmp.value)}) is never referenced by any calculation tab.`,
            fix: `Either wire ${asmp.sheetName}!${asmp.address} into the relevant calculation formulas or remove the unused driver from the Assumptions tab.`,
            evidence: {
              cachedValue: asmp.value,
            },
          });
        }
      }
    }
  }

  // 4c. Unit / scale mismatch (runs on any sheet with unit hints or rate cells)
  for (const ctx of contexts) {
    if (ctx.isAssumptionsTab) {
      // Check rate cells for % vs raw whole-number mismatch (e.g. 6.5 formatted as 0.0% = 650%)
      for (const asmp of assumptions.filter((a) => a.sheetIndex === ctx.sheetIndex)) {
        if (asmp.isPercent && Math.abs(asmp.value) > 1) {
          drafts.push({
            category: "Cross-tab consistency",
            checkId: "unit_mismatch",
            severity: "wrong_now",
            sheetIndex: ctx.sheetIndex,
            sheet: ctx.sheet.name,
            startRow: asmp.row,
            startCol: asmp.col,
            cell: asmp.address,
            issue: `Percentage assumption "${asmp.label}" holds raw value ${asmp.value} instead of decimal ${(asmp.value / 100).toFixed(4)} (renders as ${fmtPct(asmp.value)}).`,
            fix: `Convert ${ctx.sheet.name}!${asmp.address} from ${asmp.value} to decimal ${(asmp.value / 100).toFixed(4)}.`,
            evidence: { cachedValue: asmp.value },
          });
        }
      }
      continue;
    }

    if (ctx.unitHint === "K" || ctx.unitHint === "M") {
      const rowStats: Array<{ row: number; label: string; avgAbs: number; cols: number[] }> = [];
      let revAvg: number | null = null;

      for (let r = 1; r <= ctx.sheet.maxRow; r++) {
        if (r === ctx.headerRow || r === 1) continue;
        const label = ctx.rowLabels.get(r) ?? "";
        if (!label) continue;
        const cols = getDataColsForRow(ctx, r);
        if (cols.length < 2) continue;

        const vals = cols
          .map((c) => {
            const cell = ctx.sheet.cells[formatCellRef(r, c)];
            if (cell?.numberFormat?.includes("%")) return null;
            return getNumericValue(cell);
          })
          .filter((v): v is number => v !== null && Math.abs(v) > 0);
        if (vals.length < 2) continue;

        const avgAbs = vals.reduce((a, b) => a + Math.abs(b), 0) / vals.length;
        if (/^total\s+revenue$|^revenue$/i.test(label.trim())) {
          revAvg = avgAbs;
          continue;
        }
        if (
          isTotalRowLabel(label) ||
          isDerivedProfitRowLabel(label) ||
          /\b(fte|headcount|margin|%|rate|ratio|arr)\b/i.test(label)
        ) {
          continue;
        }
        rowStats.push({ row: r, label, avgAbs, cols });
      }

      if (rowStats.length >= 4) {
        const sortedAvgs = rowStats.map((s) => s.avgAbs).sort((a, b) => a - b);
        const median = sortedAvgs[Math.floor(sortedAvgs.length / 2)];
        if (median > 0) {
          for (const stat of rowStats) {
            const overMedian = stat.avgAbs / median >= 50;
            const overRev = revAvg !== null ? stat.avgAbs / revAvg >= 10 : stat.avgAbs >= 50000;
            if (overMedian && overRev) {
              const firstCol = stat.cols[0];
              const lastCol = stat.cols[stat.cols.length - 1];
              drafts.push({
                category: "Cross-tab consistency",
                checkId: "unit_mismatch",
                severity: "wrong_now",
                sheetIndex: ctx.sheetIndex,
                sheet: ctx.sheet.name,
                startRow: stat.row,
                startCol: firstCol,
                cell: rangeCellStr(stat.row, firstCol, stat.row, lastCol),
                issue: `"${stat.label}" averages ${fmtNum(stat.avgAbs)} (~${Math.round(stat.avgAbs / median)}× sheet median ${fmtNum(median)}), indicating raw dollars entered on a $${ctx.unitHint} schedule.`,
                fix: `Divide ${ctx.sheet.name}!${rangeCellStr(stat.row, firstCol, stat.row, lastCol)} by ${ctx.unitHint === "K" ? "1,000" : "1,000,000"} to match the sheet's $${ctx.unitHint} unit convention.`,
                evidence: {
                  computedValue: stat.avgAbs,
                  neighborSample: [`Sheet median line item=${fmtNum(median)}`],
                },
              });
            }
          }
        }
      }
    }
  }

  /* =================================================
   * CATEGORY 5: HYGIENE
   * ================================================= */

  // 5a. Hidden rows/columns carrying live numeric values feeding visible results
  for (const ctx of contexts) {
    for (const hiddenRow of ctx.sheet.hiddenRows) {
      const liveHiddenCells: CellRecord[] = [];
      let feedsVisible = false;
      const visibleFeeders = new Set<string>();

      for (let c = 1; c <= ctx.sheet.maxCol; c++) {
        const cell = ctx.sheet.cells[formatCellRef(hiddenRow, c)];
        const num = getNumericValue(cell);
        if (num === null || Math.abs(num) < 1e-6) continue;
        liveHiddenCells.push(cell!);

        const key = `${ctx.sheet.name.toLowerCase()}!${cell!.address.toUpperCase()}`;
        const refs = referencedBy.get(key) ?? [];
        for (const ref of refs) {
          if (ref.isVisible) {
            feedsVisible = true;
            visibleFeeders.add(`${ref.sheetName}!${ref.address}`);
          }
        }
      }

      if (liveHiddenCells.length > 0 && (feedsVisible || !evaluated.hasFormulas)) {
        liveHiddenCells.sort((a, b) => a.col - b.col);
        const first = liveHiddenCells[0];
        const last = liveHiddenCells[liveHiddenCells.length - 1];
        const label = ctx.rowLabels.get(hiddenRow) ?? `Row ${hiddenRow}`;
        const feederSample = Array.from(visibleFeeders).slice(0, 3).join(", ");
        drafts.push({
          category: "Hygiene",
          checkId: "hidden_live_value",
          severity: "fragile",
          sheetIndex: ctx.sheetIndex,
          sheet: ctx.sheet.name,
          startRow: hiddenRow,
          startCol: first.col,
          cell: rangeCellStr(hiddenRow, first.col, hiddenRow, last.col),
          issue: `Hidden row ${hiddenRow} ("${label}") carries live non-zero values feeding visible cells (${feederSample || "visible totals"}).`,
          fix: `Unhide Row ${hiddenRow} on ${ctx.sheet.name} so all spend feeding visible totals is transparent, or zero out and exclude it from SUM ranges.`,
          evidence: {
            computedValue: getLiveValue(last),
            neighborSample: Array.from(visibleFeeders).slice(0, 4),
          },
        });
      }
    }

    for (const hiddenCol of ctx.sheet.hiddenCols) {
      const liveHiddenCells: CellRecord[] = [];
      let feedsVisible = false;
      const visibleFeeders = new Set<string>();

      for (let r = 1; r <= ctx.sheet.maxRow; r++) {
        const cell = ctx.sheet.cells[formatCellRef(r, hiddenCol)];
        const num = getNumericValue(cell);
        if (num === null || Math.abs(num) < 1e-6) continue;
        liveHiddenCells.push(cell!);

        const key = `${ctx.sheet.name.toLowerCase()}!${cell!.address.toUpperCase()}`;
        const refs = referencedBy.get(key) ?? [];
        for (const ref of refs) {
          if (ref.isVisible) {
            feedsVisible = true;
            visibleFeeders.add(`${ref.sheetName}!${ref.address}`);
          }
        }
      }

      if (liveHiddenCells.length > 0 && feedsVisible) {
        liveHiddenCells.sort((a, b) => a.row - b.row);
        const first = liveHiddenCells[0];
        const last = liveHiddenCells[liveHiddenCells.length - 1];
        drafts.push({
          category: "Hygiene",
          checkId: "hidden_live_value",
          severity: "fragile",
          sheetIndex: ctx.sheetIndex,
          sheet: ctx.sheet.name,
          startRow: first.row,
          startCol: hiddenCol,
          cell: rangeCellStr(first.row, hiddenCol, last.row, hiddenCol),
          issue: `Hidden column ${formatCellRef(1, hiddenCol).replace("1", "")} carries live numeric values feeding visible results.`,
          fix: `Unhide column ${formatCellRef(1, hiddenCol).replace("1", "")} on ${ctx.sheet.name} or move calculation into a visible schedule.`,
          evidence: {
            neighborSample: Array.from(visibleFeeders).slice(0, 4),
          },
        });
      }
    }
  }

  // 5b. Stale labels (headers/titles referencing old fiscal year or draft version)
  const dominantYear = getDominantFiscalYear(contexts);
  if (dominantYear !== null) {
    for (const ctx of contexts) {
      for (const cell of Object.values(ctx.sheet.cells)) {
        if (cell.row > 4 && cell.col > 1) continue;
        if (typeof cell.cachedValue !== "string") continue;
        const txt = cell.cachedValue.trim();
        if (!txt) continue;
        // Skip legitimate comparative references
        if (/\b(vs\.?|prior|actual|yoy|historical|opening|prior\s+year|py)\b/i.test(txt)) continue;

        const fyMatch = /\bFY(\d{2,4})\b/i.exec(txt);
        const hasDraftTag = /\b(draft|v[0-9]+|old|do\s+not\s+use|wip)\b/i.test(txt);

        if (fyMatch) {
          const yr =
            fyMatch[1].length === 4
              ? Number.parseInt(fyMatch[1], 10)
              : 2000 + Number.parseInt(fyMatch[1], 10);
          if (yr < dominantYear) {
            drafts.push({
              category: "Hygiene",
              checkId: "stale_label",
              severity: "fragile",
              sheetIndex: ctx.sheetIndex,
              sheet: ctx.sheet.name,
              startRow: cell.row,
              startCol: cell.col,
              cell: cell.address,
              issue: `Stale header label "${txt}" references FY${String(yr).slice(2)} inside an FY${String(dominantYear).slice(2)} model.`,
              fix: `Update ${ctx.sheet.name}!${cell.address} to reflect FY${String(dominantYear).slice(2)} and remove draft version markers.`,
              evidence: { cachedValue: txt },
            });
          }
        } else if (hasDraftTag && cell.row <= 2) {
          drafts.push({
            category: "Hygiene",
            checkId: "stale_label",
            severity: "fragile",
            sheetIndex: ctx.sheetIndex,
            sheet: ctx.sheet.name,
            startRow: cell.row,
            startCol: cell.col,
            cell: cell.address,
            issue: `Header label "${txt}" still contains a draft/version marker.`,
            fix: `Update ${ctx.sheet.name}!${cell.address} to the final FY${String(dominantYear).slice(2)} title before sending.`,
            evidence: { cachedValue: txt },
          });
        }
      }
    }
  }

  // 5d. External workbook links
  if (evaluated.hasFormulas) {
    for (const ctx of contexts) {
      const orderedCells = Object.values(ctx.sheet.cells).sort((a, b) =>
        a.row !== b.row ? a.row - b.row : a.col - b.col,
      );
      for (const cell of orderedCells) {
        if (!cell.formula) continue;
        const meta = analyzeFormula(cell.formula, ctx.sheet.name);
        if (meta.externalLinks.length === 0) continue;
        const link = meta.externalLinks[0];
        drafts.push({
          category: "Hygiene",
          checkId: "external_link",
          severity: "fragile",
          sheetIndex: ctx.sheetIndex,
          sheet: ctx.sheet.name,
          startRow: cell.row,
          startCol: cell.col,
          cell: cell.address,
          issue: `Formula links to external workbook (${link}), which will break or display stale values when sent externally.`,
          fix: `Break the external link in ${ctx.sheet.name}!${cell.address} by importing the source data into an internal tab or documented input cell.`,
          evidence: {
            formula: `=${cell.formula}`,
            cachedValue: cell.cachedValue,
          },
        });
      }
    }
  }

  /* =================================================
   * DETERMINISTIC ORDERING & REPORT ASSEMBLY
   * ================================================= */

  const severityRank = (s: SanitySeverity) => (s === "wrong_now" ? 0 : 1);

  drafts.sort((a, b) => {
    const sDiff = severityRank(a.severity) - severityRank(b.severity);
    if (sDiff !== 0) return sDiff;
    if (a.sheetIndex !== b.sheetIndex) return a.sheetIndex - b.sheetIndex;
    if (a.startRow !== b.startRow) return a.startRow - b.startRow;
    if (a.startCol !== b.startCol) return a.startCol - b.startCol;
    const cDiff = a.checkId.localeCompare(b.checkId);
    if (cDiff !== 0) return cDiff;
    return a.cell.localeCompare(b.cell);
  });

  const findings: SanityFinding[] = drafts.map((d, idx) => ({
    id: `F-${String(idx + 1).padStart(3, "0")}`,
    category: d.category,
    checkId: d.checkId,
    severity: d.severity,
    sheet: d.sheet,
    cell: d.cell,
    location: `${d.sheet}!${d.cell}`,
    issue: d.issue,
    fix: d.fix,
    evidence: d.evidence,
  }));

  const categoryStatuses: CategoryStatus[] = ALL_SANITY_CATEGORIES.map((category) => {
    const count = findings.filter((f) => f.category === category).length;

    let assessable = true;
    let reason: string | undefined;

    if (category === "Formula integrity") {
      if (!evaluated.hasFormulas) {
        assessable = false;
        reason = "Values-only input contains no formulas; pattern breaks, anchors, and SUM range checks could not run.";
      }
    } else if (category === "Buried hardcodes") {
      if (!evaluated.hasFormulas) {
        assessable = false;
        reason = "Values-only input contains no formulas; hardcoded cells, magic numbers, and assumption bypasses cannot be distinguished from calculated cells.";
      }
    } else if (category === "Cross-tab consistency") {
      if (evaluated.sheets.length <= 1) {
        assessable = false;
        reason = "Single-tab input has no companion tabs or Assumptions schedule for cross-tab consistency checks.";
      }
    } else if (category === "Hygiene") {
      if (evaluated.sourceKind === "csv") {
        assessable = false;
        reason = "CSV exports strip hidden row/column metadata and external workbook link formulas.";
      }
    }

    if (count > 0) {
      return { category, state: "findings", findingCount: count, reason };
    }
    if (!assessable) {
      return { category, state: "not_assessable", findingCount: 0, reason };
    }
    return { category, state: "clean", findingCount: 0 };
  });

  const reviewedClean = categoryStatuses
    .filter((cs) => cs.state === "clean")
    .map((cs) => cs.category);

  const wrongNowCount = findings.filter((f) => f.severity === "wrong_now").length;
  const fragileCount = findings.filter((f) => f.severity === "fragile").length;
  const hasNotAssessable = categoryStatuses.some((cs) => cs.state === "not_assessable");

  let verdict: SanityVerdictCode;
  let verdictLabel: string;
  let verdictRationale: string;

  if (wrongNowCount > 0) {
    verdict = "dont_send";
    verdictLabel = "🔴 Don't send yet — it produces wrong numbers";
    verdictRationale = `${wrongNowCount} wrong-now finding${wrongNowCount === 1 ? "" : "s"} and ${fragileCount} fragile issue${fragileCount === 1 ? "" : "s"} detected across ${evaluated.sheets.length} tab${evaluated.sheets.length === 1 ? "" : "s"}.`;
  } else if (!evaluated.hasFormulas || evaluated.sourceKind === "csv" || hasNotAssessable) {
    verdict = "limited_pass";
    verdictLabel = "⚪ Limited pass — values-only input; formula-level checks did not run";
    const skipped = categoryStatuses
      .filter((cs) => cs.state === "not_assessable")
      .map((cs) => cs.category)
      .join(", ");
    verdictRationale = `Value-level ties passed with no wrong numbers detected, but ${skipped} could not be assessed without formulas and workbook metadata.`;
  } else if (fragileCount > 0) {
    verdict = "sendable_after_fixes";
    verdictLabel = "🟡 Sendable after the fixes below";
    verdictRationale = `All live calculations tie today, but ${fragileCount} fragile issue${fragileCount === 1 ? "" : "s"} will break or mislead on future updates.`;
  } else {
    verdict = "clean";
    verdictLabel = "✅ Ties clean, safe to send";
    verdictRationale = `All 5 checklist categories ran cleanly across ${evaluated.sheets.length} tab${evaluated.sheets.length === 1 ? "" : "s"} with 0 findings.`;
  }

  const fixFirst = findings.slice(0, 3);

  const whatPassCantSee: string[] = [];
  for (const cs of categoryStatuses) {
    if (cs.state === "not_assessable" && cs.reason) {
      whatPassCantSee.push(`${cs.category} not assessable: ${cs.reason}`);
    }
  }
  if (evaluated.missingCachedValuesCount > 0) {
    whatPassCantSee.push(
      `${evaluated.missingCachedValuesCount} formula cell${evaluated.missingCachedValuesCount === 1 ? "" : "s"} lacked saved Excel cached values; TieCheck evaluated them live, but last-saved display values could not be compared.`,
    );
  }
  if (findings.some((f) => f.checkId === "external_link")) {
    whatPassCantSee.push(
      "External workbook link targets could not be opened; their cached values were preserved without external verification.",
    );
  }
  whatPassCantSee.push(
    "No prior draft version was provided for version-over-version drift checks, and internal consistency does not guarantee agreement with source ERP/CRM/HRIS systems.",
  );

  let totalCells = 0;
  let formulaCells = 0;
  for (const s of evaluated.sheets) {
    for (const c of Object.values(s.cells)) {
      totalCells++;
      if (c.formula) formulaCells++;
    }
  }

  const report: SanityReport = {
    modelName: evaluated.fileName,
    tabs: evaluated.sheets.map((s) => s.name),
    periodCovered: evaluated.periodLabel ?? (dominantYear ? `FY${String(dominantYear).slice(2)}` : "Unspecified period"),
    sourceKind: evaluated.sourceKind,
    verdict,
    verdictLabel,
    verdictRationale,
    findings,
    categoryStatuses,
    reviewedClean,
    fixFirst,
    whatPassCantSee,
    markdown: "",
    stats: {
      wrongNow: wrongNowCount,
      fragile: fragileCount,
      totalCells,
      formulaCells,
      staleCacheCells: evaluated.staleCachedValuesCount,
      missingCacheCells: evaluated.missingCachedValuesCount,
    },
  };

  report.markdown = formatSanityReportMarkdown(report);
  return report;
}

export function formatSanityReportMarkdown(report: SanityReport): string {
  const lines: string[] = [];

  lines.push("## 🔎 Model Sanity Report");
  lines.push("");
  lines.push(
    `**Model reviewed:** ${report.modelName} — tabs: ${report.tabs.join(", ")} — period: ${report.periodCovered}`,
  );
  lines.push(`**Verdict:** ${report.verdictLabel} — ${report.verdictRationale}`);
  lines.push("");
  lines.push("---");
  lines.push("");
  lines.push("### Findings");
  lines.push("");

  if (report.findings.length === 0) {
    lines.push("No findings");
  } else {
    lines.push("| # | Sev | Location | Issue | Fix |");
    lines.push("|---|-----|----------|-------|-----|");
    report.findings.forEach((f, idx) => {
      const sevGlyph = f.severity === "wrong_now" ? "✗" : "⚠";
      const safeIssue = f.issue.replace(/\|/g, "\\|");
      const safeFix = f.fix.replace(/\|/g, "\\|");
      lines.push(`| ${idx + 1} | ${sevGlyph} | ${f.location} | ${safeIssue} | ${safeFix} |`);
    });
  }

  lines.push("");
  const cleanText =
    report.reviewedClean.length > 0
      ? report.reviewedClean.join(", ")
      : "None — every assessable category had findings or could not run.";
  lines.push(`**Reviewed clean:** ${cleanText}`);
  lines.push("");
  lines.push("---");
  lines.push("");
  lines.push("### 🔧 Fix these first");
  lines.push("");

  if (report.fixFirst.length === 0) {
    lines.push("Nothing — no findings.");
  } else {
    report.fixFirst.forEach((f, idx) => {
      lines.push(`${idx + 1}. **${f.location}** — ${f.issue} Fix: ${f.fix}`);
    });
  }

  lines.push("");
  lines.push("---");
  lines.push("");
  lines.push("### What this pass can't see");
  lines.push("");
  for (const item of report.whatPassCantSee) {
    lines.push(`- ${item}`);
  }

  lines.push("");
  lines.push("---");
  lines.push("");
  lines.push(
    "*Fix the list and re-run me — same checklist, so you can confirm it goes to zero. Want me to walk through the fixes one by one?*",
  );

  return lines.join("\n");
}
