import * as XLSX from "xlsx";
import type {
  BudgetLine,
  BudgetVersion,
  CellRecord,
  CellValue,
  ExcelErrorCode,
  LineKind,
  SheetModel,
  WorkbookModel,
} from "../types.js";

const EXCEL_ERROR_CODES: ReadonlySet<string> = new Set<ExcelErrorCode>([
  "#REF!",
  "#DIV/0!",
  "#VALUE!",
  "#N/A",
  "#NAME?",
  "#NUM!",
  "#CYCLE!",
]);

const ERROR_NUM_TO_CODE: Record<number, ExcelErrorCode> = {
  0x00: "#VALUE!", // #NULL! mapped to #VALUE!
  0x07: "#DIV/0!",
  0x0f: "#VALUE!",
  0x17: "#REF!",
  0x1d: "#NAME?",
  0x24: "#NUM!",
  0x2a: "#N/A",
};

const ERROR_CODE_TO_NUM: Record<ExcelErrorCode, number> = {
  "#DIV/0!": 0x07,
  "#VALUE!": 0x0f,
  "#REF!": 0x17,
  "#NAME?": 0x1d,
  "#NUM!": 0x24,
  "#N/A": 0x2a,
  "#CYCLE!": 0x0f,
};

export function colToIndex(col: string): number {
  const clean = col.trim().toUpperCase();
  if (!/^[A-Z]+$/.test(clean)) {
    throw new Error(`Invalid column label: "${col}"`);
  }
  let idx = 0;
  for (let i = 0; i < clean.length; i++) {
    idx = idx * 26 + (clean.charCodeAt(i) - 64);
  }
  return idx;
}

export function indexToCol(index: number): string {
  if (!Number.isInteger(index) || index < 1) {
    throw new Error(`Invalid 1-indexed column index: ${index}`);
  }
  let n = index;
  let result = "";
  while (n > 0) {
    const rem = (n - 1) % 26;
    result = String.fromCharCode(65 + rem) + result;
    n = Math.floor((n - 1) / 26);
  }
  return result;
}

export function parseCellRef(addr: string): { row: number; col: number } | null {
  const match = /^\$?([A-Za-z]{1,3})\$?([1-9][0-9]*)$/.exec(addr.trim());
  if (!match) return null;
  const col = colToIndex(match[1]);
  const row = Number.parseInt(match[2], 10);
  if (col < 1 || col > 16384 || row < 1 || row > 1048576) return null;
  return { row, col };
}

export function formatCellRef(row: number, col: number): string {
  return `${indexToCol(col)}${row}`;
}

function asExcelError(val: unknown): ExcelErrorCode | undefined {
  if (typeof val !== "string") return undefined;
  const upper = val.trim().toUpperCase();
  if (EXCEL_ERROR_CODES.has(upper)) {
    return upper as ExcelErrorCode;
  }
  return undefined;
}

function toUint8Array(buffer: ArrayBuffer | Uint8Array): Uint8Array {
  if (buffer instanceof Uint8Array) return buffer;
  return new Uint8Array(buffer);
}

function detectPeriodLabel(sheets: SheetModel[]): string | undefined {
  const fyCounts = new Map<string, number>();
  const quarters = new Set<string>();
  for (const sheet of sheets) {
    for (const cell of Object.values(sheet.cells)) {
      if (cell.row > 4) continue;
      if (typeof cell.cachedValue !== "string") continue;
      const text = cell.cachedValue;
      const fyMatches = text.match(/\bFY\d{2,4}\b/gi);
      if (fyMatches) {
        for (const m of fyMatches) {
          const norm = m.toUpperCase();
          fyCounts.set(norm, (fyCounts.get(norm) ?? 0) + 1);
        }
      }
      const qMatches = text.match(/\bQ[1-4]\b/gi);
      if (qMatches) {
        for (const q of qMatches) {
          quarters.add(q.toUpperCase());
        }
      }
    }
  }
  if (fyCounts.size === 0) return undefined;
  let bestFy = "";
  let bestCount = -1;
  for (const [fy, count] of fyCounts.entries()) {
    if (count > bestCount) {
      bestFy = fy;
      bestCount = count;
    }
  }
  if (quarters.size > 0) {
    const sortedQ = Array.from(quarters).sort();
    const span = sortedQ.length > 1 ? `${sortedQ[0]}–${sortedQ[sortedQ.length - 1]}` : sortedQ[0];
    return `${bestFy} (${span})`;
  }
  return bestFy;
}

function parseCsvRows(csvText: string): string[][] {
  const cleaned = csvText.replace(/^\uFEFF/, "");
  const rows: string[][] = [];
  let row: string[] = [];
  let field = "";
  let inQuotes = false;

  for (let i = 0; i < cleaned.length; i++) {
    const ch = cleaned[i];
    if (inQuotes) {
      if (ch === '"') {
        if (cleaned[i + 1] === '"') {
          field += '"';
          i++;
        } else {
          inQuotes = false;
        }
      } else {
        field += ch;
      }
    } else {
      if (ch === '"') {
        inQuotes = true;
      } else if (ch === ",") {
        row.push(field);
        field = "";
      } else if (ch === "\r") {
        if (cleaned[i + 1] === "\n") i++;
        row.push(field);
        rows.push(row);
        row = [];
        field = "";
      } else if (ch === "\n") {
        row.push(field);
        rows.push(row);
        row = [];
        field = "";
      } else {
        field += ch;
      }
    }
  }

  if (field.length > 0 || row.length > 0) {
    row.push(field);
    rows.push(row);
  }

  // Drop trailing completely empty rows
  while (rows.length > 0 && rows[rows.length - 1].every((c) => c.trim() === "")) {
    rows.pop();
  }
  return rows;
}

function parseCsvScalar(raw: string): {
  value: CellValue;
  numberFormat?: string;
  error?: ExcelErrorCode;
} {
  const trimmed = raw.trim();
  if (trimmed === "") return { value: null };

  const err = asExcelError(trimmed);
  if (err) {
    return { value: err, error: err };
  }

  if (/^TRUE$/i.test(trimmed)) return { value: true };
  if (/^FALSE$/i.test(trimmed)) return { value: false };

  // Percentage: e.g. 6.5%, -12.3%, (4.2%)
  const pctMatch = /^(\()?([+-]?\d[\d,]*(?:\.\d+)?)%(\))?$/.exec(trimmed);
  if (pctMatch && Boolean(pctMatch[1]) === Boolean(pctMatch[3])) {
    const num = Number(pctMatch[2].replace(/,/g, ""));
    if (!Number.isNaN(num)) {
      const signed = pctMatch[1] ? -Math.abs(num) : num;
      return { value: signed / 100, numberFormat: "0.0%" };
    }
  }

  // Accounting / currency / comma number: e.g. $1,250.50, ($1,250), -$420, 1,200
  const numMatch = /^(\()?\s*([+-])?\s*(\$)?\s*(\d[\d,]*(?:\.\d+)?)\s*(\))?$/.exec(trimmed);
  if (numMatch && Boolean(numMatch[1]) === Boolean(numMatch[5])) {
    const rawNum = numMatch[4].replace(/,/g, "");
    const num = Number(rawNum);
    if (!Number.isNaN(num)) {
      const isNeg = Boolean(numMatch[1]) || numMatch[2] === "-";
      const signed = isNeg ? -Math.abs(num) : num;
      const hasDollar = Boolean(numMatch[3]);
      const hasComma = numMatch[4].includes(",");
      const numberFormat = hasDollar
        ? "$#,##0;($#,##0)"
        : hasComma
          ? "#,##0;(#,##0)"
          : undefined;
      return { value: signed, numberFormat };
    }
  }

  return { value: trimmed };
}

export function parseCsvText(csvText: string, fileName: string): WorkbookModel {
  const rawRows = parseCsvRows(csvText);
  const cells: Record<string, CellRecord> = {};
  let maxRow = 0;
  let maxCol = 0;

  for (let r = 0; r < rawRows.length; r++) {
    const rowArr = rawRows[r];
    for (let c = 0; c < rowArr.length; c++) {
      const parsed = parseCsvScalar(rowArr[c]);
      if (parsed.value === null) continue;
      const rowNum = r + 1;
      const colNum = c + 1;
      const address = formatCellRef(rowNum, colNum);
      const record: CellRecord = {
        address,
        row: rowNum,
        col: colNum,
        cachedValue: parsed.value,
      };
      if (parsed.numberFormat) record.numberFormat = parsed.numberFormat;
      if (parsed.error) record.error = parsed.error;
      cells[address] = record;
      if (rowNum > maxRow) maxRow = rowNum;
      if (colNum > maxCol) maxCol = colNum;
    }
  }

  const baseName = fileName
    .replace(/^.*[\\/]/, "")
    .replace(/\.csv$/i, "")
    .trim();
  const sheetName = (baseName || "Sheet1").slice(0, 31);

  const sheet: SheetModel = {
    name: sheetName,
    maxRow,
    maxCol,
    cells,
    hiddenRows: [],
    hiddenCols: [],
  };

  return {
    fileName,
    sourceKind: "csv",
    periodLabel: detectPeriodLabel([sheet]),
    sheets: [sheet],
    hasFormulas: false,
    missingCachedValuesCount: 0,
    staleCachedValuesCount: 0,
  };
}

export function parseWorkbookBuffer(
  buffer: ArrayBuffer | Uint8Array,
  fileName: string,
): WorkbookModel {
  const bytes = toUint8Array(buffer);
  const lower = fileName.toLowerCase();

  if (lower.endsWith(".csv")) {
    const text = new TextDecoder("utf-8").decode(bytes);
    return parseCsvText(text, fileName);
  }

  const sourceKind: "xlsx" | "xlsm" = lower.endsWith(".xlsm") ? "xlsm" : "xlsx";
  const book = XLSX.read(bytes, {
    type: "array",
    cellFormula: true,
    cellNF: true,
    cellStyles: true,
    cellDates: false,
    sheetStubs: true,
  });

  const sheets: SheetModel[] = [];
  let hasFormulas = false;
  let missingCachedValuesCount = 0;

  for (const sheetName of book.SheetNames) {
    const ws = book.Sheets[sheetName];
    if (!ws) continue;

    const cells: Record<string, CellRecord> = {};
    let maxRow = 0;
    let maxCol = 0;

    for (const key of Object.keys(ws)) {
      if (key.startsWith("!")) continue;
      const coord = parseCellRef(key);
      if (!coord) continue;

      const rawCell = ws[key] as XLSX.CellObject | undefined;
      if (!rawCell) continue;

      const formula =
        typeof rawCell.f === "string" && rawCell.f.trim().length > 0
          ? rawCell.f.trim().replace(/^=/, "")
          : undefined;

      let cachedValue: CellValue = null;
      let error: ExcelErrorCode | undefined;

      if (rawCell.t === "e") {
        const errFromW = asExcelError(rawCell.w);
        const errFromV =
          typeof rawCell.v === "number"
            ? ERROR_NUM_TO_CODE[rawCell.v]
            : asExcelError(rawCell.v);
        error = errFromW ?? errFromV ?? "#VALUE!";
        cachedValue = error;
      } else if (rawCell.t === "n" && typeof rawCell.v === "number") {
        cachedValue = rawCell.v;
      } else if (rawCell.t === "b" && typeof rawCell.v === "boolean") {
        cachedValue = rawCell.v;
      } else if ((rawCell.t === "s" || (rawCell.t as string) === "str") && rawCell.v !== undefined) {
        const s = String(rawCell.v);
        const errFromS = asExcelError(s);
        if (errFromS) {
          error = errFromS;
          cachedValue = errFromS;
        } else {
          cachedValue = s;
        }
      } else if (rawCell.v !== undefined && rawCell.v !== null && rawCell.t !== "z") {
        if (typeof rawCell.v === "number" || typeof rawCell.v === "boolean") {
          cachedValue = rawCell.v;
        } else {
          cachedValue = String(rawCell.v);
        }
      }

      let comment: string | undefined;
      if (Array.isArray(rawCell.c) && rawCell.c.length > 0) {
        const joined = rawCell.c
          .map((item) => (typeof item?.t === "string" ? item.t.trim() : ""))
          .filter(Boolean)
          .join("\n");
        if (joined.length > 0) comment = joined;
      }

      const numberFormat =
        typeof rawCell.z === "string" && rawCell.z.length > 0 && rawCell.z !== "General"
          ? rawCell.z
          : undefined;

      // Skip truly empty stub cells without formula, value, or comment
      if (!formula && cachedValue === null && !comment) continue;

      if (formula) {
        hasFormulas = true;
        if (cachedValue === null) {
          missingCachedValuesCount++;
        }
      }

      const address = formatCellRef(coord.row, coord.col);
      const record: CellRecord = {
        address,
        row: coord.row,
        col: coord.col,
        cachedValue,
      };
      if (formula) record.formula = formula;
      if (error) record.error = error;
      if (numberFormat) record.numberFormat = numberFormat;
      if (comment) record.comment = comment;

      cells[address] = record;
      if (coord.row > maxRow) maxRow = coord.row;
      if (coord.col > maxCol) maxCol = coord.col;
    }

    const hiddenRows: number[] = [];
    const wsRows = ws["!rows"];
    if (Array.isArray(wsRows)) {
      for (let r = 0; r < wsRows.length; r++) {
        if (wsRows[r]?.hidden) {
          hiddenRows.push(r + 1);
          if (r + 1 > maxRow) maxRow = r + 1;
        }
      }
    }

    const hiddenCols: number[] = [];
    const wsCols = ws["!cols"];
    if (Array.isArray(wsCols)) {
      for (let c = 0; c < wsCols.length; c++) {
        if (wsCols[c]?.hidden) {
          hiddenCols.push(c + 1);
          if (c + 1 > maxCol) maxCol = c + 1;
        }
      }
    }

    sheets.push({
      name: sheetName,
      maxRow,
      maxCol,
      cells,
      hiddenRows,
      hiddenCols,
    });
  }

  return {
    fileName,
    sourceKind,
    periodLabel: detectPeriodLabel(sheets),
    sheets,
    hasFormulas,
    missingCachedValuesCount,
    staleCachedValuesCount: 0,
  };
}

export function serializeWorkbookToXlsx(wb: WorkbookModel): Uint8Array {
  const book = XLSX.utils.book_new();

  for (const sheet of wb.sheets) {
    const ws: XLSX.WorkSheet = {};
    let maxRow = Math.max(1, sheet.maxRow);
    let maxCol = Math.max(1, sheet.maxCol);

    for (const cell of Object.values(sheet.cells)) {
      if (cell.row > maxRow) maxRow = cell.row;
      if (cell.col > maxCol) maxCol = cell.col;

      const wsCell: XLSX.CellObject = { t: "z" };

      if (cell.formula) {
        wsCell.f = cell.formula.replace(/^=/, "");
        if (cell.cachedValue !== null && cell.cachedValue !== undefined) {
          const err = asExcelError(cell.cachedValue);
          if (err) {
            wsCell.t = "e";
            wsCell.v = ERROR_CODE_TO_NUM[err];
            wsCell.w = err;
          } else if (typeof cell.cachedValue === "number") {
            wsCell.t = "n";
            wsCell.v = cell.cachedValue;
          } else if (typeof cell.cachedValue === "boolean") {
            wsCell.t = "b";
            wsCell.v = cell.cachedValue;
          } else {
            wsCell.t = "s";
            wsCell.v = String(cell.cachedValue);
          }
        } else {
          // Preserve formula without writing a cached <v> element
          wsCell.t = "n";
          delete wsCell.v;
        }
      } else {
        if (cell.cachedValue === null || cell.cachedValue === undefined) {
          if (!cell.comment) continue;
          wsCell.t = "s";
          wsCell.v = "";
        } else {
          const err = asExcelError(cell.cachedValue);
          if (err) {
            wsCell.t = "e";
            wsCell.v = ERROR_CODE_TO_NUM[err];
            wsCell.w = err;
          } else if (typeof cell.cachedValue === "number") {
            wsCell.t = "n";
            wsCell.v = cell.cachedValue;
          } else if (typeof cell.cachedValue === "boolean") {
            wsCell.t = "b";
            wsCell.v = cell.cachedValue;
          } else {
            wsCell.t = "s";
            wsCell.v = String(cell.cachedValue);
          }
        }
      }

      if (cell.numberFormat) {
        wsCell.z = cell.numberFormat;
      }
      if (cell.comment) {
        wsCell.c = [{ a: "TieCheck", t: cell.comment }];
      }

      ws[cell.address] = wsCell;
    }

    ws["!ref"] = XLSX.utils.encode_range({
      s: { r: 0, c: 0 },
      e: { r: Math.max(0, maxRow - 1), c: Math.max(0, maxCol - 1) },
    });

    if (sheet.hiddenRows.length > 0) {
      const rows: XLSX.RowInfo[] = [];
      for (const r of sheet.hiddenRows) {
        if (r >= 1) rows[r - 1] = { hidden: true };
      }
      ws["!rows"] = rows;
    }

    if (sheet.hiddenCols.length > 0) {
      const cols: XLSX.ColInfo[] = [];
      for (const c of sheet.hiddenCols) {
        if (c >= 1) cols[c - 1] = { hidden: true };
      }
      ws["!cols"] = cols;
    }

    XLSX.utils.book_append_sheet(book, ws, sheet.name);
  }

  const out = XLSX.write(book, {
    type: "array",
    bookType: "xlsx",
    cellStyles: true,
  }) as ArrayBuffer | number[];

  return out instanceof Uint8Array ? out : new Uint8Array(out);
}

function escapeCsvField(val: string): string {
  if (/[",\r\n]/.test(val)) {
    return `"${val.replace(/"/g, '""')}"`;
  }
  return val;
}

export function serializeWorkbookToCsv(wb: WorkbookModel, sheetIndex = 0): string {
  const sheet = wb.sheets[sheetIndex];
  if (!sheet) return "";

  const lines: string[] = [];
  for (let r = 1; r <= sheet.maxRow; r++) {
    const rowFields: string[] = [];
    for (let c = 1; c <= sheet.maxCol; c++) {
      const addr = formatCellRef(r, c);
      const cell = sheet.cells[addr];
      if (!cell) {
        rowFields.push("");
        continue;
      }
      const val = cell.computedValue !== undefined ? cell.computedValue : cell.cachedValue;
      if (val === null || val === undefined) {
        rowFields.push("");
      } else if (typeof val === "number") {
        if (cell.numberFormat && cell.numberFormat.includes("%")) {
          rowFields.push(`${(val * 100).toFixed(1)}%`);
        } else {
          // Clean floating-point noise while preserving precision
          const rounded = Math.round(val * 10000) / 10000;
          rowFields.push(String(rounded));
        }
      } else if (typeof val === "boolean") {
        rowFields.push(val ? "TRUE" : "FALSE");
      } else {
        rowFields.push(escapeCsvField(val));
      }
    }
    lines.push(rowFields.join(","));
  }
  return lines.join("\n");
}

function normalizeLineKind(raw: string | undefined, lineName: string, dept: string): LineKind {
  const combined = `${raw ?? ""} ${lineName} ${dept}`.toLowerCase();
  if (raw) {
    const r = raw.trim().toLowerCase();
    if (/^(rev|revenue|sales|income|arr|mrr)/.test(r)) return "revenue";
    if (/^(cogs|cost of goods|cost of revenue|cost of sales|cor)/.test(r)) return "cogs";
    if (/^other.?inc/.test(r)) return "other_income";
    if (/^other.?exp/.test(r)) return "other_expense";
    if (/^(opex|operating expense|expense|sg&a|r&d|g&a|s&m)/.test(r)) return "opex";
  }
  if (/\b(revenue|arr|mrr|subscription|services revenue)\b/.test(combined)) return "revenue";
  if (/\b(cogs|cost of goods|cost of revenue|hosting cogs|support cogs)\b/.test(combined)) {
    return "cogs";
  }
  if (/\bother income\b/.test(combined)) return "other_income";
  if (/\bother expense\b/.test(combined)) return "other_expense";
  return "opex";
}

export function parseBudgetFile(
  buffer: ArrayBuffer | Uint8Array,
  fileName: string,
  versionName: string,
): BudgetVersion {
  const wb = parseWorkbookBuffer(buffer, fileName);
  const sheet =
    wb.sheets.find((s) => /budget|plan|p&l|lines/i.test(s.name)) ?? wb.sheets[0];

  if (!sheet) {
    return {
      versionName,
      asOfDate: "2026-11-01",
      lines: [],
    };
  }

  let asOfDate = "2026-11-01";
  let headerRow = -1;
  const colMap: {
    id?: number;
    department?: number;
    name?: number;
    kind?: number;
    amount?: number;
    comment?: number;
  } = {};

  for (let r = 1; r <= Math.min(12, sheet.maxRow); r++) {
    const rowHeaders: Array<{ col: number; text: string }> = [];
    for (let c = 1; c <= sheet.maxCol; c++) {
      const cell = sheet.cells[formatCellRef(r, c)];
      if (!cell || typeof cell.cachedValue !== "string") continue;
      const text = cell.cachedValue.trim();
      if (!text) continue;
      const dateMatch = /(?:as of|date)[:\s]+(\d{4}-\d{2}-\d{2}|[A-Za-z]+\s+\d{1,2},?\s+\d{4})/i.exec(
        text,
      );
      if (dateMatch) {
        asOfDate = dateMatch[1];
      }
      rowHeaders.push({ col: c, text });
    }

    const candidate: typeof colMap = {};
    for (const { col, text } of rowHeaders) {
      const lower = text.toLowerCase();
      if (!candidate.id && /^(account|acct|code|id|gl|gl[\s_-]?code|line[\s_-]?id|account[\s_-]?code)$/.test(lower)) {
        candidate.id = col;
      } else if (!candidate.department && /^(department|dept|team|cost[\s_-]?center|function|org|group)$/.test(lower)) {
        candidate.department = col;
      } else if (
        !candidate.name &&
        /^(line[\s_-]?item|line|name|description|item|account[\s_-]?name|line[\s_-]?name)$/.test(lower)
      ) {
        candidate.name = col;
      } else if (!candidate.kind && /^(type|kind|section|category|class|p&l[\s_-]?type)$/.test(lower)) {
        candidate.kind = col;
      } else if (
        !candidate.amount &&
        /^(amount|budget|value|total|annual|spend|dollars|fy\d{2,4}.*|amount\s*\(\$k?\))$/.test(lower)
      ) {
        candidate.amount = col;
      } else if (!candidate.comment && /^(comment|comments|note|notes|reason|memo|rationale)$/.test(lower)) {
        candidate.comment = col;
      }
    }

    if (candidate.amount && (candidate.name || candidate.department)) {
      headerRow = r;
      Object.assign(colMap, candidate);
      break;
    }
  }

  // Fallback column layout if no header row matched: Col 1 = Dept, Col 2 = Name, Col 3 = Amount
  if (headerRow === -1) {
    headerRow = 1;
    colMap.department = 1;
    colMap.name = 2;
    colMap.amount = 3;
  }

  const lines: BudgetLine[] = [];

  for (let r = headerRow + 1; r <= sheet.maxRow; r++) {
    const getCell = (c?: number): CellRecord | undefined =>
      c ? sheet.cells[formatCellRef(r, c)] : undefined;
    const getStr = (c?: number): string => {
      const cell = getCell(c);
      if (!cell) return "";
      const val = cell.computedValue !== undefined ? cell.computedValue : cell.cachedValue;
      return val === null || val === undefined ? "" : String(val).trim();
    };
    const getNum = (c?: number): number | null => {
      const cell = getCell(c);
      if (!cell) return null;
      const val = cell.computedValue !== undefined ? cell.computedValue : cell.cachedValue;
      if (typeof val === "number") return val;
      if (typeof val === "string") {
        const parsed = parseCsvScalar(val);
        return typeof parsed.value === "number" ? parsed.value : null;
      }
      return null;
    };

    const id = getStr(colMap.id) || undefined;
    const department = getStr(colMap.department) || "General";
    const name = getStr(colMap.name);
    const kindStr = getStr(colMap.kind) || undefined;
    const amount = getNum(colMap.amount);
    const commentText = getStr(colMap.comment);
    const amountCellComment = getCell(colMap.amount)?.comment;
    const nameCellComment = getCell(colMap.name)?.comment;
    const comment = commentText || amountCellComment || nameCellComment || undefined;

    if (!name && !id) continue;
    if (amount === null) continue;

    // Skip summary/total rows
    const checkLabel = (name || department).trim();
    if (!id && /^(total|subtotal|grand total|gross profit|ebitda|operating income|net income)\b/i.test(checkLabel)) {
      continue;
    }

    const line: BudgetLine = {
      department,
      name: name || id || `Row ${r}`,
      kind: normalizeLineKind(kindStr, name, department),
      amount,
    };
    if (id) line.id = id;
    if (comment) line.comment = comment;
    lines.push(line);
  }

  return {
    versionName,
    asOfDate,
    lines,
  };
}
