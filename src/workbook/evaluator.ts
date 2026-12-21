import type {
  CellProvenance,
  CellRecord,
  CellValue,
  ExcelErrorCode,
  SheetModel,
  WorkbookModel,
} from "../types.js";
import { colToIndex, formatCellRef, parseCellRef } from "./parser.js";

const EXCEL_ERRORS: ReadonlySet<string> = new Set<ExcelErrorCode>([
  "#REF!",
  "#DIV/0!",
  "#VALUE!",
  "#N/A",
  "#NAME?",
  "#NUM!",
  "#CYCLE!",
]);

export function isExcelError(v: unknown): v is ExcelErrorCode {
  return typeof v === "string" && EXCEL_ERRORS.has(v.toUpperCase());
}

/* ===========================
 * Formula Tokenizer
 * =========================== */

export type TokenType =
  | "NUMBER"
  | "STRING"
  | "BOOLEAN"
  | "ERROR"
  | "FUNC"
  | "CELL_REF"
  | "SHEET_PREFIX"
  | "EXT_PREFIX"
  | "IDENT"
  | "OP"
  | "LPAREN"
  | "RPAREN"
  | "COMMA"
  | "COLON"
  | "PERCENT"
  | "EOF";

export interface FormulaToken {
  type: TokenType;
  value: string;
  raw: string;
  pos: number;
}

const CELL_REF_RE = /^\$?[A-Za-z]{1,3}\$?[1-9][0-9]*$/;

export function tokenizeFormula(formula: string): FormulaToken[] {
  const src = formula.trim().replace(/^=/, "");
  const tokens: FormulaToken[] = [];
  let i = 0;

  while (i < src.length) {
    const ch = src[i];

    // Whitespace
    if (/\s/.test(ch)) {
      i++;
      continue;
    }

    // String literal "..."
    if (ch === '"') {
      const start = i;
      i++;
      let val = "";
      while (i < src.length) {
        if (src[i] === '"') {
          if (src[i + 1] === '"') {
            val += '"';
            i += 2;
          } else {
            i++;
            break;
          }
        } else {
          val += src[i];
          i++;
        }
      }
      tokens.push({ type: "STRING", value: val, raw: src.slice(start, i), pos: start });
      continue;
    }

    // Excel error literal #REF!, #DIV/0!, #VALUE!, #N/A, #NAME?, #NUM!, #CYCLE!
    if (ch === "#") {
      const start = i;
      const slice = src.slice(i);
      const errMatch = /^#(REF!|DIV\/0!|VALUE!|N\/A|NAME\?|NUM!|CYCLE!|NULL!)/i.exec(slice);
      if (errMatch) {
        const raw = errMatch[0];
        const norm = raw.toUpperCase() === "#NULL!" ? "#VALUE!" : raw.toUpperCase();
        tokens.push({ type: "ERROR", value: norm, raw, pos: start });
        i += raw.length;
        continue;
      }
    }

    // Quoted sheet or external prefix: 'Summary P&L'! or '[Q3_Actuals.xlsx]ERP'!
    if (ch === "'") {
      const start = i;
      i++;
      let name = "";
      while (i < src.length) {
        if (src[i] === "'") {
          if (src[i + 1] === "'") {
            name += "'";
            i += 2;
          } else {
            i++;
            break;
          }
        } else {
          name += src[i];
          i++;
        }
      }
      if (src[i] === "!") {
        i++;
        const isExt = /\[[^\]]+\]/.test(name);
        tokens.push({
          type: isExt ? "EXT_PREFIX" : "SHEET_PREFIX",
          value: name,
          raw: src.slice(start, i),
          pos: start,
        });
        continue;
      }
      tokens.push({ type: "IDENT", value: name, raw: src.slice(start, i), pos: start });
      continue;
    }

    // Unquoted external workbook reference: [Q3_Actuals.xlsx]ERP!
    if (ch === "[") {
      const start = i;
      const extMatch = /^\[[^\]]+\][^!\s()+\-*/^,=<>:]+!/.exec(src.slice(i));
      if (extMatch) {
        const raw = extMatch[0];
        tokens.push({
          type: "EXT_PREFIX",
          value: raw.slice(0, -1),
          raw,
          pos: start,
        });
        i += raw.length;
        continue;
      }
    }

    // Number literal (digits or .digits, optional scientific notation)
    if (/[0-9]/.test(ch) || (ch === "." && i + 1 < src.length && /[0-9]/.test(src[i + 1]))) {
      const start = i;
      const numMatch = /^(?:\d+(?:\.\d*)?|\.\d+)(?:[eE][+-]?\d+)?/.exec(src.slice(i));
      if (numMatch) {
        const raw = numMatch[0];
        tokens.push({ type: "NUMBER", value: raw, raw, pos: start });
        i += raw.length;
        continue;
      }
    }

    // Multi-char operators
    const two = src.slice(i, i + 2);
    if (two === "<>" || two === "<=" || two === ">=") {
      tokens.push({ type: "OP", value: two, raw: two, pos: i });
      i += 2;
      continue;
    }

    // Single-char punctuation & operators
    if (ch === "(") {
      tokens.push({ type: "LPAREN", value: ch, raw: ch, pos: i++ });
      continue;
    }
    if (ch === ")") {
      tokens.push({ type: "RPAREN", value: ch, raw: ch, pos: i++ });
      continue;
    }
    if (ch === ",") {
      tokens.push({ type: "COMMA", value: ch, raw: ch, pos: i++ });
      continue;
    }
    if (ch === ":") {
      tokens.push({ type: "COLON", value: ch, raw: ch, pos: i++ });
      continue;
    }
    if (ch === "%") {
      tokens.push({ type: "PERCENT", value: ch, raw: ch, pos: i++ });
      continue;
    }
    if ("+-*/^=<>&".includes(ch)) {
      tokens.push({ type: "OP", value: ch, raw: ch, pos: i++ });
      continue;
    }

    // Identifier, sheet prefix, function name, boolean, or cell reference
    if (/[A-Za-z_$]/.test(ch)) {
      const start = i;
      while (i < src.length && /[A-Za-z0-9_.$]/.test(src[i])) {
        i++;
      }
      const word = src.slice(start, i);
      // Peek next non-space char? For `!` and `(`, Excel requires immediate follow (no space before `!`)
      if (src[i] === "!") {
        i++;
        tokens.push({
          type: "SHEET_PREFIX",
          value: word,
          raw: src.slice(start, i),
          pos: start,
        });
        continue;
      }
      if (src[i] === "(") {
        tokens.push({ type: "FUNC", value: word.toUpperCase(), raw: word, pos: start });
        continue;
      }
      const upper = word.toUpperCase();
      if (upper === "TRUE" || upper === "FALSE") {
        tokens.push({ type: "BOOLEAN", value: upper, raw: word, pos: start });
        continue;
      }
      if (CELL_REF_RE.test(word) && parseCellRef(word) !== null) {
        tokens.push({ type: "CELL_REF", value: word.toUpperCase(), raw: word, pos: start });
        continue;
      }
      tokens.push({ type: "IDENT", value: word, raw: word, pos: start });
      continue;
    }

    // Unknown character: emit IDENT so parser cleanly raises #VALUE! or #NAME?
    tokens.push({ type: "IDENT", value: ch, raw: ch, pos: i++ });
  }

  tokens.push({ type: "EOF", value: "", raw: "", pos: src.length });
  return tokens;
}

/* ===========================
 * Static Formula Analysis Helpers
 * =========================== */

export interface FormulaCellRefInfo {
  sheet: string;
  isCrossSheet: boolean;
  isExternal: boolean;
  externalTarget?: string;
  rawRef: string;
  row: number;
  col: number;
  absRow: boolean;
  absCol: boolean;
}

export interface FormulaRangeRefInfo {
  sheet: string;
  isCrossSheet: boolean;
  isExternal: boolean;
  startRow: number;
  startCol: number;
  endRow: number;
  endCol: number;
  rawRange: string;
}

export interface ParsedFormulaMetadata {
  cellRefs: FormulaCellRefInfo[];
  rangeRefs: FormulaRangeRefInfo[];
  externalLinks: string[];
  numericLiterals: Array<{ raw: string; value: number; isPercent: boolean }>;
  hasCrossSheetRef: boolean;
}

function parseAbsFlags(ref: string): {
  row: number;
  col: number;
  absRow: boolean;
  absCol: boolean;
} | null {
  const m = /^(\$)?([A-Za-z]{1,3})(\$)?([1-9][0-9]*)$/.exec(ref.trim());
  if (!m) return null;
  const col = colToIndex(m[2]);
  const row = Number.parseInt(m[4], 10);
  if (col < 1 || col > 16384) return null;
  return {
    row,
    col,
    absCol: Boolean(m[1]),
    absRow: Boolean(m[3]),
  };
}

export function analyzeFormula(formula: string, currentSheet: string): ParsedFormulaMetadata {
  const tokens = tokenizeFormula(formula);
  const cellRefs: FormulaCellRefInfo[] = [];
  const rangeRefs: FormulaRangeRefInfo[] = [];
  const externalLinks: string[] = [];
  const numericLiterals: Array<{ raw: string; value: number; isPercent: boolean }> = [];
  let hasCrossSheetRef = false;

  for (let i = 0; i < tokens.length; i++) {
    const tok = tokens[i];

    if (tok.type === "EXT_PREFIX") {
      hasCrossSheetRef = true;
      const next = tokens[i + 1];
      if (next && next.type === "CELL_REF") {
        // Check if it's a range
        if (tokens[i + 2]?.type === "COLON" && tokens[i + 3]?.type === "CELL_REF") {
          const rawRange = `${tok.raw}${next.raw}:${tokens[i + 3].raw}`;
          externalLinks.push(rawRange);
          const p1 = parseAbsFlags(next.value);
          const p2 = parseAbsFlags(tokens[i + 3].value);
          if (p1 && p2) {
            rangeRefs.push({
              sheet: tok.value,
              isCrossSheet: true,
              isExternal: true,
              startRow: Math.min(p1.row, p2.row),
              startCol: Math.min(p1.col, p2.col),
              endRow: Math.max(p1.row, p2.row),
              endCol: Math.max(p1.col, p2.col),
              rawRange,
            });
          }
          i += 3;
        } else {
          const rawRef = `${tok.raw}${next.raw}`;
          externalLinks.push(rawRef);
          const p = parseAbsFlags(next.value);
          if (p) {
            cellRefs.push({
              sheet: tok.value,
              isCrossSheet: true,
              isExternal: true,
              externalTarget: tok.value,
              rawRef,
              ...p,
            });
          }
          i += 1;
        }
      } else {
        externalLinks.push(tok.raw);
      }
      continue;
    }

    if (tok.type === "SHEET_PREFIX") {
      const sheetName = tok.value;
      const isCrossSheet = sheetName.toLowerCase() !== currentSheet.toLowerCase();
      if (isCrossSheet) hasCrossSheetRef = true;

      const next = tokens[i + 1];
      if (next && next.type === "CELL_REF") {
        if (tokens[i + 2]?.type === "COLON") {
          // Handle Sheet!A1:B5 or Sheet!A1:Sheet!B5
          let endTok = tokens[i + 3];
          let skip = 3;
          if (endTok?.type === "SHEET_PREFIX" && tokens[i + 4]?.type === "CELL_REF") {
            endTok = tokens[i + 4];
            skip = 4;
          }
          if (endTok && endTok.type === "CELL_REF") {
            const p1 = parseAbsFlags(next.value);
            const p2 = parseAbsFlags(endTok.value);
            if (p1 && p2) {
              rangeRefs.push({
                sheet: sheetName,
                isCrossSheet,
                isExternal: false,
                startRow: Math.min(p1.row, p2.row),
                startCol: Math.min(p1.col, p2.col),
                endRow: Math.max(p1.row, p2.row),
                endCol: Math.max(p1.col, p2.col),
                rawRange: `${tok.raw}${next.raw}:${endTok.raw}`,
              });
            }
            i += skip;
            continue;
          }
        }
        const p = parseAbsFlags(next.value);
        if (p) {
          cellRefs.push({
            sheet: sheetName,
            isCrossSheet,
            isExternal: false,
            rawRef: `${tok.raw}${next.raw}`,
            ...p,
          });
        }
        i += 1;
      }
      continue;
    }

    if (tok.type === "CELL_REF") {
      if (tokens[i + 1]?.type === "COLON" && tokens[i + 2]?.type === "CELL_REF") {
        const p1 = parseAbsFlags(tok.value);
        const p2 = parseAbsFlags(tokens[i + 2].value);
        if (p1 && p2) {
          rangeRefs.push({
            sheet: currentSheet,
            isCrossSheet: false,
            isExternal: false,
            startRow: Math.min(p1.row, p2.row),
            startCol: Math.min(p1.col, p2.col),
            endRow: Math.max(p1.row, p2.row),
            endCol: Math.max(p1.col, p2.col),
            rawRange: `${tok.raw}:${tokens[i + 2].raw}`,
          });
        }
        i += 2;
        continue;
      }
      const p = parseAbsFlags(tok.value);
      if (p) {
        cellRefs.push({
          sheet: currentSheet,
          isCrossSheet: false,
          isExternal: false,
          rawRef: tok.raw,
          ...p,
        });
      }
      continue;
    }

    if (tok.type === "NUMBER") {
      const baseNum = Number(tok.value);
      if (!Number.isNaN(baseNum)) {
        const isPercent = tokens[i + 1]?.type === "PERCENT";
        numericLiterals.push({
          raw: isPercent ? `${tok.raw}%` : tok.raw,
          value: isPercent ? baseNum / 100 : baseNum,
          isPercent,
        });
        if (isPercent) i++;
      }
    }
  }

  return {
    cellRefs,
    rangeRefs,
    externalLinks,
    numericLiterals,
    hasCrossSheetRef,
  };
}

export function normalizeFormulaR1C1(formula: string, row: number, col: number): string {
  const tokens = tokenizeFormula(formula);
  const parts: string[] = [];

  for (const tok of tokens) {
    if (tok.type === "EOF") break;
    if (tok.type === "CELL_REF") {
      const parsed = parseAbsFlags(tok.value);
      if (parsed) {
        const rPart = parsed.absRow ? `R${parsed.row}` : `R[${parsed.row - row}]`;
        const cPart = parsed.absCol ? `C${parsed.col}` : `C[${parsed.col - col}]`;
        parts.push(`${rPart}${cPart}`);
      } else {
        parts.push(tok.value);
      }
    } else if (tok.type === "SHEET_PREFIX") {
      parts.push(`${tok.value.toUpperCase()}!`);
    } else if (tok.type === "EXT_PREFIX") {
      parts.push(`EXT(${tok.value})!`);
    } else if (tok.type === "FUNC") {
      parts.push(tok.value.toUpperCase());
    } else if (tok.type === "STRING") {
      parts.push(tok.raw);
    } else {
      parts.push(tok.value);
    }
  }

  return parts.join("");
}

/* ===========================
 * Recursive-Descent Evaluator
 * =========================== */

type EvalValue = CellValue;

class ExcelErrorSignal extends Error {
  readonly code: ExcelErrorCode;
  constructor(code: ExcelErrorCode) {
    super(code);
    this.code = code;
  }
}

class ExternalUnresolvableSignal extends Error {
  constructor() {
    super("EXTERNAL_UNRESOLVABLE");
  }
}

interface RangeRefNode {
  kind: "range";
  sheetName: string;
  startRow: number;
  startCol: number;
  endRow: number;
  endCol: number;
}

type AstNode =
  | { kind: "number"; value: number }
  | { kind: "string"; value: string }
  | { kind: "boolean"; value: boolean }
  | { kind: "error"; code: ExcelErrorCode }
  | { kind: "external"; target: string }
  | { kind: "cell"; sheetName: string; row: number; col: number }
  | RangeRefNode
  | { kind: "unary"; op: "+" | "-"; operand: AstNode }
  | { kind: "percent"; operand: AstNode }
  | { kind: "binary"; op: string; left: AstNode; right: AstNode }
  | { kind: "call"; name: string; args: AstNode[] };

class FormulaParser {
  private pos = 0;

  constructor(
    private readonly tokens: FormulaToken[],
    private readonly currentSheet: string,
  ) {}

  private peek(offset = 0): FormulaToken {
    return this.tokens[this.pos + offset] ?? this.tokens[this.tokens.length - 1];
  }

  private consume(): FormulaToken {
    return this.tokens[this.pos++];
  }

  parse(): AstNode {
    const node = this.parseComparison();
    if (this.peek().type !== "EOF") {
      throw new ExcelErrorSignal("#VALUE!");
    }
    return node;
  }

  private parseComparison(): AstNode {
    let left = this.parseConcat();
    while (
      this.peek().type === "OP" &&
      ["=", "<>", "<", "<=", ">", ">="].includes(this.peek().value)
    ) {
      const op = this.consume().value;
      const right = this.parseConcat();
      left = { kind: "binary", op, left, right };
    }
    return left;
  }

  private parseConcat(): AstNode {
    let left = this.parseAddSub();
    while (this.peek().type === "OP" && this.peek().value === "&") {
      const op = this.consume().value;
      const right = this.parseAddSub();
      left = { kind: "binary", op, left, right };
    }
    return left;
  }

  private parseAddSub(): AstNode {
    let left = this.parseMulDiv();
    while (
      this.peek().type === "OP" &&
      (this.peek().value === "+" || this.peek().value === "-")
    ) {
      const op = this.consume().value;
      const right = this.parseMulDiv();
      left = { kind: "binary", op, left, right };
    }
    return left;
  }

  private parseMulDiv(): AstNode {
    let left = this.parsePower();
    while (
      this.peek().type === "OP" &&
      (this.peek().value === "*" || this.peek().value === "/")
    ) {
      const op = this.consume().value;
      const right = this.parsePower();
      left = { kind: "binary", op, left, right };
    }
    return left;
  }

  private parsePower(): AstNode {
    let left = this.parseUnary();
    while (this.peek().type === "OP" && this.peek().value === "^") {
      const op = this.consume().value;
      const right = this.parseUnary();
      left = { kind: "binary", op, left, right };
    }
    return left;
  }

  private parseUnary(): AstNode {
    if (
      this.peek().type === "OP" &&
      (this.peek().value === "+" || this.peek().value === "-")
    ) {
      const op = this.consume().value as "+" | "-";
      const operand = this.parseUnary();
      return { kind: "unary", op, operand };
    }
    return this.parsePostfix();
  }

  private parsePostfix(): AstNode {
    let node = this.parsePrimary();
    while (this.peek().type === "PERCENT") {
      this.consume();
      node = { kind: "percent", operand: node };
    }
    return node;
  }

  private parsePrimary(): AstNode {
    const tok = this.peek();

    if (tok.type === "NUMBER") {
      this.consume();
      return { kind: "number", value: Number(tok.value) };
    }

    if (tok.type === "STRING") {
      this.consume();
      return { kind: "string", value: tok.value };
    }

    if (tok.type === "BOOLEAN") {
      this.consume();
      return { kind: "boolean", value: tok.value === "TRUE" };
    }

    if (tok.type === "ERROR") {
      this.consume();
      return { kind: "error", code: tok.value as ExcelErrorCode };
    }

    if (tok.type === "LPAREN") {
      this.consume();
      const expr = this.parseComparison();
      if (this.peek().type !== "RPAREN") {
        throw new ExcelErrorSignal("#VALUE!");
      }
      this.consume();
      return expr;
    }

    if (tok.type === "FUNC") {
      this.consume();
      if (this.peek().type !== "LPAREN") {
        throw new ExcelErrorSignal("#NAME?");
      }
      this.consume(); // '('
      const args: AstNode[] = [];
      if (this.peek().type !== "RPAREN") {
        while (true) {
          args.push(this.parseComparison());
          if (this.peek().type === "COMMA") {
            this.consume();
          } else {
            break;
          }
        }
      }
      if (this.peek().type !== "RPAREN") {
        throw new ExcelErrorSignal("#VALUE!");
      }
      this.consume(); // ')'
      return { kind: "call", name: tok.value, args };
    }

    if (tok.type === "EXT_PREFIX") {
      this.consume();
      let target = tok.raw;
      if (this.peek().type === "CELL_REF") {
        target += this.consume().raw;
        if (this.peek().type === "COLON") {
          target += this.consume().raw;
          if (this.peek().type === "CELL_REF") {
            target += this.consume().raw;
          }
        }
      }
      return { kind: "external", target };
    }

    if (tok.type === "SHEET_PREFIX") {
      const sheetName = this.consume().value;
      if (this.peek().type !== "CELL_REF") {
        throw new ExcelErrorSignal("#REF!");
      }
      return this.parseCellOrRange(sheetName);
    }

    if (tok.type === "CELL_REF") {
      return this.parseCellOrRange(this.currentSheet);
    }

    if (tok.type === "IDENT") {
      this.consume();
      throw new ExcelErrorSignal("#NAME?");
    }

    throw new ExcelErrorSignal("#VALUE!");
  }

  private parseCellOrRange(sheetName: string): AstNode {
    const startTok = this.consume();
    const start = parseCellRef(startTok.value);
    if (!start) throw new ExcelErrorSignal("#REF!");

    if (this.peek().type === "COLON") {
      this.consume();
      if (this.peek().type === "SHEET_PREFIX") {
        this.consume(); // optional repeated sheet prefix
      }
      if (this.peek().type !== "CELL_REF") {
        throw new ExcelErrorSignal("#REF!");
      }
      const endTok = this.consume();
      const end = parseCellRef(endTok.value);
      if (!end) throw new ExcelErrorSignal("#REF!");
      return {
        kind: "range",
        sheetName,
        startRow: Math.min(start.row, end.row),
        startCol: Math.min(start.col, end.col),
        endRow: Math.max(start.row, end.row),
        endCol: Math.max(start.col, end.col),
      };
    }

    return { kind: "cell", sheetName, row: start.row, col: start.col };
  }
}

/* ===========================
 * Criteria & Rounding Helpers
 * =========================== */

function excelRound(num: number, digits: number): number {
  const factor = Math.pow(10, Math.trunc(digits));
  if (!Number.isFinite(factor) || factor === 0) return 0;
  const scaled = num * factor;
  const rounded = scaled >= 0 ? Math.floor(scaled + 0.5 + 1e-12) : -Math.floor(-scaled + 0.5 + 1e-12);
  return rounded / factor;
}

function matchesCriteria(value: EvalValue, criteria: EvalValue): boolean {
  if (criteria === null) return value === null || value === "";
  if (typeof criteria === "number") {
    return typeof value === "number" && Math.abs(value - criteria) <= 1e-9;
  }
  if (typeof criteria === "boolean") {
    return value === criteria;
  }

  const critStr = String(criteria);
  const opMatch = /^(<>|<=|>=|<|>|=)(.*)$/.exec(critStr);
  if (opMatch) {
    const op = opMatch[1];
    const rhsRaw = opMatch[2];
    const rhsNum = rhsRaw.trim() !== "" ? Number(rhsRaw) : Number.NaN;

    if (!Number.isNaN(rhsNum) && typeof value === "number") {
      switch (op) {
        case "=":
          return Math.abs(value - rhsNum) <= 1e-9;
        case "<>":
          return Math.abs(value - rhsNum) > 1e-9;
        case "<":
          return value < rhsNum;
        case "<=":
          return value <= rhsNum;
        case ">":
          return value > rhsNum;
        case ">=":
          return value >= rhsNum;
      }
    }

    const lhsStr = value === null ? "" : String(value).toLowerCase();
    const rhsStr = rhsRaw.toLowerCase();
    switch (op) {
      case "=":
        return lhsStr === rhsStr;
      case "<>":
        return lhsStr !== rhsStr;
      case "<":
        return lhsStr < rhsStr;
      case "<=":
        return lhsStr <= rhsStr;
      case ">":
        return lhsStr > rhsStr;
      case ">=":
        return lhsStr >= rhsStr;
    }
  }

  // Wildcard matching (* and ?)
  if (critStr.includes("*") || critStr.includes("?")) {
    if (value === null) return false;
    const escaped = critStr
      .replace(/[.+^${}()|[\]\\]/g, "\\$&")
      .replace(/\*/g, ".*")
      .replace(/\?/g, ".");
    return new RegExp(`^${escaped}$`, "i").test(String(value));
  }

  // Exact numeric or case-insensitive string equality
  const critNum = critStr.trim() !== "" ? Number(critStr) : Number.NaN;
  if (!Number.isNaN(critNum) && typeof value === "number") {
    return Math.abs(value - critNum) <= 1e-9;
  }
  if (value === null) return false;
  return String(value).toLowerCase() === critStr.toLowerCase();
}

function toNumber(v: EvalValue): number {
  if (isExcelError(v)) throw new ExcelErrorSignal(v);
  if (v === null || v === "") return 0;
  if (typeof v === "number") return v;
  if (typeof v === "boolean") return v ? 1 : 0;
  const n = Number(v.trim());
  if (!Number.isNaN(n)) return n;
  throw new ExcelErrorSignal("#VALUE!");
}

function toBoolean(v: EvalValue): boolean {
  if (isExcelError(v)) throw new ExcelErrorSignal(v);
  if (typeof v === "boolean") return v;
  if (typeof v === "number") return v !== 0;
  if (v === null) return false;
  const up = v.trim().toUpperCase();
  if (up === "TRUE") return true;
  if (up === "FALSE") return false;
  throw new ExcelErrorSignal("#VALUE!");
}

function compareValues(a: EvalValue, b: EvalValue): number {
  if (isExcelError(a)) throw new ExcelErrorSignal(a);
  if (isExcelError(b)) throw new ExcelErrorSignal(b);
  const normA = a === null ? 0 : a;
  const normB = b === null ? 0 : b;
  if (typeof normA === "number" && typeof normB === "number") {
    if (Math.abs(normA - normB) <= 1e-12) return 0;
    return normA < normB ? -1 : 1;
  }
  if (typeof normA === "string" && typeof normB === "string") {
    const la = normA.toLowerCase();
    const lb = normB.toLowerCase();
    return la === lb ? 0 : la < lb ? -1 : 1;
  }
  if (typeof normA === "boolean" && typeof normB === "boolean") {
    return normA === normB ? 0 : normA ? 1 : -1;
  }
  // Excel type ordering: number < string < boolean
  const rank = (x: number | string | boolean) =>
    typeof x === "number" ? 0 : typeof x === "string" ? 1 : 2;
  return rank(normA) < rank(normB) ? -1 : 1;
}

/* ===========================
 * Workbook Evaluator Engine
 * =========================== */

interface CellEvalResult {
  value: EvalValue;
  error?: ExcelErrorCode;
  isExternalUnresolved?: boolean;
}

export function evaluateWorkbook(wb: WorkbookModel): WorkbookModel {
  // Deep-clone sheets and cells so we never mutate the caller's input
  const sheets: SheetModel[] = wb.sheets.map((s) => {
    const clonedCells: Record<string, CellRecord> = {};
    for (const [addr, c] of Object.entries(s.cells)) {
      clonedCells[addr] = { ...c };
    }
    return {
      name: s.name,
      maxRow: s.maxRow,
      maxCol: s.maxCol,
      cells: clonedCells,
      hiddenRows: [...s.hiddenRows],
      hiddenCols: [...s.hiddenCols],
    };
  });

  const sheetByLower = new Map<string, SheetModel>();
  for (const s of sheets) {
    sheetByLower.set(s.name.toLowerCase(), s);
  }

  const memo = new Map<string, CellEvalResult>();
  const visiting = new Set<string>();

  const evalCell = (sheetName: string, row: number, col: number): CellEvalResult => {
    const sheet = sheetByLower.get(sheetName.toLowerCase());
    if (!sheet) {
      return { value: "#REF!", error: "#REF!" };
    }

    const addr = formatCellRef(row, col);
    const key = `${sheet.name.toLowerCase()}!${addr}`;
    const cached = memo.get(key);
    if (cached) return cached;

    if (visiting.has(key)) {
      return { value: "#CYCLE!", error: "#CYCLE!" };
    }

    const cell = sheet.cells[addr];
    if (!cell) {
      const emptyRes: CellEvalResult = { value: null };
      memo.set(key, emptyRes);
      return emptyRes;
    }

    if (!cell.formula) {
      if (cell.error) {
        const res: CellEvalResult = { value: cell.error, error: cell.error };
        memo.set(key, res);
        return res;
      }
      if (isExcelError(cell.cachedValue)) {
        const res: CellEvalResult = { value: cell.cachedValue, error: cell.cachedValue };
        memo.set(key, res);
        return res;
      }
      const res: CellEvalResult = { value: cell.cachedValue };
      memo.set(key, res);
      return res;
    }

    visiting.add(key);
    let outcome: CellEvalResult;
    try {
      const tokens = tokenizeFormula(cell.formula);
      const ast = new FormulaParser(tokens, sheet.name).parse();
      const val = evalNode(ast);
      if (isExcelError(val)) {
        outcome = { value: val, error: val };
      } else {
        outcome = { value: val };
      }
    } catch (err) {
      if (err instanceof ExternalUnresolvableSignal) {
        if (isExcelError(cell.cachedValue)) {
          outcome = {
            value: cell.cachedValue,
            error: cell.cachedValue,
            isExternalUnresolved: true,
          };
        } else {
          outcome = {
            value: cell.cachedValue ?? null,
            isExternalUnresolved: true,
          };
        }
      } else if (err instanceof ExcelErrorSignal) {
        outcome = { value: err.code, error: err.code };
      } else {
        outcome = { value: "#VALUE!", error: "#VALUE!" };
      }
    } finally {
      visiting.delete(key);
    }

    memo.set(key, outcome);
    return outcome;
  };

  const getRangeValues = (node: RangeRefNode): EvalValue[] => {
    const sheet = sheetByLower.get(node.sheetName.toLowerCase());
    if (!sheet) throw new ExcelErrorSignal("#REF!");
    const vals: EvalValue[] = [];
    for (let r = node.startRow; r <= node.endRow; r++) {
      for (let c = node.startCol; c <= node.endCol; c++) {
        const res = evalCell(sheet.name, r, c);
        vals.push(res.error ?? res.value);
      }
    }
    return vals;
  };

  const getRangeMatrix = (node: RangeRefNode): EvalValue[][] => {
    const sheet = sheetByLower.get(node.sheetName.toLowerCase());
    if (!sheet) throw new ExcelErrorSignal("#REF!");
    const rows: EvalValue[][] = [];
    for (let r = node.startRow; r <= node.endRow; r++) {
      const rowVals: EvalValue[] = [];
      for (let c = node.startCol; c <= node.endCol; c++) {
        const res = evalCell(sheet.name, r, c);
        rowVals.push(res.error ?? res.value);
      }
      rows.push(rowVals);
    }
    return rows;
  };

  const collectNumericArgs = (args: AstNode[]): number[] => {
    const nums: number[] = [];
    for (const arg of args) {
      if (arg.kind === "range") {
        for (const v of getRangeValues(arg)) {
          if (isExcelError(v)) throw new ExcelErrorSignal(v);
          if (typeof v === "number") nums.push(v);
        }
      } else {
        const v = evalNode(arg);
        if (isExcelError(v)) throw new ExcelErrorSignal(v);
        if (v === null) continue;
        if (typeof v === "number") {
          nums.push(v);
        } else if (typeof v === "boolean") {
          nums.push(v ? 1 : 0);
        } else {
          const parsed = Number(v.trim());
          if (!Number.isNaN(parsed)) nums.push(parsed);
          else throw new ExcelErrorSignal("#VALUE!");
        }
      }
    }
    return nums;
  };

  const evalNode = (node: AstNode): EvalValue => {
    switch (node.kind) {
      case "number":
        return node.value;
      case "string":
        return node.value;
      case "boolean":
        return node.value;
      case "error":
        throw new ExcelErrorSignal(node.code);
      case "external":
        throw new ExternalUnresolvableSignal();
      case "cell": {
        const res = evalCell(node.sheetName, node.row, node.col);
        if (res.error) throw new ExcelErrorSignal(res.error);
        return res.value;
      }
      case "range":
        // Single range evaluated outside aggregate -> #VALUE!
        throw new ExcelErrorSignal("#VALUE!");
      case "unary": {
        const n = toNumber(evalNode(node.operand));
        return node.op === "-" ? -n : n;
      }
      case "percent": {
        const n = toNumber(evalNode(node.operand));
        return n / 100;
      }
      case "binary": {
        const lv = evalNode(node.left);
        const rv = evalNode(node.right);
        if (isExcelError(lv)) throw new ExcelErrorSignal(lv);
        if (isExcelError(rv)) throw new ExcelErrorSignal(rv);

        switch (node.op) {
          case "+":
            return toNumber(lv) + toNumber(rv);
          case "-":
            return toNumber(lv) - toNumber(rv);
          case "*":
            return toNumber(lv) * toNumber(rv);
          case "/": {
            const denom = toNumber(rv);
            if (denom === 0) throw new ExcelErrorSignal("#DIV/0!");
            return toNumber(lv) / denom;
          }
          case "^": {
            const res = Math.pow(toNumber(lv), toNumber(rv));
            if (!Number.isFinite(res)) throw new ExcelErrorSignal("#NUM!");
            return res;
          }
          case "&":
            return `${lv ?? ""}${rv ?? ""}`;
          case "=":
            return compareValues(lv, rv) === 0;
          case "<>":
            return compareValues(lv, rv) !== 0;
          case "<":
            return compareValues(lv, rv) < 0;
          case "<=":
            return compareValues(lv, rv) <= 0;
          case ">":
            return compareValues(lv, rv) > 0;
          case ">=":
            return compareValues(lv, rv) >= 0;
          default:
            throw new ExcelErrorSignal("#VALUE!");
        }
      }
      case "call":
        return evalFunction(node.name, node.args);
    }
  };

  const evalFunction = (name: string, args: AstNode[]): EvalValue => {
    switch (name) {
      case "SUM": {
        const nums = collectNumericArgs(args);
        return nums.reduce((acc, x) => acc + x, 0);
      }
      case "AVERAGE": {
        const nums = collectNumericArgs(args);
        if (nums.length === 0) throw new ExcelErrorSignal("#DIV/0!");
        return nums.reduce((acc, x) => acc + x, 0) / nums.length;
      }
      case "MIN": {
        const nums = collectNumericArgs(args);
        if (nums.length === 0) return 0;
        return Math.min(...nums);
      }
      case "MAX": {
        const nums = collectNumericArgs(args);
        if (nums.length === 0) return 0;
        return Math.max(...nums);
      }
      case "PRODUCT": {
        const nums = collectNumericArgs(args);
        if (nums.length === 0) return 0;
        return nums.reduce((acc, x) => acc * x, 1);
      }
      case "COUNT": {
        let count = 0;
        for (const arg of args) {
          if (arg.kind === "range") {
            for (const v of getRangeValues(arg)) {
              if (typeof v === "number") count++;
            }
          } else {
            try {
              const v = evalNode(arg);
              if (typeof v === "number") count++;
            } catch {
              // COUNT ignores non-numeric / error args
            }
          }
        }
        return count;
      }
      case "COUNTA": {
        let count = 0;
        for (const arg of args) {
          if (arg.kind === "range") {
            for (const v of getRangeValues(arg)) {
              if (v !== null && v !== "") count++;
            }
          } else {
            try {
              const v = evalNode(arg);
              if (v !== null && v !== "") count++;
            } catch {
              count++;
            }
          }
        }
        return count;
      }
      case "ABS": {
        if (args.length < 1) throw new ExcelErrorSignal("#VALUE!");
        return Math.abs(toNumber(evalNode(args[0])));
      }
      case "ROUND": {
        if (args.length < 2) throw new ExcelErrorSignal("#VALUE!");
        const num = toNumber(evalNode(args[0]));
        const digits = toNumber(evalNode(args[1]));
        return excelRound(num, digits);
      }
      case "IF": {
        if (args.length < 2) throw new ExcelErrorSignal("#VALUE!");
        const cond = toBoolean(evalNode(args[0]));
        if (cond) {
          return evalNode(args[1]);
        }
        return args.length >= 3 ? evalNode(args[2]) : false;
      }
      case "IFERROR": {
        if (args.length < 2) throw new ExcelErrorSignal("#VALUE!");
        try {
          const val = evalNode(args[0]);
          if (isExcelError(val)) return evalNode(args[1]);
          return val;
        } catch (err) {
          if (err instanceof ExcelErrorSignal) {
            return evalNode(args[1]);
          }
          throw err;
        }
      }
      case "ISERROR": {
        if (args.length < 1) throw new ExcelErrorSignal("#VALUE!");
        try {
          const val = evalNode(args[0]);
          return isExcelError(val);
        } catch (err) {
          if (err instanceof ExcelErrorSignal) return true;
          throw err;
        }
      }
      case "AND": {
        const bools: boolean[] = [];
        for (const arg of args) {
          if (arg.kind === "range") {
            for (const v of getRangeValues(arg)) {
              if (isExcelError(v)) throw new ExcelErrorSignal(v);
              if (typeof v === "boolean") bools.push(v);
              else if (typeof v === "number") bools.push(v !== 0);
            }
          } else {
            bools.push(toBoolean(evalNode(arg)));
          }
        }
        if (bools.length === 0) throw new ExcelErrorSignal("#VALUE!");
        return bools.every(Boolean);
      }
      case "OR": {
        const bools: boolean[] = [];
        for (const arg of args) {
          if (arg.kind === "range") {
            for (const v of getRangeValues(arg)) {
              if (isExcelError(v)) throw new ExcelErrorSignal(v);
              if (typeof v === "boolean") bools.push(v);
              else if (typeof v === "number") bools.push(v !== 0);
            }
          } else {
            bools.push(toBoolean(evalNode(arg)));
          }
        }
        if (bools.length === 0) throw new ExcelErrorSignal("#VALUE!");
        return bools.some(Boolean);
      }
      case "NOT": {
        if (args.length < 1) throw new ExcelErrorSignal("#VALUE!");
        return !toBoolean(evalNode(args[0]));
      }
      case "SUMIF": {
        if (args.length < 2) throw new ExcelErrorSignal("#VALUE!");
        const critNode = args[0];
        if (critNode.kind !== "range") throw new ExcelErrorSignal("#VALUE!");
        const criteria = evalNode(args[1]);
        const sumNode = args.length >= 3 ? args[2] : critNode;
        if (sumNode.kind !== "range") throw new ExcelErrorSignal("#VALUE!");

        const critMatrix = getRangeMatrix(critNode);
        const sumMatrix = getRangeMatrix(sumNode);
        let total = 0;
        for (let r = 0; r < critMatrix.length; r++) {
          for (let c = 0; c < critMatrix[r].length; c++) {
            if (matchesCriteria(critMatrix[r][c], criteria)) {
              const sVal = sumMatrix[r]?.[c] ?? null;
              if (isExcelError(sVal)) throw new ExcelErrorSignal(sVal);
              if (typeof sVal === "number") total += sVal;
            }
          }
        }
        return total;
      }
      case "SUMIFS": {
        if (args.length < 3 || (args.length - 1) % 2 !== 0) {
          throw new ExcelErrorSignal("#VALUE!");
        }
        const sumNode = args[0];
        if (sumNode.kind !== "range") throw new ExcelErrorSignal("#VALUE!");
        const sumMatrix = getRangeMatrix(sumNode);

        const pairs: Array<{ matrix: EvalValue[][]; criteria: EvalValue }> = [];
        for (let i = 1; i < args.length; i += 2) {
          const rangeArg = args[i];
          if (rangeArg.kind !== "range") throw new ExcelErrorSignal("#VALUE!");
          const critMatrix = getRangeMatrix(rangeArg);
          if (
            critMatrix.length !== sumMatrix.length ||
            (critMatrix[0]?.length ?? 0) !== (sumMatrix[0]?.length ?? 0)
          ) {
            throw new ExcelErrorSignal("#VALUE!");
          }
          const criteria = evalNode(args[i + 1]);
          pairs.push({ matrix: critMatrix, criteria });
        }

        let total = 0;
        for (let r = 0; r < sumMatrix.length; r++) {
          for (let c = 0; c < sumMatrix[r].length; c++) {
            const allMatch = pairs.every((p) => matchesCriteria(p.matrix[r][c], p.criteria));
            if (allMatch) {
              const sVal = sumMatrix[r][c];
              if (isExcelError(sVal)) throw new ExcelErrorSignal(sVal);
              if (typeof sVal === "number") total += sVal;
            }
          }
        }
        return total;
      }
      default:
        throw new ExcelErrorSignal("#NAME?");
    }
  };

  let hasFormulas = false;
  let missingCachedValuesCount = 0;
  let staleCachedValuesCount = 0;

  for (const sheet of sheets) {
    for (const cell of Object.values(sheet.cells)) {
      const outcome = evalCell(sheet.name, cell.row, cell.col);
      cell.computedValue = outcome.value;
      if (outcome.error) {
        cell.error = outcome.error;
      } else {
        delete cell.error;
      }

      if (cell.formula) {
        hasFormulas = true;
        if (cell.cachedValue === null || cell.cachedValue === undefined) {
          missingCachedValuesCount++;
        } else if (
          !outcome.isExternalUnresolved &&
          !cell.error &&
          typeof cell.cachedValue === "number" &&
          typeof cell.computedValue === "number" &&
          Math.abs(cell.cachedValue - cell.computedValue) > 0.01
        ) {
          staleCachedValuesCount++;
        }
      }

      // Assign provenance (Aleph blue/black/green modeling convention)
      let provenance: CellProvenance;
      if (cell.error || isExcelError(cell.computedValue) || isExcelError(cell.cachedValue)) {
        provenance = "error";
      } else if (cell.formula) {
        const meta = analyzeFormula(cell.formula, sheet.name);
        provenance = meta.hasCrossSheetRef ? "formula_cross_tab" : "formula_same_tab";
      } else if (cell.cachedValue === null || cell.cachedValue === "") {
        provenance = "empty";
      } else if (typeof cell.cachedValue === "number" || typeof cell.cachedValue === "boolean") {
        provenance = "input";
      } else {
        provenance = "label";
      }

      cell.provenance = provenance;
    }
  }

  return {
    ...wb,
    sheets,
    hasFormulas,
    missingCachedValuesCount,
    staleCachedValuesCount,
  };
}
