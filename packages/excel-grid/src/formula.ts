/**
 * Formula engine — 遞迴下降 parser + tree-walking interpreter。
 *
 * 支援：
 *   - 數字常值 (123, 3.14, -5)
 *   - cell reference (A1, AB12)
 *   - range (A1:C3) — 僅在函式參數中有意義
 *   - 運算子 + - * / 與括號
 *   - 函式 SUM, AVERAGE/AVG, MIN, MAX, COUNT, ROUND, ABS, IF
 *     (IF 的 condition: 非 0 即為 true)
 *   - 循環參照偵測 (#CIRC!)
 *   - 除以 0 (#DIV/0!)
 *   - 語法錯誤 (#SYNTAX!)
 *   - 未知函式 (#NAME?)
 */

import type { GridData, ComputedMap } from "./types";
import { colLetterToIndex, coordToId } from "./utils";

interface EvalContext {
  data: GridData;
  computed: ComputedMap;
  /** 用來偵測循環參照，內容是 cell id */
  stack: Set<string>;
}

/** 對外 API：算出整張表所有公式的值。非公式 cell 不放入 map (節省空間)。 */
export function evaluateAll(data: GridData): ComputedMap {
  const ctx: EvalContext = {
    data,
    computed: new Map(),
    stack: new Set(),
  };

  for (const id in data) {
    const raw = data[id]?.raw;
    if (typeof raw === "string" && raw.startsWith("=") && !ctx.computed.has(id)) {
      try {
        evalCellInto(id, ctx);
      } catch {
        // 錯誤已由 evalCellInto 存入 ctx.computed，這裡吞掉讓其他 cell 繼續
      }
    }
  }

  return ctx.computed;
}

/** 對外 API：單一公式字串的評估 (主要給測試用)。 */
export function evaluateFormula(formula: string, data: GridData = {}): number | string {
  const ctx: EvalContext = { data, computed: new Map(), stack: new Set() };
  return evalExpression(stripEq(formula), ctx);
}

function stripEq(s: string) {
  return s.startsWith("=") ? s.slice(1) : s;
}

function evalCellInto(id: string, ctx: EvalContext): number {
  if (ctx.stack.has(id)) {
    const err = "#CIRC!";
    ctx.computed.set(id, { value: err, error: err });
    throw new Error(err);
  }

  const cached = ctx.computed.get(id);
  if (cached) {
    if (cached.error) throw new Error(cached.error);
    return typeof cached.value === "number" ? cached.value : 0;
  }

  ctx.stack.add(id);
  try {
    const raw = ctx.data[id]?.raw ?? "";
    const val = evalExpression(stripEq(raw), ctx);
    ctx.computed.set(id, { value: val });
    return typeof val === "number" ? val : 0;
  } catch (e: unknown) {
    const msg = e instanceof Error ? e.message : "#ERR!";
    ctx.computed.set(id, { value: msg, error: msg });
    throw e;
  } finally {
    ctx.stack.delete(id);
  }
}

/** 取得一個 cell 當前的「數值」(給公式參照用)。非數字文字視為 0。 */
function resolveCellNum(col: number, row: number, ctx: EvalContext): number {
  if (row < 0 || col < 0) return 0;
  const id = coordToId({ row, col });
  const cell = ctx.data[id];
  const raw = cell?.raw;
  if (raw === undefined || raw === null || raw === "") return 0;

  if (raw.startsWith("=")) {
    return evalCellInto(id, ctx);
  }

  const n = Number(raw);
  return Number.isFinite(n) ? n : 0;
}

/* ========================= Parser ========================= */

function evalExpression(input: string, ctx: EvalContext): number {
  const p = new Parser(input, ctx);
  const v = p.parseExpression();
  p.skipWs();
  if (!p.eof()) throw new Error("#SYNTAX!");
  return v;
}

class Parser {
  pos = 0;
  constructor(private s: string, private ctx: EvalContext) {}

  eof() {
    return this.pos >= this.s.length;
  }
  peek(offset = 0): string {
    return this.s[this.pos + offset] ?? "";
  }
  advance() {
    this.pos++;
  }
  skipWs() {
    while (!this.eof() && /\s/.test(this.peek())) this.advance();
  }

  parseExpression(): number {
    let left = this.parseTerm();
    while (true) {
      this.skipWs();
      const c = this.peek();
      if (c === "+") {
        this.advance();
        left += this.parseTerm();
      } else if (c === "-") {
        this.advance();
        left -= this.parseTerm();
      } else break;
    }
    return left;
  }

  parseTerm(): number {
    let left = this.parseFactor();
    while (true) {
      this.skipWs();
      const c = this.peek();
      if (c === "*") {
        this.advance();
        left *= this.parseFactor();
      } else if (c === "/") {
        this.advance();
        const r = this.parseFactor();
        if (r === 0) throw new Error("#DIV/0!");
        left /= r;
      } else break;
    }
    return left;
  }

  parseFactor(): number {
    this.skipWs();
    const c = this.peek();

    if (c === "(") {
      this.advance();
      const v = this.parseExpression();
      this.skipWs();
      if (this.peek() !== ")") throw new Error("#SYNTAX!");
      this.advance();
      return v;
    }

    if (c === "-") {
      this.advance();
      return -this.parseFactor();
    }
    if (c === "+") {
      this.advance();
      return this.parseFactor();
    }

    if (/[0-9.]/.test(c)) {
      return this.parseNumber();
    }

    if (/[A-Za-z_]/.test(c)) {
      return this.parseIdentifier();
    }

    throw new Error("#SYNTAX!");
  }

  parseNumber(): number {
    let s = "";
    let dot = false;
    while (!this.eof()) {
      const c = this.peek();
      if (c === ".") {
        if (dot) break;
        dot = true;
        s += c;
        this.advance();
      } else if (/[0-9]/.test(c)) {
        s += c;
        this.advance();
      } else break;
    }
    const n = parseFloat(s);
    if (!Number.isFinite(n)) throw new Error("#NUM!");
    return n;
  }

  /** 讀一個 identifier：可能是函式呼叫、或 cell reference，或 cell range。 */
  parseIdentifier(): number {
    let letters = "";
    while (!this.eof() && /[A-Za-z_]/.test(this.peek())) {
      letters += this.peek();
      this.advance();
    }

    // 函式呼叫？
    this.skipWs();
    if (this.peek() === "(") {
      return this.parseFunctionCall(letters.toUpperCase());
    }

    // Cell reference：letters 後必須接數字
    let digits = "";
    while (!this.eof() && /[0-9]/.test(this.peek())) {
      digits += this.peek();
      this.advance();
    }
    if (!digits) {
      // identifier 但不是函式也不是 cell ref — 可能是 TRUE / FALSE
      const up = letters.toUpperCase();
      if (up === "TRUE") return 1;
      if (up === "FALSE") return 0;
      throw new Error("#NAME?");
    }

    const col = colLetterToIndex(letters.toUpperCase());
    const row = parseInt(digits, 10) - 1;

    // 後面是 ':' 嗎？表示 range，但 range 在 parseFactor 層級不合法
    // 我們在 parseArgument 會預先偵測 range，這裡遇到 ':' 代表 range 用錯地方
    this.skipWs();
    if (this.peek() === ":") {
      throw new Error("#SYNTAX!");
    }

    return resolveCellNum(col, row, this.ctx);
  }

  parseFunctionCall(name: string): number {
    // 消耗 '('
    if (this.peek() !== "(") throw new Error("#SYNTAX!");
    this.advance();

    const flat: number[] = [];
    this.skipWs();
    if (this.peek() !== ")") {
      this.parseArgumentInto(flat);
      while (true) {
        this.skipWs();
        if (this.peek() === ",") {
          this.advance();
          this.parseArgumentInto(flat);
        } else break;
      }
    }

    this.skipWs();
    if (this.peek() !== ")") throw new Error("#SYNTAX!");
    this.advance();

    switch (name) {
      case "SUM":
        return flat.reduce((a, b) => a + b, 0);
      case "AVERAGE":
      case "AVG":
        return flat.length === 0 ? 0 : flat.reduce((a, b) => a + b, 0) / flat.length;
      case "MIN":
        return flat.length === 0 ? 0 : Math.min(...flat);
      case "MAX":
        return flat.length === 0 ? 0 : Math.max(...flat);
      case "COUNT":
        return flat.length;
      case "ROUND": {
        const n = flat[0] ?? 0;
        const d = Math.floor(flat[1] ?? 0);
        const p = Math.pow(10, d);
        return Math.round(n * p) / p;
      }
      case "ABS":
        return Math.abs(flat[0] ?? 0);
      case "IF":
        return flat[0] !== 0 ? flat[1] ?? 0 : flat[2] ?? 0;
      default:
        throw new Error("#NAME?");
    }
  }

  /** 參數可以是 range (A1:B3) 或一般 expression；把值 push 進 flat。 */
  parseArgumentInto(flat: number[]): void {
    this.skipWs();
    const savedPos = this.pos;

    // 嘗試 range 偵測：letters + digits + ':' + letters + digits
    if (/[A-Za-z]/.test(this.peek())) {
      let p = this.pos;
      let l1 = "";
      while (p < this.s.length && /[A-Za-z]/.test(this.s[p])) l1 += this.s[p++];
      let d1 = "";
      while (p < this.s.length && /[0-9]/.test(this.s[p])) d1 += this.s[p++];
      if (l1 && d1 && this.s[p] === ":") {
        p++;
        let l2 = "";
        while (p < this.s.length && /[A-Za-z]/.test(this.s[p])) l2 += this.s[p++];
        let d2 = "";
        while (p < this.s.length && /[0-9]/.test(this.s[p])) d2 += this.s[p++];
        if (l2 && d2) {
          this.pos = p;
          const c1 = colLetterToIndex(l1.toUpperCase());
          const r1 = parseInt(d1, 10) - 1;
          const c2 = colLetterToIndex(l2.toUpperCase());
          const r2 = parseInt(d2, 10) - 1;
          const [cA, cB] = [Math.min(c1, c2), Math.max(c1, c2)];
          const [rA, rB] = [Math.min(r1, r2), Math.max(r1, r2)];
          for (let r = rA; r <= rB; r++) {
            for (let c = cA; c <= cB; c++) {
              flat.push(resolveCellNum(c, r, this.ctx));
            }
          }
          return;
        }
      }
      // 不是 range，rewind
      this.pos = savedPos;
    }

    // 一般 expression
    flat.push(this.parseExpression());
  }
}
