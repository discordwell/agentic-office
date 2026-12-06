// The formula tokenizer, written from ECMA-376 Part 1, 18.17 (the formula grammar) for formulas as files store them:
// A1 references with `$`, sheet, 3-D and external-book prefixes, defined names, structured references, function
// names with their `_xlfn.` prefixes, array constants and every operator. Tokens cover the text exactly, so a
// formula prints back byte for byte and translate.ts changes only the references it moves.
import { columnNumber, MAX_COL, MAX_ROW } from "../reader/a1.ts";

export interface Prefix {
  /** An external book's index or name, from `[1]`. */
  readonly book: string | null;
  readonly sheet: string | null;
  /** A 3-D reference's last sheet. */
  readonly sheetTo: string | null;
  /** The prefix as written, `!` included. */
  readonly text: string;
}

export type RefKind = "cell" | "area" | "cols" | "rows" | "error";
/** An A1 reference. Rows and columns count from 1; a column range spans every row, a row range every column. */
export interface RefToken {
  readonly prefix: Prefix | null;
  readonly kind: RefKind;
  readonly r1: number;
  readonly c1: number;
  readonly r2: number;
  readonly c2: number;
  /** `$` on the first row, first column, second row and second column. */
  readonly abs: readonly [boolean, boolean, boolean, boolean];
}

export type Token =
  | {
      readonly kind: "number" | "string" | "bool" | "error" | "op" | "space";
      readonly text: string;
    }
  | {
      readonly kind: "open" | "close" | "aopen" | "aclose" | "comma" | "semi";
      readonly text: string;
    }
  | { readonly kind: "ref"; readonly text: string; readonly ref: RefToken }
  | {
      readonly kind: "name";
      readonly text: string;
      readonly prefix: Prefix | null;
      readonly name: string;
    }
  | {
      readonly kind: "table";
      readonly text: string;
      readonly prefix: Prefix | null;
      readonly table: string | null;
      /** The bracketed specifier as written, outer brackets included. */
      readonly spec: string;
    }
  /** A function's name; its "(" is the next token. */
  | { readonly kind: "func"; readonly text: string; readonly name: string };

export class FormulaError extends Error {}

const ERROR =
  /#(?:NULL!|DIV\/0!|VALUE!|REF!|NAME\?|NUM!|N\/A|GETTING_DATA|SPILL!|CALC!|FIELD!|BLOCKED!|UNKNOWN!|CONNECT!|BUSY!|PYTHON!)/iy;
const NUMBER = /(?:\d+(?:\.\d*)?|\.\d+)(?:[eE][+-]?\d+)?/y;
const AREA = /(\$?)([A-Za-z]{1,3})(\$?)(\d{1,7}):(\$?)([A-Za-z]{1,3})(\$?)(\d{1,7})/y;
const CELL = /(\$?)([A-Za-z]{1,3})(\$?)(\d{1,7})/y;
const COLS = /(\$?)([A-Za-z]{1,3}):(\$?)([A-Za-z]{1,3})/y;
const ROWS = /(\$?)(\d{1,7}):(\$?)(\d{1,7})/y;
const IDENT = /[\p{L}_\\][\p{L}\p{N}_.?\\]*/uy;
// An unquoted sheet name is any run of characters that need no quotes, so not only letters: unicodeSheetName.xlsx in
// POI names Sheet・1!$A$1:$A$9, with a katakana middle dot.
const SHEET_CHAR = String.raw`[^\s!"#$%&'()*+,\-/:;<=>?@[\]^{|}~]`;
const SHEET_3D = new RegExp(`(${SHEET_CHAR}+):(${SHEET_CHAR}+)!`, "uy");
const SHEET = new RegExp(`(${SHEET_CHAR}+)!`, "uy");
const BOOK = /\[([^\]]+)\]/y;
const IDENT_CHAR = /[\p{L}\p{N}_.?\\([!]/u;

function match(re: RegExp, s: string, pos: number): RegExpExecArray | null {
  re.lastIndex = pos;
  return re.exec(s);
}

const boundary = (s: string, end: number): boolean =>
  end >= s.length || !IDENT_CHAR.test(s[end] ?? "");

function quotedEnd(s: string, pos: number): number {
  let i = pos + 1;
  while (i < s.length) {
    if (s[i] === "'") {
      if (s[i + 1] === "'") i += 2;
      else return i;
    } else i++;
  }
  throw new FormulaError(`unclosed quote at ${pos}`);
}

function splitSheets(inner: string): {
  book: string | null;
  sheet: string;
  sheetTo: string | null;
} {
  const book = /^\[([^\]]+)\]/.exec(inner);
  const rest = book === null ? inner : inner.slice(book[0].length);
  const [a = "", b] = rest.split(":");
  return { book: book?.[1] ?? null, sheet: a, sheetTo: b ?? null };
}

/** A sheet, 3-D or book prefix at pos, or null. */
function prefixAt(s: string, pos: number): Prefix | null {
  if (s[pos] === "'") {
    const end = quotedEnd(s, pos);
    if (s[end + 1] !== "!") return null;
    const parts = splitSheets(s.slice(pos + 1, end).replaceAll("''", "'"));
    return { ...parts, text: s.slice(pos, end + 2) };
  }
  let book: string | null = null;
  let at = pos;
  const b = match(BOOK, s, pos);
  if (b !== null && s[pos] === "[" && /^\d+$|[.]/.test(b[1] ?? "")) {
    book = b[1] ?? null;
    at = pos + b[0].length;
    if (s[at] === "!") return { book, sheet: null, sheetTo: null, text: s.slice(pos, at + 1) };
    if (s[at] === "'") {
      const inner = prefixAt(s, at);
      return inner === null ? null : { ...inner, book, text: s.slice(pos, at) + inner.text };
    }
  }
  const d3 = match(SHEET_3D, s, at);
  if (d3 !== null)
    return {
      book,
      sheet: d3[1] ?? "",
      sheetTo: d3[2] ?? "",
      text: s.slice(pos, at + d3[0].length),
    };
  const one = match(SHEET, s, at);
  if (one !== null)
    return { book, sheet: one[1] ?? "", sheetTo: null, text: s.slice(pos, at + one[0].length) };
  return null;
}

const rowOk = (r: number): boolean => r >= 1 && r <= MAX_ROW;

/** An A1 reference at pos, after any prefix. */
function refAt(
  s: string,
  pos: number,
  prefix: Prefix | null,
): { ref: RefToken; end: number } | null {
  const err = match(/#REF!/iy, s, pos);
  if (err !== null && prefix !== null)
    return {
      ref: { prefix, kind: "error", r1: 0, c1: 0, r2: 0, c2: 0, abs: [false, false, false, false] },
      end: pos + err[0].length,
    };
  const area = match(AREA, s, pos);
  if (area !== null && boundary(s, pos + area[0].length)) {
    const [c1, c2] = [columnNumber(area[2] ?? ""), columnNumber(area[6] ?? "")];
    const [r1, r2] = [Number(area[4]), Number(area[8])];
    if (c1 > 0 && c2 > 0 && rowOk(r1) && rowOk(r2))
      return {
        ref: {
          prefix,
          kind: "area",
          r1,
          c1,
          r2,
          c2,
          abs: [area[3] === "$", area[1] === "$", area[7] === "$", area[5] === "$"],
        },
        end: pos + area[0].length,
      };
  }
  const cell = match(CELL, s, pos);
  if (cell !== null && boundary(s, pos + cell[0].length)) {
    const c = columnNumber(cell[2] ?? "");
    const r = Number(cell[4]);
    if (c > 0 && rowOk(r))
      return {
        ref: {
          prefix,
          kind: "cell",
          r1: r,
          c1: c,
          r2: r,
          c2: c,
          abs: [cell[3] === "$", cell[1] === "$", cell[3] === "$", cell[1] === "$"],
        },
        end: pos + cell[0].length,
      };
  }
  const cols = match(COLS, s, pos);
  if (cols !== null && boundary(s, pos + cols[0].length)) {
    const [c1, c2] = [columnNumber(cols[2] ?? ""), columnNumber(cols[4] ?? "")];
    if (c1 > 0 && c2 > 0)
      return {
        ref: {
          prefix,
          kind: "cols",
          r1: 1,
          c1,
          r2: MAX_ROW,
          c2,
          abs: [true, cols[1] === "$", true, cols[3] === "$"],
        },
        end: pos + cols[0].length,
      };
  }
  const rows = match(ROWS, s, pos);
  if (rows !== null && boundary(s, pos + rows[0].length)) {
    const [r1, r2] = [Number(rows[2]), Number(rows[4])];
    if (rowOk(r1) && rowOk(r2))
      return {
        ref: {
          prefix,
          kind: "rows",
          r1,
          c1: 1,
          r2,
          c2: MAX_COL,
          abs: [rows[1] === "$", true, rows[3] === "$", true],
        },
        end: pos + rows[0].length,
      };
  }
  return null;
}

/** The end of a bracketed structured-reference specifier that starts at pos, nested brackets and `'` escapes kept. */
function bracketEnd(s: string, pos: number): number {
  let depth = 0;
  for (let i = pos; i < s.length; i++) {
    const ch = s[i];
    if (ch === "'") i++;
    else if (ch === "[") depth++;
    else if (ch === "]" && --depth === 0) return i + 1;
  }
  throw new FormulaError(`unclosed [ at ${pos}`);
}

const OPERAND_END = new Set([
  "ref",
  "name",
  "table",
  "close",
  "number",
  "string",
  "bool",
  "error",
  "aclose",
]);

function operandAt(s: string, pos: number, out: Token[]): number {
  const prefix = prefixAt(s, pos);
  const at = prefix === null ? pos : pos + prefix.text.length;
  const ref = refAt(s, at, prefix);
  if (ref !== null) {
    out.push({ kind: "ref", text: s.slice(pos, ref.end), ref: ref.ref });
    return ref.end;
  }
  if (s[at] === "[" && (prefix === null || prefix.sheet === null)) {
    const end = bracketEnd(s, at);
    out.push({
      kind: "table",
      text: s.slice(pos, end),
      prefix,
      table: null,
      spec: s.slice(at, end),
    });
    return end;
  }
  const id = match(IDENT, s, at);
  if (id === null) throw new FormulaError(`unexpected "${s[at] ?? ""}" at ${at}`);
  const end = at + id[0].length;
  const word = id[0];
  // An add-in function may carry its book: [1]!LUCANET("Ist") in POI's 56502.xlsx.
  if (s[end] === "(" && (prefix === null || prefix.sheet === null))
    out.push({ kind: "func", text: s.slice(pos, end), name: word });
  else if (s[end] === "[") {
    const close = bracketEnd(s, end);
    out.push({
      kind: "table",
      text: s.slice(pos, close),
      prefix,
      table: word,
      spec: s.slice(end, close),
    });
    return close;
  } else if (prefix === null && /^(TRUE|FALSE)$/i.test(word))
    out.push({ kind: "bool", text: word });
  else out.push({ kind: "name", text: s.slice(pos, end), prefix, name: word });
  return end;
}

/** The tokens of a formula as stored (no leading "="). Throws FormulaError on text the grammar does not allow. */
export function tokenize(s: string): Token[] {
  const out: Token[] = [];
  let pos = 0;
  while (pos < s.length) {
    const ch = s[pos] ?? "";
    const last = out.at(-1);
    const prev = last?.kind === "space" ? out.at(-2) : last;
    if (/\s/.test(ch)) {
      const end = match(/\s+/y, s, pos)?.[0].length ?? 1;
      out.push({ kind: "space", text: s.slice(pos, pos + end) });
      pos += end;
    } else if (ch === '"') {
      let i = pos + 1;
      while (i < s.length && !(s[i] === '"' && s[i + 1] !== '"')) i += s[i] === '"' ? 2 : 1;
      if (i >= s.length) throw new FormulaError(`unclosed string at ${pos}`);
      out.push({ kind: "string", text: s.slice(pos, i + 1) });
      pos = i + 1;
    } else if (ch === "#" && match(ERROR, s, pos) !== null) {
      const e = match(ERROR, s, pos)?.[0] ?? "";
      out.push({ kind: "error", text: e });
      pos += e.length;
    } else if (ch === "#" && prev !== undefined && OPERAND_END.has(prev.kind)) {
      out.push({ kind: "op", text: "#" });
      pos++;
    } else if (/[\d.]/.test(ch) && match(ROWS, s, pos) === null && match(NUMBER, s, pos) !== null) {
      const n = match(NUMBER, s, pos)?.[0] ?? "";
      out.push({ kind: "number", text: n });
      pos += n.length;
    } else {
      const two = s.slice(pos, pos + 2);
      if (two === "<>" || two === "<=" || two === ">=") {
        out.push({ kind: "op", text: two });
        pos += 2;
      } else if ("+-*/^&=<>%:@".includes(ch)) {
        out.push({ kind: "op", text: ch });
        pos++;
      } else if ("(){},;".includes(ch)) {
        const kind = (
          {
            "(": "open",
            ")": "close",
            "{": "aopen",
            "}": "aclose",
            ",": "comma",
            ";": "semi",
          } as const
        )[ch as "("];
        out.push({ kind, text: ch });
        pos++;
      } else pos = operandAt(s, pos, out);
    }
  }
  return out;
}
