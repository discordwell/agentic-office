// The formula parser over tokens.ts, a precedence climber with Excel's operator order (ECMA-376 Part 1): the
// reference operators `:`, space and `,` first, then negation, percent, exponent, multiply and divide, add and
// subtract, concatenation, comparison. A space is the intersection operator only between two operands; elsewhere it
// is white space.
import { FormulaError, tokenize, type Token } from "./tokens.ts";

export type Node =
  | { readonly k: "leaf"; readonly t: Token }
  | { readonly k: "array"; readonly rows: readonly (readonly Node[])[] }
  | { readonly k: "call"; readonly name: string; readonly args: readonly (Node | null)[] }
  | { readonly k: "unary"; readonly op: string; readonly arg: Node }
  | { readonly k: "postfix"; readonly op: string; readonly arg: Node }
  | { readonly k: "binary"; readonly op: string; readonly l: Node; readonly r: Node }
  | { readonly k: "union"; readonly items: readonly Node[] };

const INFIX: ReadonlyMap<string, number> = new Map([
  ["=", 10],
  ["<>", 10],
  ["<", 10],
  ["<=", 10],
  [">", 10],
  [">=", 10],
  ["&", 20],
  ["+", 30],
  ["-", 30],
  ["*", 40],
  ["/", 40],
  ["^", 50],
  [" ", 85],
  [":", 90],
]);
const UNARY = 60;
const PERCENT = 70;
const UNION = 75;
const REF_OP = 95;

const ENDS = new Set(["ref", "name", "table", "close"]);
const STARTS = new Set(["ref", "name", "table", "func", "open"]);
const LEAVES = new Set(["number", "string", "bool", "error", "ref", "name", "table"]);

/** Spaces dropped, except a space between two operands, which becomes the intersection operator. */
function significant(tokens: readonly Token[]): Token[] {
  const out: Token[] = [];
  tokens.forEach((t, i) => {
    if (t.kind !== "space") {
      out.push(t);
      return;
    }
    const prev = out.at(-1);
    const next = tokens.slice(i + 1).find((x) => x.kind !== "space");
    if (prev !== undefined && next !== undefined && ENDS.has(prev.kind) && STARTS.has(next.kind))
      out.push({ kind: "op", text: " " });
  });
  return out;
}

class Parser {
  private pos = 0;
  private readonly ts: readonly Token[];
  constructor(ts: readonly Token[]) {
    this.ts = ts;
  }

  private peek(): Token | undefined {
    return this.ts[this.pos];
  }
  private take(): Token {
    const t = this.ts[this.pos++];
    if (t === undefined) throw new FormulaError("the formula ends too early");
    return t;
  }
  private expect(kind: Token["kind"]): void {
    const t = this.take();
    if (t.kind !== kind) throw new FormulaError(`expected ${kind}, found "${t.text}"`);
  }

  done(): boolean {
    return this.pos >= this.ts.length;
  }

  expr(min: number, unions: boolean): Node {
    let left = this.prefix();
    for (;;) {
      const t = this.peek();
      if (t === undefined) return left;
      if (t.kind === "op" && (t.text === "%" || t.text === "#")) {
        const bp = t.text === "%" ? PERCENT : REF_OP;
        if (bp < min) return left;
        this.pos++;
        left = { k: "postfix", op: t.text, arg: left };
        continue;
      }
      if (t.kind === "comma" && unions && UNION >= min) {
        this.pos++;
        const right = this.expr(UNION + 1, unions);
        left = { k: "union", items: [...(left.k === "union" ? left.items : [left]), right] };
        continue;
      }
      const bp = t.kind === "op" ? INFIX.get(t.text) : undefined;
      if (bp === undefined || bp < min) return left;
      this.pos++;
      left = { k: "binary", op: t.text, l: left, r: this.expr(bp + 1, unions) };
    }
  }

  private prefix(): Node {
    const t = this.take();
    if (LEAVES.has(t.kind)) return { k: "leaf", t };
    if (t.kind === "func") return this.call(t.name);
    if (t.kind === "open") {
      const inner = this.expr(0, true);
      this.expect("close");
      return inner;
    }
    if (t.kind === "aopen") return this.array();
    if (t.kind === "op" && (t.text === "-" || t.text === "+"))
      return { k: "unary", op: t.text, arg: this.expr(UNARY, false) };
    if (t.kind === "op" && t.text === "@")
      return { k: "unary", op: "@", arg: this.expr(REF_OP, false) };
    throw new FormulaError(`unexpected "${t.text}"`);
  }

  private call(name: string): Node {
    this.expect("open");
    const args: (Node | null)[] = [];
    if (this.peek()?.kind === "close") {
      this.pos++;
      return { k: "call", name, args };
    }
    for (;;) {
      const t = this.peek();
      args.push(t?.kind === "comma" || t?.kind === "close" ? null : this.expr(0, false));
      const sep = this.take();
      if (sep.kind === "close") return { k: "call", name, args };
      if (sep.kind !== "comma")
        throw new FormulaError(`expected , or ) in ${name}, found "${sep.text}"`);
    }
  }

  private array(): Node {
    const rows: Node[][] = [[]];
    for (;;) {
      const t = this.take();
      if (t.kind === "aclose") return { k: "array", rows };
      if (t.kind === "comma") continue;
      if (t.kind === "semi") {
        rows.push([]);
        continue;
      }
      let sign = "";
      let item = t;
      if (t.kind === "op" && (t.text === "-" || t.text === "+")) {
        sign = t.text;
        item = this.take();
      }
      if (!["number", "string", "bool", "error"].includes(item.kind))
        throw new FormulaError(`an array constant holds "${item.text}"`);
      const leaf: Node = { k: "leaf", t: item };
      rows.at(-1)?.push(sign === "" ? leaf : { k: "unary", op: sign, arg: leaf });
    }
  }
}

export interface Parsed {
  readonly tokens: readonly Token[];
  readonly tree: Node;
}

/** Tokens and tree of a formula as stored, with or without its "=". Throws FormulaError when it does not parse. */
export function parse(formula: string): Parsed {
  const tokens = tokenize(formula.startsWith("=") ? formula.slice(1) : formula);
  const ts = significant(tokens);
  if (ts.length === 0) throw new FormulaError("the formula is empty");
  const p = new Parser(ts);
  // A defined name may be a union with no parentheses: Print_Area often is.
  const tree = p.expr(0, true);
  if (!p.done()) throw new FormulaError("text after the end of the formula");
  return { tokens, tree };
}
