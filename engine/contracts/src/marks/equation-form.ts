// An equation's linear form read back into its structure, so a line can write a new equation: the grammar is the one
// core/wml/math.ts prints, and the equation made from a parse reads back as the same form. Brackets just after
// _ ^ / √ ▒ ┬ ┴ or before / group a part and are not drawn; any other matched ( ) [ ] { } ⟨ ⟩ ⌈ ⌉ ⌊ ⌋ are drawn.
// A script's part, a script's base and a function's name or argument are bare when they are a name or a number.

export type MathSeq = readonly MathNode[];
export type MathNode =
  | { readonly k: "text"; readonly text: string }
  | { readonly k: "frac"; readonly bar: boolean; readonly num: MathSeq; readonly den: MathSeq }
  | {
      readonly k: "script";
      readonly e: MathSeq;
      readonly sub: MathSeq | null;
      readonly sup: MathSeq | null;
    }
  | { readonly k: "pre"; readonly sub: MathSeq; readonly sup: MathSeq; readonly e: MathSeq }
  | { readonly k: "root"; readonly deg: MathSeq | null; readonly e: MathSeq }
  | { readonly k: "brackets"; readonly open: string; readonly close: string; readonly e: MathSeq }
  | {
      readonly k: "nary";
      readonly chr: string;
      readonly sub: MathSeq | null;
      readonly sup: MathSeq | null;
      readonly e: MathSeq;
    }
  | { readonly k: "func"; readonly name: string; readonly e: MathSeq }
  | { readonly k: "accent"; readonly chr: string; readonly e: MathSeq }
  | { readonly k: "bar" | "box"; readonly e: MathSeq }
  | { readonly k: "group"; readonly chr: string; readonly e: MathSeq }
  | { readonly k: "limit"; readonly low: boolean; readonly e: MathSeq; readonly lim: MathSeq }
  | { readonly k: "matrix"; readonly rows: readonly (readonly MathSeq[])[] }
  | { readonly k: "array"; readonly rows: readonly MathSeq[] };

export type EquationParse =
  | { readonly ok: true; readonly seq: MathSeq }
  | { readonly ok: false; readonly why: string };

/** The forms a line writes, as a refusal and the guide name them. */
export const EQUATION_FORMS =
  "(a)/(b), x_i, x^2, x_(i+1), √(x), √(3&x), (x+y), ∑_(i=1)^(n)▒(x_i), sin x, ■(a&b@c&d)";

const OPEN = "([{⟨⌈⌊";
const CLOSE = ")]}⟩⌉⌋";
const NARY = new Set([..."∑∏∐∫∬∭∮∯∰∱∲∳⋀⋁⋂⋃"]);
const GROUPS = new Set([..."⏟⏞⏜⏝⎴⎵"]);
/** The names Word sets upright as functions; any other name before a space is words. */
const FUNCTIONS = new Set(
  "sin cos tan cot sec csc sinh cosh tanh coth sech csch arcsin arccos arctan arccot arcsec arccsc log ln lg exp det gcd lim".split(
    " ",
  ),
);
/** As the reader: a longer form is not shown. */
const MOST = 1000;
const UNREADABLE = /[⟦⟧\p{Cc}]/u;

const LETTER = /^\p{L}$/u;
const DIGIT = /^\p{N}$/u;
const JOINS = /^[\p{L}\p{M}\p{N}]$/u;
const PRIMES = new Set([..."′″‴"]);

/** The end of the name or number that starts at `i`, or `i` where none does. */
function operandEnd(cs: readonly string[], i: number, to: number): number {
  const at = (k: number): string => (k < to ? (cs[k] ?? "") : "");
  let j = i;
  if (DIGIT.test(at(j))) {
    while (DIGIT.test(at(j))) j++;
    while (at(j) === "." && DIGIT.test(at(j + 1))) {
      j++;
      while (DIGIT.test(at(j))) j++;
    }
  } else if (LETTER.test(at(j))) {
    j++;
    while (JOINS.test(at(j))) j++;
  } else return i;
  while (PRIMES.has(at(j))) j++;
  return j;
}

/** True when the text is one name or one number: a script's part shows it without brackets. */
export function isOperand(text: string): boolean {
  const cs = Array.from(text);
  return cs.length > 0 && operandEnd(cs, 0, cs.length) === cs.length;
}

class Unparsed extends Error {}

const fail = (why: string): never => {
  throw new Unparsed(why);
};

class Parser {
  private readonly cs: readonly string[];
  /** By an opening bracket's index: its matching closing bracket's. */
  private readonly match = new Map<number, number>();

  constructor(cs: readonly string[]) {
    this.cs = cs;
    const open: number[] = [];
    cs.forEach((c, i) => {
      if (OPEN.includes(c)) open.push(i);
      const k = CLOSE.indexOf(c);
      const top = open.at(-1);
      if (k < 0 || top === undefined || OPEN.indexOf(this.cs[top] ?? "") !== k) return;
      this.match.set(top, i);
      open.pop();
    });
  }

  /** The closing index of a "(" at `i` that closes before `to`, or -1. */
  private paren(i: number, to: number): number {
    const close = this.cs[i] === "(" ? (this.match.get(i) ?? -1) : -1;
    return close < to ? close : -1;
  }

  /** The indexes of `sep` in from..to outside every matched bracket. */
  private split(from: number, to: number, sep: string): [number, number][] {
    const out: [number, number][] = [];
    let start = from;
    for (let i = from; i < to; i++) {
      const close = this.match.get(i);
      if (close !== undefined && close < to) i = close;
      else if (this.cs[i] === sep) {
        out.push([start, i]);
        start = i + 1;
      }
    }
    out.push([start, to]);
    return out;
  }

  /** A part in brackets that must hold something. */
  private part(from: number, to: number, what: string): MathSeq {
    const seq = this.seq(from, to);
    return seq.length === 0 ? fail(`${what} is empty`) : seq;
  }

  /** A script's part after _ or ^ at `i`: a name or number, or brackets holding more. */
  private scriptPart(i: number, to: number): { seq: MathSeq; next: number } {
    const close = this.paren(i, to);
    if (close >= 0) {
      const inner = this.cs.slice(i + 1, close).join("");
      if (isOperand(inner))
        fail(
          `${this.cs[i - 1] ?? ""}(${inner}) reads back as ${this.cs[i - 1] ?? ""}${inner}: a script's part takes brackets only when it is more than a name or a number`,
        );
      return { seq: this.part(i + 1, close, "a script's part"), next: close + 1 };
    }
    const end = operandEnd(this.cs, i, to);
    if (end === i) fail("a script's part is empty");
    return { seq: [{ k: "text", text: this.cs.slice(i, end).join("") }], next: end };
  }

  seq(from: number, to: number): MathSeq {
    const nodes: MathNode[] = [];
    let text = "";
    const push = (node: MathNode): void => {
      if (text !== "") nodes.push({ k: "text", text });
      text = "";
      nodes.push(node);
    };
    /** What a script or a limit stands on: the name or number ending the words, else the structure before it. */
    const base = (): MathSeq | null => {
      if (text !== "") {
        const cs = Array.from(text);
        const at = cs.findIndex((_, k) => operandEnd(cs, k, cs.length) === cs.length);
        if (at < 0) return null;
        text = cs.slice(0, at).join("");
        if (text !== "") nodes.push({ k: "text", text });
        text = "";
        return [{ k: "text", text: cs.slice(at).join("") }];
      }
      const last = nodes.at(-1);
      return last === undefined || last.k === "text" ? null : [nodes.pop() as MathNode];
    };
    let i = from;
    while (i < to) {
      const c = this.cs[i] ?? "";
      const made = this.structure(i, to, c, base);
      if (made !== null) {
        push(made.node);
        i = made.next;
        continue;
      }
      if (c === " " && this.opensFunction(text, i + 1, to)) {
        const name = /\p{L}+$/u.exec(text)?.[0] ?? "";
        text = text.slice(0, text.length - name.length);
        const arg = this.argument(i + 1, to);
        push({ k: "func", name, e: arg.seq });
        i = arg.next;
        continue;
      }
      text += c;
      i++;
    }
    if (text !== "") nodes.push({ k: "text", text });
    return nodes;
  }

  /** True when the words end in a function's name, a whole word, and a name, a number or a bracket follows. */
  private opensFunction(text: string, i: number, to: number): boolean {
    const name = /(?:^|[^\p{L}])(\p{L}+)$/u.exec(text)?.[1];
    if (name === undefined || !FUNCTIONS.has(name)) return false;
    return operandEnd(this.cs, i, to) > i || (OPEN.includes(this.cs[i] ?? "") && this.match.has(i));
  }

  /** A function's argument: a name or a number, or a bracket drawn. */
  private argument(i: number, to: number): { seq: MathSeq; next: number } {
    const close = this.match.get(i);
    if (close !== undefined && close < to) {
      const node = this.brackets(i, close);
      return { seq: [node], next: close + 1 };
    }
    const end = operandEnd(this.cs, i, to);
    return { seq: [{ k: "text", text: this.cs.slice(i, end).join("") }], next: end };
  }

  private brackets(i: number, close: number): MathNode {
    return {
      k: "brackets",
      open: this.cs[i] ?? "(",
      close: this.cs[close] ?? ")",
      e: this.seq(i + 1, close),
    };
  }

  /** The structure that starts at `i`, or null where `c` is words there. */
  private structure(
    i: number,
    to: number,
    c: string,
    base: () => MathSeq | null,
  ): { node: MathNode; next: number } | null {
    const close = this.paren(i + 1, to);
    if (c === "√" && close >= 0) {
      const parts = this.split(i + 2, close, "&");
      const [deg, e] = parts;
      if (deg === undefined || parts.length > 2) return fail("√( ) holds one & at most");
      const root =
        e === undefined
          ? { deg: null, e: this.part(deg[0], deg[1], "a root") }
          : {
              deg: this.part(deg[0], deg[1], "a root's degree"),
              e: this.part(e[0], e[1], "a root"),
            };
      return { node: { k: "root", ...root }, next: close + 1 };
    }
    if (NARY.has(c)) return this.nary(i, to, c);
    if (close >= 0 && (c === "¯" || c === "□" || GROUPS.has(c))) {
      const e = this.part(i + 2, close, "a part in brackets");
      const node: MathNode =
        c === "¯" ? { k: "bar", e } : c === "□" ? { k: "box", e } : { k: "group", chr: c, e };
      return { node, next: close + 1 };
    }
    if (close >= 0 && (c === "■" || c === "█")) return this.table(i, close, c === "■");
    if (c === "_" || c === "^") return this.script(i, to, c, base);
    if (c === "┬" || c === "┴") {
      const e = base();
      if (e === null) return fail(`${c} follows no name, figure or bracket`);
      const lim = this.paren(i + 1, to);
      if (lim < 0) return fail(`${c} takes its limit in brackets`);
      return {
        node: { k: "limit", low: c === "┬", e, lim: this.part(i + 2, lim, "a limit") },
        next: lim + 1,
      };
    }
    const end = this.match.get(i);
    if (!OPEN.includes(c) || end === undefined || end >= to) return null;
    const after = this.cs[end + 1] ?? "";
    const den = this.paren(end + 2, to);
    if (c === "(" && (after === "/" || after === "¦") && den >= 0) {
      const num = this.part(i + 1, end, "a fraction's part");
      const node: MathNode = {
        k: "frac",
        bar: after === "/",
        num,
        den: this.part(end + 3, den, "a fraction's part"),
      };
      return { node, next: den + 1 };
    }
    if (c === "(" && /^\p{M}$/u.test(after))
      return {
        node: { k: "accent", chr: after, e: this.part(i + 1, end, "an accent's part") },
        next: end + 2,
      };
    return { node: this.brackets(i, end), next: end + 1 };
  }

  private script(
    i: number,
    to: number,
    c: string,
    base: () => MathSeq | null,
  ): { node: MathNode; next: number } {
    const e = base();
    if (e === null) {
      if (c === "_") {
        const pre = this.pre(i, to);
        if (pre !== null) return pre;
      }
      return fail(`${c} follows no name, figure or bracket`);
    }
    const first = this.scriptPart(i + 1, to);
    if (c === "^") return { node: { k: "script", e, sub: null, sup: first.seq }, next: first.next };
    if (this.cs[first.next] !== "^" || first.next >= to)
      return { node: { k: "script", e, sub: first.seq, sup: null }, next: first.next };
    const sup = this.scriptPart(first.next + 1, to);
    return { node: { k: "script", e, sub: first.seq, sup: sup.seq }, next: sup.next };
  }

  /** _(sub)^(sup)(e): scripts before their base. */
  private pre(i: number, to: number): { node: MathNode; next: number } | null {
    const sub = this.paren(i + 1, to);
    const sup = sub < 0 || this.cs[sub + 1] !== "^" ? -1 : this.paren(sub + 2, to);
    const e = sup < 0 ? -1 : this.paren(sup + 1, to);
    if (e < 0) return null;
    const node: MathNode = {
      k: "pre",
      sub: this.part(i + 2, sub, "a script's part"),
      sup: this.part(sub + 3, sup, "a script's part"),
      e: this.part(sup + 2, e, "a script's base"),
    };
    return { node, next: e + 1 };
  }

  /** ∑_(sub)^(sup)▒(e), each limit optional; null where no ▒( ) follows, so the sign is words. */
  private nary(i: number, to: number, chr: string): { node: MathNode; next: number } | null {
    let j = i + 1;
    const limit = (sign: string): MathSeq | null => {
      const close = this.cs[j] === sign ? this.paren(j + 1, to) : -1;
      if (close < 0) return null;
      const seq = this.part(j + 2, close, "a limit");
      j = close + 1;
      return seq;
    };
    const sub = limit("_");
    const sup = limit("^");
    const close = this.cs[j] === "▒" ? this.paren(j + 1, to) : -1;
    if (close < 0) return null;
    const e = this.part(j + 2, close, "the part after ▒");
    return { node: { k: "nary", chr, sub, sup, e }, next: close + 1 };
  }

  /** ■(cells & and rows @) or █(equations @). */
  private table(i: number, close: number, matrix: boolean): { node: MathNode; next: number } {
    const rows = this.split(i + 2, close, "@");
    if (!matrix)
      return {
        node: { k: "array", rows: rows.map(([a, b]) => this.seq(a, b)) },
        next: close + 1,
      };
    const cells = rows.map(([a, b]) => this.split(a, b, "&").map(([x, y]) => this.seq(x, y)));
    if (cells.some((r) => r.length !== cells[0]?.length))
      fail("the rows of ■( ) hold different numbers of cells");
    return { node: { k: "matrix", rows: cells }, next: close + 1 };
  }
}

/** The structure a linear form writes, or why it writes none. */
export function parseEquation(form: string): EquationParse {
  if (form.trim() === "") return { ok: false, why: "it is empty" };
  if (form.length > MOST) return { ok: false, why: "it is longer than 1,000 characters" };
  if (UNREADABLE.test(form)) return { ok: false, why: "it holds ⟦, ⟧ or a control character" };
  try {
    const cs = Array.from(form);
    return { ok: true, seq: new Parser(cs).seq(0, cs.length) };
  } catch (e) {
    if (e instanceof Unparsed) return { ok: false, why: e.message };
    throw e;
  }
}
