// An equation's Office Math (ECMA-376 Part 1 22.1) read as the parts of its linear form: a sign for each piece of
// structure, the text of each m:t. Each sign comes from the structure, never from the text in it, but for the brackets
// of a script's or a function's part of one run, shown only when its text is more than a name or a number, so the
// form reads back as one structure (contracts marks/equation-form.ts parses it); its parts carry `bare`, so an edit
// that would change them is told apart. Pending changes of math runs inside it (a w:ins or w:del holding m:r, 17.13.5.14)
// read as their accepted view: an insertion's runs shown, a deletion's not. An equation holding anything else (another
// revision, a field, a break, an element this reader does not know) has no form.
import { isOperand, type EquationPart } from "@agentic-office/contracts/marks";
import { enterProblems, readRevision } from "../revisions/read/shape.ts";
import { elementRange, textContent, TOKEN, tokenText } from "../xml/index.ts";
import type { InnerText, Revision } from "./model.ts";
import { attr, child, children, type Named } from "./names.ts";

const source = (n: Named, el: number): string => {
  const r = elementRange(n.t, el);
  return n.t.source.slice(r.from, r.to);
};

/** A part with the m:t element its text is in (-1 for a sign), and the insertions inside the equation around it. */
export interface MathPart extends EquationPart {
  readonly el: number;
  readonly revs: readonly Revision[];
}

/** An equation's form as its parts, and every text that a pending change inside it holds, deleted ones too. */
export interface MathRead {
  readonly parts: readonly MathPart[];
  readonly changed: readonly InnerText[];
}

/** A form longer than this is not shown: a line stays readable, and the alignment stays small. */
const MOST = 1000;
const MARKS = new Set([
  "w:bookmarkStart",
  "w:bookmarkEnd",
  "w:proofErr",
  "w:permStart",
  "w:permEnd",
  "w:commentRangeStart",
  "w:commentRangeEnd",
]);
const REVISIONS = new Set(["w:ins", "w:del", "w:moveFrom", "w:moveTo", "w:rPrChange"]);
const KINDS: Readonly<Record<string, "ins" | "del">> = { "w:ins": "ins", "w:del": "del" };
/** A deleted math run's text: m:t as Word writes it, or WordprocessingML's own text elements. */
const DELETED_TEXT = new Set(["m:t", "w:t", "w:delText"]);
const UNREADABLE = /[⟦⟧\p{Cc}]/u;

class Unreadable extends Error {}

class Reader {
  readonly parts: MathPart[] = [];
  readonly changed: InnerText[] = [];
  /** The revision elements read, which must be every one the equation holds. */
  entered = 0;
  private args = 0;
  private readonly revs: Revision[] = [];
  private readonly n: Named;

  constructor(n: Named) {
    this.n = n;
  }

  sign(text: string): void {
    if (text !== "") this.parts.push({ sign: true, text, arg: -1, depth: -1, el: -1, revs: [] });
  }

  content(el: number, arg: number, depth: number): void {
    for (const c of children(this.n, el)) this.element(c, arg, depth);
  }

  /**
   * Argument `name` of a structure: bracketed always; or, a script's part, bare when it is one run of a name or a
   * number; or, a base or a function's part, bare also when it is one structure, which shows its own signs.
   */
  arg(of: number, name: string, depth: number, wrap: "always" | "script" | "operand"): void {
    const el = this.must(of, name);
    const own = ++this.args;
    const text = wrap === "always" ? null : this.soleRunText(el);
    const bare = text === null ? wrap === "operand" && this.soleStructure(el) : isOperand(text);
    if (!bare) this.sign("(");
    const from = this.parts.length;
    this.content(el, own, depth + 1);
    if (text !== null)
      for (let k = from; k < this.parts.length; k++) {
        const p = this.parts[k] as MathPart;
        if (!p.sign && p.arg === own) this.parts[k] = { ...p, bare };
      }
    if (!bare) this.sign(")");
  }

  /**
   * The argument's text when it shows one run, adjacent runs of one look taken as one, else null: a tracked edit cuts
   * a run where it edits, and its form must read the same before, while pending, and after Accept or Reject.
   */
  private soleRunText(el: number): string | null {
    const looks: string[] = [];
    let text = "";
    const add = (r: number): void => {
      const look = [r, ...children(this.n, r).filter((k) => this.skipped(k))]
        .map((k) => (k === r ? tokenText(this.n.t, r) : source(this.n, k)))
        .join("");
      if (looks.at(-1) !== look) looks.push(look);
      for (const k of children(this.n, r))
        if (this.n.name[k] === "m:t" || this.n.name[k] === "w:t") text += textContent(this.n.t, k);
    };
    for (const c of children(this.n, el)) {
      const name = this.n.name[c] ?? "";
      if (name === "m:r") add(c);
      else if (name === "w:ins")
        children(this.n, c)
          .filter((k) => this.n.name[k] === "m:r")
          .forEach(add);
      else if (name !== "w:del" && !this.skipped(c)) return null;
    }
    return looks.length === 1 ? text : null;
  }

  /** True when the argument holds one structure and nothing else. */
  private soleStructure(el: number): boolean {
    const kids = children(this.n, el).filter((c) => !this.skipped(c));
    return kids.length === 1 && STRUCTURES[this.n.name[kids[0] ?? -1] ?? ""] !== undefined;
  }

  /** A property of the structure's properties: its element, or -1. */
  private property(of: number, pr: string, name: string): number {
    const p = child(this.n, of, pr);
    return p < 0 ? -1 : child(this.n, p, name);
  }

  /** A property's m:val, or the default where the property or its value is absent. */
  val(of: number, pr: string, name: string, otherwise: string): string {
    const v = this.property(of, pr, name);
    return v < 0 ? otherwise : (attr(this.n, v, "m", "val") ?? otherwise);
  }

  /** An on-off property: on when present with no m:val (ECMA-376 Part 1 22.9.2.7). */
  on(of: number, pr: string, name: string): boolean {
    const v = this.property(of, pr, name);
    if (v < 0) return false;
    const said = attr(this.n, v, "m", "val");
    return said === undefined || said === "1" || said === "on" || said === "true";
  }

  /** The structure's child `name`, which it must have. */
  must(of: number, name: string): number {
    const el = child(this.n, of, name);
    if (el < 0) throw new Unreadable();
    return el;
  }

  private skipped(c: number): boolean {
    const name = this.n.name[c] ?? "";
    return name.endsWith("Pr") || MARKS.has(name);
  }

  /** A run's texts: shown as parts, or, under a deletion, only as what the deletion holds. */
  private run(r: number, arg: number, depth: number, shown: boolean): void {
    for (const c of children(this.n, r)) {
      const name = this.n.name[c] ?? "";
      if (name === "m:rPr" || name === "w:rPr") continue;
      if (shown ? name !== "m:t" && name !== "w:t" : !DELETED_TEXT.has(name))
        throw new Unreadable();
      const text = textContent(this.n.t, c);
      if (UNREADABLE.test(text)) throw new Unreadable();
      const revs = [...this.revs];
      if (shown) this.parts.push({ sign: false, text, arg, depth, el: c, revs });
      if (revs.length > 0) this.changed.push({ text, revs });
    }
  }

  /** A w:ins or w:del of math runs (a deletion may sit in an insertion), well formed as the body's are. */
  private revision(c: number, kind: "ins" | "del", arg: number, depth: number): void {
    const r = readRevision(this.n, c, kind);
    if (enterProblems(this.revs, r).length > 0) throw new Unreadable();
    this.entered++;
    this.revs.push(r);
    for (const k of children(this.n, c)) {
      const name = this.n.name[k] ?? "";
      if (this.skipped(k)) continue;
      if (name === "m:r") this.run(k, arg, depth, kind === "ins");
      else if (name === "w:del" && kind === "ins") this.revision(k, "del", arg, depth);
      else throw new Unreadable();
    }
    this.revs.pop();
  }

  private list(of: number, name: string, between: string, depth: number): void {
    children(this.n, of)
      .filter((c) => this.n.name[c] === name)
      .forEach((e, k) => {
        if (k > 0) this.sign(between);
        this.content(e, ++this.args, depth + 1);
      });
  }

  element(c: number, arg: number, depth: number): void {
    const name = this.n.name[c] ?? "";
    if (this.skipped(c)) return;
    const kind = KINDS[name];
    if (kind !== undefined) {
      this.revision(c, kind, arg, depth);
      return;
    }
    const s = name === "m:r" ? null : STRUCTURES[name];
    if (s === undefined) throw new Unreadable();
    if (s === null) this.run(c, arg, depth, true);
    else s(this, c, depth);
  }

  matrix(c: number, depth: number): void {
    children(this.n, c)
      .filter((r) => this.n.name[r] === "m:mr")
      .forEach((row, k) => {
        if (k > 0) this.sign("@");
        this.list(row, "m:e", "&", depth);
      });
  }

  delimited(c: number, depth: number): void {
    this.sign(this.val(c, "m:dPr", "m:begChr", "("));
    this.list(c, "m:e", this.val(c, "m:dPr", "m:sepChr", "|"), depth);
    this.sign(this.val(c, "m:dPr", "m:endChr", ")"));
  }

  equations(c: number, depth: number): void {
    this.list(c, "m:e", "@", depth);
  }

  degree(c: number, depth: number): void {
    const deg = child(this.n, c, "m:deg");
    const shown =
      !this.on(c, "m:radPr", "m:degHide") &&
      deg >= 0 &&
      children(this.n, deg).some((k) => !this.skipped(k));
    this.sign("√(");
    if (shown) {
      this.content(deg, ++this.args, depth + 1);
      this.sign("&");
    }
    this.content(this.must(c, "m:e"), ++this.args, depth + 1);
    this.sign(")");
  }
}

type Structure = (r: Reader, c: number, depth: number) => void;

/** A structure with one m:e drawn after a sign and in brackets. */
const wrapped =
  (sign: (r: Reader, c: number) => string): Structure =>
  (r, c, depth) => {
    r.sign(sign(r, c));
    r.arg(c, "m:e", depth, "always");
  };

const STRUCTURES: Readonly<Record<string, Structure>> = {
  "m:f": (r, c, depth) => {
    r.arg(c, "m:num", depth, "always");
    r.sign(r.val(c, "m:fPr", "m:type", "bar") === "noBar" ? "¦" : "/");
    r.arg(c, "m:den", depth, "always");
  },
  "m:sSub": (r, c, depth) => {
    r.arg(c, "m:e", depth, "operand");
    r.sign("_");
    r.arg(c, "m:sub", depth, "script");
  },
  "m:sSup": (r, c, depth) => {
    r.arg(c, "m:e", depth, "operand");
    r.sign("^");
    r.arg(c, "m:sup", depth, "script");
  },
  "m:sSubSup": (r, c, depth) => {
    r.arg(c, "m:e", depth, "operand");
    r.sign("_");
    r.arg(c, "m:sub", depth, "script");
    r.sign("^");
    r.arg(c, "m:sup", depth, "script");
  },
  "m:sPre": (r, c, depth) => {
    r.sign("_");
    r.arg(c, "m:sub", depth, "always");
    r.sign("^");
    r.arg(c, "m:sup", depth, "always");
    r.arg(c, "m:e", depth, "always");
  },
  "m:rad": (r, c, depth) => r.degree(c, depth),
  "m:d": (r, c, depth) => r.delimited(c, depth),
  "m:nary": (r, c, depth) => {
    r.sign(r.val(c, "m:naryPr", "m:chr", "∫"));
    if (!r.on(c, "m:naryPr", "m:subHide")) {
      r.sign("_");
      r.arg(c, "m:sub", depth, "always");
    }
    if (!r.on(c, "m:naryPr", "m:supHide")) {
      r.sign("^");
      r.arg(c, "m:sup", depth, "always");
    }
    r.sign("▒");
    r.arg(c, "m:e", depth, "always");
  },
  "m:func": (r, c, depth) => {
    r.arg(c, "m:fName", depth, "operand");
    r.sign(" ");
    r.arg(c, "m:e", depth, "operand");
  },
  "m:acc": (r, c, depth) => {
    r.arg(c, "m:e", depth, "always");
    r.sign(r.val(c, "m:accPr", "m:chr", "̂"));
  },
  "m:bar": wrapped(() => "¯"),
  "m:box": wrapped(() => "□"),
  "m:borderBox": wrapped(() => "□"),
  "m:phant": wrapped(() => ""),
  "m:groupChr": wrapped((r, c) => r.val(c, "m:groupChrPr", "m:chr", "⏟")),
  "m:limLow": (r, c, depth) => {
    r.arg(c, "m:e", depth, "operand");
    r.sign("┬");
    r.arg(c, "m:lim", depth, "always");
  },
  "m:limUpp": (r, c, depth) => {
    r.arg(c, "m:e", depth, "operand");
    r.sign("┴");
    r.arg(c, "m:lim", depth, "always");
  },
  "m:m": (r, c, depth) => {
    r.sign("■(");
    r.matrix(c, depth);
    r.sign(")");
  },
  "m:eqArr": (r, c, depth) => {
    r.sign("█(");
    r.equations(c, depth);
    r.sign(")");
  },
};

/** How many pending changes the element holds anywhere inside it, in properties too. */
function revisions(n: Named, el: number): number {
  const end = n.t.pair[el] ?? el;
  let count = 0;
  for (let i = el + 1; i < end; i++)
    if (REVISIONS.has(n.name[i] ?? "") && n.t.kind[i] !== TOKEN.end) count++;
  return count;
}

/**
 * An m:oMath's or m:oMathPara's form, as its accepted view shows it, and what its pending changes hold; null when it
 * has no form: a revision other than a w:ins or w:del of math runs among its arguments, or a part this reader cannot
 * show.
 */
export function mathRead(n: Named, el: number): MathRead | null {
  const r = new Reader(n);
  try {
    if (n.name[el] === "m:oMathPara") {
      const inner = children(n, el).filter((c) => n.name[c] !== "m:oMathParaPr");
      const only = inner[0];
      if (inner.length !== 1 || only === undefined || n.name[only] !== "m:oMath") return null;
      r.content(only, 0, 0);
    } else r.content(el, 0, 0);
  } catch (e) {
    if (e instanceof Unreadable) return null;
    throw e;
  }
  if (r.entered !== revisions(n, el)) return null;
  const form = r.parts.map((p) => p.text).join("");
  return form.trim() === "" || form.length > MOST ? null : { parts: r.parts, changed: r.changed };
}

/** The parts of an equation's linear form, or null when it has none (mathRead). */
export const mathParts = (n: Named, el: number): readonly MathPart[] | null =>
  mathRead(n, el)?.parts ?? null;

/** The form the parts show. */
export const formOf = (parts: readonly MathPart[]): string => parts.map((p) => p.text).join("");
