// An equation's Office Math (ECMA-376 Part 1 22.1) read as the parts of its linear form: a sign for each piece of
// structure, the text of each m:t. Each sign comes from the structure alone, never from the text in it, so a form whose
// texts change reads back as written. An equation holding anything else (a revision, a field, a break, an element
// this reader does not know) has no form.
import type { EquationPart } from "@agentic-office/contracts/marks";
import { textContent } from "../xml/index.ts";
import { attr, child, children, type Named } from "./names.ts";

/** A part with the m:t element its text is in; -1 for a sign. */
export interface MathPart extends EquationPart {
  readonly el: number;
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
const UNREADABLE = /[⟦⟧\p{Cc}]/u;

class Unreadable extends Error {}

class Reader {
  readonly parts: MathPart[] = [];
  private args = 0;
  private readonly n: Named;

  constructor(n: Named) {
    this.n = n;
  }

  sign(text: string): void {
    if (text !== "") this.parts.push({ sign: true, text, arg: -1, depth: -1, el: -1 });
  }

  content(el: number, arg: number, depth: number): void {
    for (const c of children(this.n, el)) this.element(c, arg, depth);
  }

  /** Argument `name` of a structure: bracketed always, or only when it is more than one run. */
  arg(of: number, name: string, depth: number, wrap: "always" | "more"): void {
    const el = this.must(of, name);
    const own = ++this.args;
    const kids = children(this.n, el).filter((c) => !this.skipped(c));
    const bare = wrap === "more" && kids.length === 1 && this.n.name[kids[0] ?? -1] === "m:r";
    if (!bare) this.sign("(");
    this.content(el, own, depth + 1);
    if (!bare) this.sign(")");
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

  private run(r: number, arg: number, depth: number): void {
    for (const c of children(this.n, r)) {
      const name = this.n.name[c] ?? "";
      if (name === "m:rPr" || name === "w:rPr") continue;
      if (name !== "m:t" && name !== "w:t") throw new Unreadable();
      const text = textContent(this.n.t, c);
      if (UNREADABLE.test(text)) throw new Unreadable();
      this.parts.push({ sign: false, text, arg, depth, el: c });
    }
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
    const s = name === "m:r" ? null : STRUCTURES[name];
    if (s === undefined) throw new Unreadable();
    if (s === null) this.run(c, arg, depth);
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
    r.arg(c, "m:e", depth, "more");
    r.sign("_");
    r.arg(c, "m:sub", depth, "more");
  },
  "m:sSup": (r, c, depth) => {
    r.arg(c, "m:e", depth, "more");
    r.sign("^");
    r.arg(c, "m:sup", depth, "more");
  },
  "m:sSubSup": (r, c, depth) => {
    r.arg(c, "m:e", depth, "more");
    r.sign("_");
    r.arg(c, "m:sub", depth, "more");
    r.sign("^");
    r.arg(c, "m:sup", depth, "more");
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
    r.arg(c, "m:fName", depth, "more");
    r.sign(" ");
    r.arg(c, "m:e", depth, "more");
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
    r.arg(c, "m:e", depth, "more");
    r.sign("┬");
    r.arg(c, "m:lim", depth, "always");
  },
  "m:limUpp": (r, c, depth) => {
    r.arg(c, "m:e", depth, "more");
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

/** True when the element holds a pending change anywhere inside it. */
function revised(n: Named, el: number): boolean {
  const end = n.t.pair[el] ?? el;
  for (let i = el + 1; i < end; i++) if (REVISIONS.has(n.name[i] ?? "")) return true;
  return false;
}

/** The parts of an m:oMath's or m:oMathPara's linear form, or null when it has none. */
export function mathParts(n: Named, el: number): readonly MathPart[] | null {
  if (revised(n, el)) return null;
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
  const form = r.parts.map((p) => p.text).join("");
  return form.trim() === "" || form.length > MOST ? null : r.parts;
}

/** The form the parts show. */
export const formOf = (parts: readonly MathPart[]): string => parts.map((p) => p.text).join("");
