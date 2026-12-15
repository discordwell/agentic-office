// A new equation where new text names one by its token, ⟦equation …⟧ in the linear form a line shows, made as a field's
// copy is (field-copy.ts). An equation of the part whose form the typed one fits (contracts equationEdit: every sign
// kept), keeping at least half its text, is copied with its texts changed, so a copy has its source's structure and
// run looks element for element; else the parsed form is built (wml/math-write.ts) in the look of the nearest equation
// of its kind, display (alone in its paragraph) or inline: its most common run look and, for a display one, its
// m:oMathPara and properties; in a part with none, Word's own (Cambria Math). Either way the markup must read back as
// the typed form (wml/math.ts), else none is made.
import {
  equationEdit,
  equationForm,
  parseEquation,
  type MathSeq,
} from "@agentic-office/contracts/marks";
import { equationsIn } from "../constructs/equation.ts";
import { wAt } from "../revisions/write/xml.ts";
import { formOf, mathRead, type MathRead } from "../wml/math.ts";
import { mathXml, type MathLook } from "../wml/math-write.ts";
import { child, children, nameElements, type Named } from "../wml/names.ts";
import type { Story, WBlock, WPara } from "../wml/model.ts";
import {
  attributesOf,
  elementRange,
  escapeText,
  spliceXml,
  tagName,
  tokenizeXml,
  tokenText,
  TOKEN,
  type XmlSplice,
} from "../xml/index.ts";

const MATH = "http://schemas.openxmlformats.org/officeDocument/2006/math";
/** Marks a copy of a field or an equation leaves out: a bookmark's second start would repeat its name. */
export const LEFT_OUT: ReadonlySet<string> = new Set([
  "w:bookmarkStart",
  "w:bookmarkEnd",
  "w:commentRangeStart",
  "w:commentRangeEnd",
  "w:proofErr",
  "w:permStart",
  "w:permEnd",
]);

/**
 * Where new text lands: the element it goes in or beside, in a table cell or not, and the texts of the paragraphs it
 * makes there.
 */
export interface EquationSpot {
  readonly at: number;
  readonly cell: boolean;
  readonly texts: readonly string[];
}

interface Held {
  /** The m:oMath, or the m:oMathPara holding it. */
  readonly el: number;
  /** Alone in its paragraph. */
  readonly display: boolean;
  readonly cell: boolean;
  readonly read: MathRead | null;
  /** No pending change in it or around it. */
  readonly clean: boolean;
}

const source = (n: Named, el: number): string => {
  const r = elementRange(n.t, el);
  return n.t.source.slice(r.from, r.to);
};

function* parasOf(blocks: readonly WBlock[], cell = false): Generator<[WPara, boolean]> {
  for (const b of blocks) {
    if (b.k === "p") yield [b, cell];
    else if (b.k === "sdt") yield* parasOf(b.blocks, cell);
    else for (const row of b.rows) for (const c of row.cells) yield* parasOf(c.blocks, true);
  }
}

/** The part's equations, in order. */
function heldIn(story: Story): Held[] {
  const n = story.named;
  const out: Held[] = [];
  for (const [para, cell] of parasOf(story.blocks))
    for (const piece of equationsIn(para.pieces)) {
      const read = mathRead(n, piece.el);
      const others = para.pieces.filter(
        (p) => p !== piece && p.k !== "mark" && !(p.k === "text" && p.text.trim() === ""),
      );
      const clean = piece.revs.length === 0 && (read?.changed.length ?? 0) === 0;
      out.push({ el: piece.el, display: others.length === 0, cell, read, clean });
    }
  return out;
}

/** The equations nearest the spot first: those in a cell where it is in one, else not, then the one above on a tie. */
const byDistance = (held: readonly Held[], spot: EquationSpot): Held[] =>
  [...held].sort(
    (a, b) =>
      Number(a.cell !== spot.cell) - Number(b.cell !== spot.cell) ||
      Math.abs(a.el - spot.at) - Math.abs(b.el - spot.at) ||
      a.el - b.el,
  );

/** The m:oMath an equation holds: itself, or its m:oMathPara's. */
const inner = (n: Named, el: number): number =>
  n.name[el] === "m:oMathPara" ? child(n, el, "m:oMath") : el;

/** An equation's most common run look, m:rPr then w:rPr, and that look's w:rPr. */
function runLook(n: Named, el: number): { readonly run: string; readonly ctrl: string } {
  const counts = new Map<string, { n: number; ctrl: string }>();
  for (let i = el + 1; i < (n.t.pair[el] ?? el); i++) {
    if (n.name[i] !== "m:r") continue;
    const props = children(n, i).filter((k) => n.name[k] === "m:rPr" || n.name[k] === "w:rPr");
    const run = props.map((k) => source(n, k)).join("");
    const w = props.find((k) => n.name[k] === "w:rPr");
    const had = counts.get(run) ?? { n: 0, ctrl: w === undefined ? "" : source(n, w) };
    counts.set(run, { ...had, n: had.n + 1 });
  }
  let best = { run: "", ctrl: "", n: 0 };
  for (const [run, c] of counts) if (c.n > best.n) best = { run, ...c };
  return best;
}

/** The math prefix in scope at `at`, or null where the part declares none there. */
function mathPrefix(n: Named, at: number): string | null {
  for (const [prefix, canonical] of n.scope[at] ?? new Map<string, string>())
    if (canonical === "m") return prefix;
  return null;
}

/** Every namespace declaration in scope at `at`, an inner one over an outer one of the same prefix. */
function declarations(n: Named, at: number): string {
  const chain: number[] = [];
  for (let el = at; el >= 0; el = n.t.parent[el] ?? -1) chain.unshift(el);
  const bound = new Map<string, string>();
  for (const a of chain.flatMap((el) => attributesOf(n.t, el)))
    if (a.name === "xmlns" || a.name.startsWith("xmlns:")) bound.set(a.name, a.raw);
  return [...bound].map(([name, raw]) => ` ${name}="${raw}"`).join("");
}

/** True when the markup reads back as `form`. */
function readsAs(n: Named, at: number, xml: string, form: string): boolean {
  const t = tokenizeXml(`<v${declarations(n, at)}>${xml}</v>`);
  if (!t.ok) return false;
  const named = nameElements(t.tokens);
  const el = children(named, t.tokens.root)[0];
  const read = el === undefined ? null : mathRead(named, el);
  return read !== null && formOf(read.parts) === form;
}

/**
 * The equation that fits `form` best, nearest first among equals, copied with its texts; `whole` when it is the new
 * equation as it stands, its display wrapper too. null when none fits closely enough.
 */
function copied(
  n: Named,
  nearest: readonly Held[],
  form: string,
  display: boolean,
): { readonly xml: string; readonly whole: boolean } | null {
  let best: { h: Held; texts: readonly string[]; kept: number } | null = null;
  for (const h of nearest) {
    if (!h.clean || h.read === null) continue;
    const edit = equationEdit(h.read.parts, form);
    if (!edit.ok || edit.kept <= (best?.kept ?? -1)) continue;
    const length = edit.texts.reduce((s, x, k) => s + (h.read?.parts[k]?.sign ? 0 : x.length), 0);
    if (edit.kept * 2 >= length) best = { h, texts: edit.texts, kept: edit.kept };
  }
  if (best === null) return null;
  const { h, texts } = best;
  const root = display && h.display ? h.el : inner(n, h.el);
  const range = elementRange(n.t, root);
  const at = (from: number, to: number, text: string): XmlSplice => ({
    from: from - range.from,
    to: to - range.from,
    text,
  });
  const splices: XmlSplice[] = [];
  h.read?.parts.forEach((p, k) => {
    const next = texts[k] ?? p.text;
    if (p.sign || next === p.text) return;
    const r = elementRange(n.t, p.el);
    const tag = tagName(n.t, p.el);
    const open = n.t.kind[p.el] === TOKEN.empty ? `<${tag}>` : tokenText(n.t, p.el);
    const kept =
      open.includes("xml:space=") || !/^\s|\s$/u.test(next)
        ? open
        : open.replace(/>$/u, ' xml:space="preserve">');
    splices.push(at(r.from, r.to, `${kept}${escapeText(next)}</${tag}>`));
  });
  for (let i = root + 1; i < (n.t.pair[root] ?? root); i++)
    if (LEFT_OUT.has(n.name[i] ?? "")) {
      const r = elementRange(n.t, i);
      splices.push(at(r.from, r.to, ""));
      i = n.t.pair[i] ?? i;
    }
  return { xml: spliceXml(source(n, root), splices), whole: display && h.display };
}

/**
 * The parse written in the look of `kin`, the nearest equation of its kind: its most common run look, its function
 * names upright; with no equation, Word's own look for a new one.
 */
function built(n: Named, kin: Held | undefined, seq: MathSeq, spot: EquationSpot, m: Name): string {
  const w = wAt(n.t, spot.at);
  const own = kin === undefined ? null : runLook(n, kin.el);
  const word = `<${w.el("rPr")}><${w.el("rFonts")} ${w.el("ascii")}="Cambria Math" ${w.el("hAnsi")}="Cambria Math"/></${w.el("rPr")}>`;
  const ctrl = own === null ? word : own.ctrl;
  const look: MathLook = {
    m,
    run: own?.run ?? word,
    ctrl,
    name: `<${m("rPr")}><${m("sty")} ${m("val")}="p"/></${m("rPr")}>${ctrl}`,
  };
  return `<${m("oMath")}>${mathXml(seq, look)}</${m("oMath")}>`;
}

/** A display equation's m:oMath as the nearest display equation holds its own: in an m:oMathPara with its look. */
function displayed(n: Named, nearest: readonly Held[], math: string, m: Name): string {
  const like = nearest.find((h) => h.display);
  if (like !== undefined && n.name[like.el] !== "m:oMathPara") return math;
  const pr = like === undefined ? -1 : child(n, like.el, "m:oMathParaPr");
  return `<${m("oMathPara")}>${pr < 0 ? "" : source(n, pr)}${math}</${m("oMathPara")}>`;
}

type Name = (local: string) => string;

/** The markup of a new equation for `token` where `spot` writes it, or null when its form makes none here. */
export function newEquation(story: Story, token: string, spot: EquationSpot): string | null {
  const form = equationForm(token);
  const parsed = form === null ? null : parseEquation(form);
  if (form === null || parsed?.ok !== true) return null;
  const n = story.named;
  const display = spot.texts.some((t) => t.trim() === token);
  const nearest = byDistance(heldIn(story), spot);
  const declared = mathPrefix(n, spot.at);
  const p = declared ?? "m";
  const m: Name = (local) => (p === "" ? local : `${p}:${local}`);
  const copy = copied(n, nearest, form, display);
  const kin = nearest.find((h) => h.display === display) ?? nearest[0];
  const math = copy?.xml ?? built(n, kin, parsed.seq, spot, m);
  const content = copy?.whole === true ? copy.xml : display ? displayed(n, nearest, math, m) : math;
  const decl = declared === null ? ` xmlns:${p}="${MATH}"` : "";
  const first = /^<[^>]*>/u.exec(content)?.[0] ?? "";
  const xml =
    decl === "" || first.includes(`xmlns:${p}=`)
      ? content
      : content.replace(/^<([^\s/>]+)/u, `<$1${decl}`);
  return readsAs(n, spot.at, xml, form) ? xml : null;
}
