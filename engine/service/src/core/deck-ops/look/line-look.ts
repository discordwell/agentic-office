// A connector's line: the look a new one takes from the slide's other connectors, else from the deck's, else a
// plain one of its own, and what an op sets on it: colour, width, dash and arrowheads (ECMA-376 20.1.2.2.24
// a:ln, its children in the schema's order).
import type { PartName } from "@agentic-office/types";
import { A, kid, P } from "../../pml/xml.ts";
import { prefixFor } from "../../deck-refs/run-rels.ts";
import { newEl, readEl, withAttr, withKid, writeEl, type El } from "../../deck-write/el.ts";
import { elementRange } from "../../xml/access.ts";
import { tokenizeXml, type XmlTokens } from "../../xml/tokenize.ts";
import type { PieceModel, SlideModel } from "../../pml/index.ts";
import { firstColor } from "../../pml/color.ts";
import { onDark, readsOnSlide, textOn } from "../../deck-write/shapes/paint.ts";
import { paintXml, type Paint } from "./sets.ts";
import type { LookWork } from "./work.ts";

/** What an op sets on a connector's line; what is absent stays. */
export interface LineSet {
  readonly color?: Paint;
  /** In EMU. */
  readonly width?: number;
  readonly dash?: "solid" | "dash" | "sysDot";
  /** Whether it has an arrowhead at its start and at its end, as the file has them. */
  readonly heads?: { readonly start: boolean; readonly end: boolean };
}

const FILLS = ["noFill", "solidFill", "gradFill", "pattFill"];
const LN_KIDS = [...FILLS, "prstDash", "custDash", "round", "bevel", "miter", "headEnd", "tailEnd", "extLst"];
const LN_ATTRS = ["w", "cap", "cmpd", "algn"];

const kidOf = (ln: El, local: string): string | undefined => ln.kids.find((k) => k.ns === A && k.local === local)?.xml;

/** An arrowhead's element, `local`: as it is, as the line's other end has it, or PowerPoint's own triangle. */
function headXml(ln: El, pfx: string, local: "headEnd" | "tailEnd"): string {
  const drawn = (xml: string | undefined): string | null =>
    xml !== undefined && /\btype="(?!none")/u.test(xml) ? xml : null;
  const other = local === "headEnd" ? "tailEnd" : "headEnd";
  const own = drawn(kidOf(ln, local)) ?? drawn(kidOf(ln, other))?.replaceAll(other, local);
  return own ?? `<${pfx}${local} type="triangle"/>`;
}

/** An a:ln with what an op sets. */
export function lineWith(was: El, pfx: string, set: LineSet): El {
  let ln = was;
  if (set.width !== undefined) ln = withAttr(ln, "w", String(set.width), LN_ATTRS);
  if (set.color !== undefined)
    ln = withKid(ln, FILLS, A, { local: "solidFill", xml: paintXml(pfx, set.color) }, LN_KIDS);
  if (set.dash !== undefined) {
    const next = set.dash === "solid" ? null : { local: "prstDash", xml: `<${pfx}prstDash val="${set.dash}"/>` };
    ln = withKid(ln, ["prstDash", "custDash"], A, next, LN_KIDS);
  }
  if (set.heads === undefined) return ln;
  const { start, end } = set.heads;
  return ([["headEnd", start], ["tailEnd", end]] as const).reduce(
    (x, [local, on]) => withKid(x, [local], A, on ? { local, xml: headXml(ln, pfx, local) } : null, LN_KIDS),
    ln,
  );
}

/** A connector's a:ln and p:style as they stand. */
export interface LineLook {
  readonly ln: El | null;
  readonly style: string;
}

/** The width of a deck's first line, in EMU: 2 pt, which shows beside words at a slide's size, its arrowhead too. */
const WIDTH = 25_400;

/** The look of a deck's first line: 2 pt in accent 1, by the theme's first line style. */
const firstLook = (a: string, p: string): LineLook => {
  const ref = (name: string, idx: string, slot: string): string =>
    `<${a}${name} idx="${idx}"><${a}schemeClr val="${slot}"/></${a}${name}>`;
  const refs = [ref("lnRef", "1", "accent1"), ref("fillRef", "0", "accent1"), ref("effectRef", "0", "accent1")];
  const ln = withAttr(newEl(`${a}ln`), "w", String(WIDTH), LN_ATTRS);
  return { ln, style: `<${p}style>${refs.join("")}${ref("fontRef", "minor", "tx1")}</${p}style>` };
};

/** The least contrast a drawn mark needs to show on what is behind it (WCAG 2), that of words of this many points. */
const LARGE = 18;

/** The ink of the slide where a look's own colour does not show on it; null where it does, or draws no one colour. */
function inkFor(w: LookWork, slide: SlideModel, look: LineLook): Paint | null {
  const own = look.ln?.kids.find((k) => k.ns === A && FILLS.includes(k.local));
  const xml = own?.xml ?? /<(?:\w+:)?lnRef\b[^]*?<\/(?:\w+:)?lnRef>/u.exec(look.style)?.[0];
  if (xml === undefined || (own !== undefined && own.local !== "solidFill")) return null;
  const r = tokenizeXml(xml.replace(/^<((\w+):)?\w+/u, (tag, _, pfx?: string) => `${tag} xmlns${pfx === undefined ? "" : `:${pfx}`}="${A}"`));
  const c = r.ok ? firstColor(r.tokens, r.tokens.root) : null;
  if (c === null || readsOnSlide(w.d, slide, c, LARGE, false)) return null;
  const ink = textOn(w.d, slide, "none");
  return ink === "none" ? null : ink;
}

function lookOf(t: XmlTokens, c: PieceModel): LineLook {
  const el = c.src.token;
  const [spPr, style] = [kid(t, el, "spPr", P), kid(t, el, "style", P)];
  const ln = spPr === undefined ? undefined : kid(t, spPr, "ln", A);
  const text = (i: number): string => t.source.slice(elementRange(t, i).from, elementRange(t, i).to);
  const read = ln === undefined ? null : readEl(t, ln);
  return {
    // An extension names the drawing it came from.
    ln: read === null ? null : { ...read, kids: read.kids.filter((k) => k.local !== "extLst") },
    style: style === undefined ? "" : text(style),
  };
}

const connectorsIn = (pieces: readonly PieceModel[]): PieceModel[] =>
  pieces.flatMap((p) => [...(p.connector === null || p.alternate ? [] : [p]), ...connectorsIn(p.children)]);

/** The look most of `cs` have, among those with `heads` where some have; null for none. */
function mostOf(t: XmlTokens, cs: readonly PieceModel[], heads: LineSet["heads"]): LineLook | null {
  const joined = cs.filter((c) => c.connector?.start != null || c.connector?.end != null);
  // A line that joins nothing and points nowhere is a rule of the slide's.
  const all = joined.length > 0 ? joined : cs.filter((c) => c.connector?.heads.start || c.connector?.heads.end);
  const headed = all.filter((c) => {
    const h = c.connector?.heads;
    return h?.start === heads?.start && h?.end === heads?.end;
  });
  return commonest(t, headed.length > 0 ? headed : all);
}

/** The look most of these connectors have; null for none. */
function commonest(t: XmlTokens, cs: readonly PieceModel[]): LineLook | null {
  const counts = new Map<string, { n: number; look: LineLook }>();
  for (const c of cs) {
    const look = lookOf(t, c);
    const key = `${look.ln === null ? "" : writeEl(look.ln)}${look.style}`;
    counts.set(key, { n: (counts.get(key)?.n ?? 0) + 1, look });
  }
  return [...counts.values()].sort((a, b) => b.n - a.n)[0]?.look ?? null;
}

/** The look most of the deck's rules have among `cs`, lines that join nothing and point nowhere; null for none. */
const mostRules = (t: XmlTokens, cs: readonly PieceModel[]): LineLook | null => {
  const rules = cs.filter(({ connector: c }) => c?.start == null && c?.end == null && c?.heads.start !== true && c?.heads.end !== true);
  return rules.length === 0 ? null : commonest(t, rules);
};

/** The look a new connector of the slide in `part`, or a new rule, takes from the deck's own, with what the op sets. */
export function newLine(w: LookWork, part: PartName, set: LineSet, isRule = false): { readonly ln: string; readonly style: string } {
  const t = w.d.plan.tokens(part);
  const [a, p] = [`${prefixFor(t, A) ?? "a"}:`, `${prefixFor(t, P) ?? "p"}:`];
  const own = w.state.deck.slides.findIndex((s) => s.part === part);
  const near = w.state.deck.slides
    .map((s, i) => ({ s, away: Math.abs(i - own) }))
    .sort((x, y) => x.away - y.away);
  const heads = set.heads ?? { start: false, end: true };
  let [look, like]: [LineLook, SlideModel | null] = [firstLook(a, p), null];
  for (const { s } of near) {
    const from = w.d.plan.tokens(s.part);
    // Its XML is taken as it stands, so its names must mean the same there.
    if (prefixFor(from, A) !== prefixFor(t, A) || prefixFor(from, P) !== prefixFor(t, P)) continue;
    const found = isRule ? mostRules(from, connectorsIn(s.pieces)) : mostOf(from, connectorsIn(s.pieces), heads);
    if (found === null) continue;
    [look, like] = [found, s];
    break;
  }
  const slide = w.state.deck.slides[own];
  // A look of the deck's own is kept faint on a slide as light or as dark as the one it is from.
  const suits = slide === undefined || (like !== null && onDark(w.d, like) === onDark(w.d, slide));
  const ink = suits || set.color !== undefined ? null : inkFor(w, slide, look);
  if (ink !== null) look = { ...look, ln: lineWith(look.ln ?? newEl(`${a}ln`), a, { color: ink }) };
  return { ln: writeEl(lineWith(look.ln ?? newEl(`${a}ln`), a, { ...set, heads })), style: look.style };
}

