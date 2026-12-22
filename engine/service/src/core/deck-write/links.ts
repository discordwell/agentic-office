// The links of a deck write's words. A target is a whole address, or one the deck's lines show today: a slide's, or an
// action of the show. Each run of the written words is given the link its text has (a:hlinkClick, ECMA-376
// 21.1.2.3.5), by a relationship of its own, or loses the one it had; a run whose link stays keeps its bytes. A link
// whose address changes keeps what else its element says, but not a tip that repeats the address it had. No run states
// the look of a link, as PowerPoint draws it from the theme; words that lose one lose the theme's link colour and the
// underline beside it where they state them.
import type { RefusalReason } from "@agentic-office/contracts";
import { isAddress, type LinkSpan } from "@agentic-office/contracts/marks";
import type { PartName } from "@agentic-office/types";
import { prefixFor } from "../deck-refs/run-rels.ts";
import { relationshipsOf } from "../opc/index.ts";
import { linkTarget } from "../pieces/text.ts";
import type { PieceModel, RunProps, SlideModel, TextBody } from "../pml/index.ts";
import { A, R } from "../pml/xml.ts";
import { decodeAttribute, escapeAttribute } from "../xml/escape.ts";
import { attrOf, newEl, RPR_ATTRS, RPR_KIDS, withAttr, withKid, writeEl, type El } from "./el.ts";
import type { Item, Para } from "./para.ts";
import { relType, type RelTarget } from "./parts.ts";
import type { DeckWork } from "./work.ts";
import { proofed } from "./words.ts";

/** Where a link leads, as its element states it: a relationship to make, and an action. */
interface Way {
  readonly rel: { readonly type: string; readonly to: RelTarget } | null;
  readonly action: string | null;
}

const ways = new WeakMap<DeckWork, ReadonlyMap<string, Way>>();

const bodiesOf = (p: PieceModel): TextBody[] => [
  ...(p.text === null ? [] : [p.text]),
  ...(p.table?.rows ?? []).flatMap((r) => r.cells.map((c) => c.text)),
  ...p.children.flatMap(bodiesOf),
];

/** Every link the lines of a slide show, each with the part whose relationships it names. */
function linksOn(s: SlideModel): { part: PartName; link: NonNullable<RunProps["link"]> }[] {
  const own = (p: PieceModel): NonNullable<RunProps["link"]>[] => [
    ...(p.link === undefined || p.link.action === "ppaction://media" ? [] : [p.link]),
    ...p.children.flatMap(own),
  ];
  const within = (part: PartName, bodies: readonly TextBody[]) =>
    bodies
      .flatMap((b) => b.paragraphs.flatMap((p) => p.runs))
      .flatMap((r) => ("props" in r && r.props.link !== undefined ? [r.props.link] : []))
      .map((link) => ({ part, link }));
  return [
    ...within(s.part, s.pieces.flatMap(bodiesOf)),
    ...s.pieces.flatMap(own).map((link) => ({ part: s.part, link })),
    ...(s.notes?.body == null ? [] : within(s.notes.part, [s.notes.body])),
  ];
}

/** The ways of the targets the deck's lines show, by the target. */
function shown(w: DeckWork): ReadonlyMap<string, Way> {
  const had = ways.get(w);
  if (had !== undefined) return had;
  const out = new Map<string, Way>();
  for (const { part, link } of w.state.deck.slides.flatMap(linksOn)) {
    const target = linkTarget(w.state.doc, part, link);
    if (target === null || out.has(target)) continue;
    const rel = relationshipsOf(w.state.doc, part).find((r) => r.id === link.rel);
    const to = rel?.part == null ? { url: rel?.target ?? "" } : { part: rel.part };
    out.set(target, {
      rel: rel === undefined ? null : { type: rel.type, to },
      action: link.action,
    });
  }
  ways.set(w, out);
  return out;
}

/** The slide a target names by its part's name or its place in the deck: `slide3.xml`, `slide 3`, `#3`, `#slide-3`. */
function slideNamed(w: DeckWork, target: string): Way | null {
  const { slides } = w.state.deck;
  const n = /^(?:#|#?slide[ _-]?)(\d+)$/iu.exec(target.trim())?.[1];
  const part = n === undefined ? slides.find((s) => s.part.endsWith(`/${target}`))?.part : slides[Number(n) - 1]?.part;
  return part === undefined
    ? null
    : { rel: { type: relType("slide"), to: { part } }, action: "ppaction://hlinksldjump" };
}

const wayOf = (w: DeckWork, target: string): Way | null =>
  isAddress(target)
    ? { rel: { type: relType("hyperlink"), to: { url: target } }, action: null }
    : (shown(w).get(target) ?? slideNamed(w, target));

/** The part or address a link to `target` names by its relationship; none for an action alone. */
export function reached(w: DeckWork, target: string): string[] {
  const rel = wayOf(w, target)?.rel ?? null;
  return rel === null ? [] : ["part" in rel.to ? rel.to.part : rel.to.url];
}

/** Why a link of `links` is not written: its target is no address, and none the deck's lines show. */
export function linkProblem(
  w: DeckWork,
  links: readonly Pick<LinkSpan, "target">[],
  path: string,
): RefusalReason | null {
  const bad = links.find((s) => wayOf(w, s.target) === null);
  if (bad === undefined) return null;
  const issue = {
    path,
    problem: `a link to "${bad.target}", which is no whole address`,
    expected:
      "an address with its scheme, https://… or mailto:…, a slide by its place, `slide 3`, or a target a line of the deck shows",
    didYouMean: null,
  };
  return { code: "invalid_input", issues: [issue] };
}

/** An element's source text, its start tag apart: its name, its attributes as written, and what follows them. */
interface Tag {
  readonly name: string;
  readonly attrs: readonly (readonly [string, string])[];
  readonly rest: string;
}

const ATTRIBUTE = /\s+([^\s=]+)\s*=\s*("[^"]*"|'[^']*')/uy;

function tagOf(xml: string): Tag {
  const name = /^<([^\s/>]+)/u.exec(xml)?.[1] ?? "";
  const attrs: (readonly [string, string])[] = [];
  let at = name.length + 1;
  for (;;) {
    ATTRIBUTE.lastIndex = at;
    const m = ATTRIBUTE.exec(xml);
    if (m === null) return { name, attrs, rest: xml.slice(at).trimStart() };
    attrs.push([m[1] ?? "", (m[2] ?? "").slice(1, -1)]);
    at = ATTRIBUTE.lastIndex;
  }
}

const said = (t: Tag, name: string): string | null => {
  const raw = t.attrs.find(([n]) => n === name)?.[1];
  return raw === undefined ? null : decodeAttribute(raw);
};

/** The a:hlinkClick an a:rPr or p:cNvPr holds, as its text; null for none. */
export const linkIn = (el: El | null): string | null =>
  el?.kids.find((k) => k.ns === A && k.local === "hlinkClick")?.xml ?? null;

/** The links of one part, read and made by the prefix it binds to the relationships namespace. */
export class PartLinks {
  readonly #w: DeckWork;
  readonly #part: PartName;
  readonly #r: string;
  /** Declares that prefix on a link's own element, where the part binds none. */
  readonly #declares: readonly (readonly [string, string])[];

  /** `made`: a part the batch makes, whose root binds r. */
  constructor(w: DeckWork, part: PartName, made = false) {
    const bound = made ? "r" : prefixFor(w.plan.tokens(part), R);
    this.#w = w;
    this.#part = part;
    this.#r = bound ?? "r";
    this.#declares = bound === null ? [["xmlns:r", R]] : [];
  }

  /** Where the link `xml` states leads, as a line shows it; null for no link. */
  target(xml: string | null): string | null {
    if (xml === null) return null;
    const t = tagOf(xml);
    const link = { rel: said(t, `${this.#r}:id`), action: said(t, "action") };
    return linkTarget(this.#w.state.doc, this.#part, link);
  }

  /** The relationship the batch's links to `target` name: a new one, so no other link moves with them. */
  #idOf(target: string, rel: NonNullable<Way["rel"]>): string {
    const key = `${this.#part}\n${target}`;
    const id = this.#w.linkIds.get(key) ?? this.#w.plan.relate(this.#part, rel.type, rel.to);
    this.#w.linkIds.set(key, id);
    return id;
  }

  /** An a:hlinkClick to `target`, by a new relationship; what else `old` states stays. */
  to(target: string, old: string | null, pfx: string): string {
    const way = wayOf(this.#w, target);
    if (way === null) throw new Error(`a link to ${target}, which linkProblem refuses`);
    const id = way.rel === null ? "" : this.#idOf(target, way.rel);
    const t = tagOf(old ?? `<${pfx}hlinkClick/>`);
    const was = this.target(old);
    const states = [
      ...this.#declares,
      [`${this.#r}:id`, id] as const,
      ...(way.action === null ? [] : [["action", escapeAttribute(way.action, '"')] as const]),
    ];
    const stale = (name: string, raw: string): boolean =>
      name === `${this.#r}:id` ||
      name === "action" ||
      name === "xmlns:r" ||
      (name === "tooltip" && was !== null && decodeAttribute(raw).includes(was));
    const kept = t.attrs.filter(([n, raw]) => !stale(n, raw));
    const attrs = [...states, ...kept].map(
      ([n, raw]) => ` ${n}="${raw.replaceAll('"', "&quot;")}"`,
    );
    return `<${t.name}${attrs.join("")}${t.rest}`;
  }
}

/** The theme's link colour stated on a run, with the underline beside it, off words that lose their link. */
function plain(rPr: El): El {
  const fill = rPr.kids.find((k) => k.ns === A && k.local === "solidFill")?.xml ?? "";
  if (!/schemeClr val="(?:hlink|folHlink)"/u.test(fill)) return rPr;
  const bare = withKid(rPr, ["solidFill"], A, null, RPR_KIDS);
  return attrOf(bare, "u") === "sng" ? withAttr(bare, "u", null, RPR_ATTRS) : bare;
}

/** The a:rPr with this link, or with none. */
export const withLink = (rPr: El, xml: string | null): El =>
  withKid(
    xml === null ? plain(rPr) : rPr,
    ["hlinkClick"],
    A,
    xml === null ? null : { local: "hlinkClick", xml },
    RPR_KIDS,
  );

interface Piece {
  readonly from: number;
  readonly to: number;
  readonly span: LinkSpan | null;
}

/** [from, to) cut where a span begins or ends, each piece with its span. */
function cut(from: number, to: number, spans: readonly LinkSpan[]): Piece[] {
  const inside = spans.filter((s) => s.to > from && s.from < to);
  const out: Piece[] = [];
  let at = from;
  for (const s of inside) {
    if (s.from > at) out.push({ from: at, to: s.from, span: null });
    out.push({ from: Math.max(at, s.from), to: Math.min(to, s.to), span: s });
    at = Math.min(to, s.to);
  }
  if (at < to || out.length === 0) out.push({ from: at, to, span: null });
  return out;
}

/**
 * The paragraph with the words [from, to) of its text led where `spans` say, and to nowhere else; `p` itself where
 * every word of them leads there already.
 */
export function linked(
  links: PartLinks,
  p: Para,
  at: { readonly from: number; readonly to: number },
  spans: readonly LinkSpan[],
): Para {
  const relink = (rPr: El | null, span: LinkSpan | null): El | null => {
    const old = linkIn(rPr);
    if (links.target(old) === (span?.target ?? null)) return rPr;
    const xml = span === null ? null : links.to(span.target, old, p.pfx);
    return withLink(proofed(rPr) ?? newEl(`${p.pfx}rPr`), xml);
  };
  let pos = 0;
  let same = true;
  const items = p.items.flatMap((x): Item[] => {
    const start = pos;
    pos += x.text.length;
    const [from, to] = [Math.max(start, at.from), Math.min(pos, at.to)];
    if (from >= to) return [x];
    if (x.kind === "atom") {
      if (x.props === undefined) return [x];
      const span = spans.find((s) => s.from <= start && pos <= s.to) ?? null;
      const rPr = relink(x.props.rPr, span);
      if (rPr === x.props.rPr) return [x];
      same = false;
      const props = { ...x.props, rPr };
      return [
        { ...x, props, raw: `${props.before}${rPr === null ? "" : writeEl(rPr)}${props.after}` },
      ];
    }
    const parts = [
      ...(start < from ? [{ from: start, to: from, span: undefined }] : []),
      ...cut(from, to, spans),
      ...(to < pos ? [{ from: to, to: pos, span: undefined }] : []),
    ].map((c) => ({ ...c, rPr: c.span === undefined ? x.rPr : relink(x.rPr, c.span) }));
    if (parts.every((c) => c.rPr === x.rPr)) return [x];
    same = false;
    return parts.map((c, k) => ({
      kind: "run",
      rPr: c.rPr === x.rPr ? proofed(x.rPr) : c.rPr,
      text: x.text.slice(c.from - start, c.to - start),
      raw: null,
      index: k === 0 ? x.index : null,
    }));
  });
  return same ? p : { ...p, items };
}

/** A new paragraph's words led where `spans` say. */
export const linkedNew = (links: () => PartLinks, p: Para, spans: readonly LinkSpan[]): Para =>
  spans.length === 0
    ? p
    : linked(links(), p, { from: 0, to: p.items.reduce((n, x) => n + x.text.length, 0) }, spans);
