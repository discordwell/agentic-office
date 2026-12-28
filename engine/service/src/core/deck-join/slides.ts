// The slides of theirs brought onto now's: what a slide itself says, its notes, its comments and movements, and the
// list of slides, with those theirs put in, took out and moved.
import type { PartName, SlideKey } from "@agentic-office/types";
import type { Place } from "../deck-compare/acts.ts";
import { authorsOf, commentsOf } from "../deck-compare/comments.ts";
import { sheetOf, type SlideDiff } from "../deck-compare/slides.ts";
import { relKind } from "../deck-compare/side.ts";
import type { BodyAt } from "../deck-compare/text.ts";
import { goneWith } from "../deck-refs/timing.ts";
import { relationshipsOf } from "../opc/index.ts";
import type { DeckModel, SlideModel } from "../pml/index.ts";
import { slideEntries } from "../pml/presentation.ts";
import { attr, descendants, isEl, kid, MC, P, P14, R, nsAttr } from "../pml/xml.ts";
import { childElements, elementRange, isElement, localName, tagName } from "../xml/access.ts";
import { escapeAttribute } from "../xml/escape.ts";
import { spliceXml } from "../xml/patch.ts";
import { tokenizeXml, type XmlTokens } from "../xml/tokenize.ts";
import { mergeBody, ownActs, sourceOf } from "./body.ts";
import type { ChartAsk } from "./chart.ts";
import type { DiagramAsk } from "./diagrams.ts";
import { without } from "./carry.ts";
import { Comments } from "./comments.ts";
import { behindOwn, isInPlace, orderIn, type Merge } from "./merge.ts";
import { newRemarks, wroteOnSlide } from "./wrote.ts";
import { dropGrounds } from "./ground.ts";
import { mergeSheet, outer, type SheetMerged } from "./pieces.ts";
import { wantedKeys } from "./words.ts";

/** A slide's own children by what they are, its transition inside an mc:AlternateContent too. */
function partsOf(t: XmlTokens): ReadonlyMap<string, number> {
  const out = new Map<string, number>();
  for (const c of childElements(t, t.root)) {
    const name = localName(tagName(t, c));
    if (name !== "AlternateContent") out.set(name, c);
    else if (isEl(t, c, "AlternateContent", MC) && descendants(t, c, "transition", P).length > 0) out.set("transition", c);
  }
  return out;
}
const ORDER = ["cSld", "clrMapOvr", "transition", "timing", "hf", "extLst"];

/** A slide of the list: its id there, and its place in now or in theirs, whichever it is taken from. */
interface ListedSlide {
  readonly id: string;
  readonly now: number | null;
  readonly theirs: number | null;
}

export class Slides {
  readonly m: Merge;
  readonly charts: ChartAsk[] = [];
  readonly diagrams: DiagramAsk[] = [];
  /** By theirs' new slides and those that came back, by their ids, what each is called in the file. */
  readonly went: Map<SlideKey, SlideKey> = new Map();
  readonly comments: Comments;
  /** Slides of theirs that now took out and that come back, as theirs is preferred. */
  readonly #back = new Set<number>();
  /** The slides in the order they stand in at the end. */
  readonly #order: ListedSlide[];
  /** Slides that theirs put in and that come over. */
  readonly #news: readonly number[];
  readonly #authors: readonly [ReadonlyMap<string, string>, ReadonlyMap<string, string>];

  constructor(m: Merge) {
    this.m = m;
    this.comments = new Comments(m);
    this.#authors = [authorsOf(m.theirs), authorsOf(m.now)];
    const { diff } = m.t;
    this.#order = m.now.s.deck.slides.map((s, k) => ({ id: String(s.key), now: k, theirs: null }));
    this.#news = diff.added.filter((b) => m.act(diff, `added ${b}`) !== null && !this.#has(b));
    // Their names are known before any link that leads to one is brought.
    for (const b of this.#news) this.#name(b);
  }

  slideOf(which: "base" | "theirs" | "now", k: number): SlideModel {
    const side = which === "base" ? this.m.rule.a : which === "theirs" ? this.m.theirs : this.m.now;
    const s = side.s.deck.slides[k];
    if (s === undefined) throw new Error(`the deck has no slide ${k + 1}`);
    return s;
  }
  nowOf(base: number): number | null {
    return this.m.n.diff.slidePairs.get(base) ?? null;
  }

  merge(d: SlideDiff): void {
    const to = this.nowOf(d.a);
    if (to === null) {
      if (this.#has(d.b)) return;
      // Now took the slide out: what theirs did on it has nowhere to go.
      const own = ["format", "notes"].flatMap((x) => this.m.act(d, x) ?? []);
      const acts = [...own, ...(d.notes === null || typeof d.notes === "string" ? [] : this.m.actsInBody(d.notes)), ...d.sheet.pieces.flatMap((p) => this.m.actsIn(p)), ...d.sheet.added.flatMap((p) => this.m.act(p, "added") ?? []), ...d.comments.flatMap((c) => this.m.act(c, "comment") ?? [])];
      // A comment is something written on it too.
      const remarks = newRemarks(d.comments.filter((c) => this.m.act(c, "comment") !== null));
      const wrote = remarks.length > 0 || (wroteOnSlide(d) && acts.some((a) => a.kind === "text" || a.kind === "added")) ? "theirs" : null;
      for (const a of acts)
        if ((a.kind === "moved" ? this.m.carried.goes(a) : true) && this.m.clash(a, null, wrote, { comments: a.kind === "comment" ? remarks : [] }) && !this.#back.has(d.b)) {
          this.#back.add(d.b);
          this.#name(d.b);
        }
      return;
    }
    const n = this.m.n.diff.slides.find((s) => s.a === d.a) ?? null;
    const [base, theirs, now] = [this.slideOf("base", d.a), this.slideOf("theirs", d.b), this.slideOf("now", to)];
    const isSame = n === null || (n.sheet.pairs.size === 0 && n.sheet.added.length === 0);
    const theirRemarks = d.comments.flatMap((c) => {
      const act = c.a === null && c.b !== null ? this.m.act(c, "comment") : null;
      return act === null || c.b === null ? [] : [{ on: c.b.on, text: c.b.text, act }];
    });
    const ownRemarks = (n?.comments ?? []).flatMap((c) => (c.a === null && c.b !== null ? [{ on: c.b.on, text: c.b.text }] : []));
    const merged = mergeSheet(this.m, d.sheet, isSame ? null : n.sheet, sheetOf(this.m.rule.a, base), sheetOf(this.m.theirs, theirs), sheetOf(this.m.now, now), to, now.key, theirRemarks, ownRemarks);
    this.charts.push(...merged.charts);
    this.diagrams.push(...merged.diagrams);
    this.mergeOwn(d, n, theirs, now, to, merged);
    this.mergeNotes(d, n, base, theirs, now, to);
    const all = { base: commentsOf(this.m.rule.a, base, authorsOf(this.m.rule.a)), theirs: commentsOf(this.m.theirs, theirs, this.#authors[0]), now: commentsOf(this.m.now, now, this.#authors[1]) };
    for (const c of d.comments) this.comments.merge(c, all, now.part, (id) => merged.toNow.get(id) ?? id);
  }

  mergeOwn(d: SlideDiff, n: SlideDiff | null, theirs: SlideModel, now: SlideModel, to: number, ids: SheetMerged): void {
    const at: Place = { slide: to, unit: "slide", path: [] };
    const keys = wantedKeys(this.m, this.m.act(d, "format"), d.props, n?.props ?? [], at);
    const e = this.m.edit(now.part);
    const { t } = e;
    const tt = this.m.theirs.tokens(theirs.part);
    const [own, other] = [partsOf(t), partsOf(tt)];
    const carried = (el: number): string => this.m.carrier.markup(sourceOf({ side: this.m.theirs, part: theirs.part }, el), theirs.part, now.part);
    const swap = (name: string, make: (el: number) => string = carried): void => {
      const [x, y] = [own.get(name), other.get(name)];
      if (y === undefined) {
        if (x !== undefined) e.cut(x);
        return;
      }
      if (x !== undefined) {
        e.replace(x, make(y));
        return;
      }
      const before = ORDER.slice(0, ORDER.indexOf(name)).reverse().find((k) => own.has(k)) ?? "cSld";
      e.after(own.get(before) ?? t.root, make(y));
    };
    if (keys.has("hidden")) e.attribute(t.root, "show", theirs.hidden ? "0" : null);
    if (keys.has("masterPieces")) e.attribute(t.root, "showMasterSp", theirs.showMasterShapes ? null : "0");
    if (keys.has("transition")) swap("transition");
    if (keys.has("colourMap")) swap("clrMapOvr");
    if (keys.has("background")) {
      const [cSld, cSld2] = [own.get("cSld"), other.get("cSld")];
      const [x, y] = [cSld === undefined ? undefined : kid(t, cSld, "bg", P), cSld2 === undefined ? undefined : kid(tt, cSld2, "bg", P)];
      if (x !== undefined && y !== undefined) e.replace(x, carried(y));
      else if (x !== undefined) e.cut(x);
      else if (y !== undefined && cSld !== undefined) e.before(childElements(t, cSld)[0] ?? cSld, carried(y));
    }
    if (keys.has("layout")) {
      const rel = relationshipsOf(this.m.now.s.doc, now.part).find((r) => relKind(r.type) === "slideLayout");
      const layout = this.m.carrier.part(theirs.layout, "slideLayout");
      if (rel !== undefined && layout !== null) this.m.plan.retarget(now.part, rel, layout);
    }
    // A box that came over brings its movements, which stand among those of all others.
    const named = other.has("timing") ? descendants(tt, other.get("timing") ?? 0, "spTgt", P).map((x) => Number(attr(tt, x, "spid"))) : [];
    const brings = named.some((id) => ids.came.has(id));
    const isFree = !d.props.some((p) => p.key === "slide movements") && !(n?.props ?? []).some((p) => p.key === "slide movements") && !(n?.sheet.added.length ?? 0);
    if (brings && !isFree && !keys.has("movements")) this.m.notes.push({ code: "movements_left", said: `A box that came over to slide ${to + 1} moves in \`theirs\`; the slide's movements are others in \`now\`, so it came without its own.`, at: { slide: to, unit: "slide", path: [] } });
    if (keys.has("movements") || (brings && isFree)) swap("timing", (el) => this.movements(carried(el), ids));
    else if (ids.gone.size > 0 && own.has("timing")) for (const el of topmost(t, goneWith(t, own.get("timing") ?? 0, ids.gone))) e.cut(el);
  }

  /** Movements of theirs, of the shapes as now has them; those of a shape that now lacks go. */
  movements(xml: string, ids: SheetMerged): string {
    const GONE = 2_000_000_000;
    const named = xml.replace(/\bspid="(\d+)"/gu, (_, id: string) => {
      const to = ids.toNow.get(Number(id));
      return `spid="${to === undefined || ids.gone.has(to) ? GONE : to}"`;
    });
    const counted = named.replace(/(<p:spTgt spid="(\d+)"[^>]*>\s*<p:txEl>\s*<p:pRg )st="(\d+)" end="(\d+)"/gu, (all, open: string, id: string, st: string, end: string) => {
      const at = ids.paragraphs.get(Number(id));
      const to = [at?.get(Number(st)), at?.get(Number(end))];
      return at === undefined || to[0] === undefined || to[1] === undefined ? all : `${open}st="${Math.min(to[0], to[1])}" end="${Math.max(to[0], to[1])}"`;
    });
    if (!counted.includes(String(GONE))) return counted;
    const NS = `xmlns:p="${P}" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:r="${R}" xmlns:p14="${P14}" xmlns:mc="${MC}"`;
    const read = tokenizeXml(`<x ${NS}>${counted}</x>`);
    if (!read.ok) return counted;
    const t = read.tokens;
    const timing = childElements(t, t.root)[0] ?? t.root;
    const cuts = topmost(t, goneWith(t, timing, new Set([GONE]))).map((el) => ({ ...elementRange(t, el), text: "" }));
    return spliceXml(t.source, cuts).replace(/^<x [^>]*>/u, "").replace(/<\/x>$/u, "");
  }

  mergeNotes(d: SlideDiff, n: SlideDiff | null, base: SlideModel, theirs: SlideModel, now: SlideModel, to: number): void {
    if (d.notes === null) return;
    const at = (side: BodyAt["side"], s: SlideModel): BodyAt | null => (s.notes?.body == null ? null : { side, part: s.notes.part, slide: s, at: { notes: true }, body: s.notes.body });
    const [b, t, own] = [at(this.m.rule.a, base), at(this.m.theirs, theirs), at(this.m.now, now)];
    const place: Place = { slide: to, unit: "notes", path: [-1] };
    if (typeof d.notes === "string") {
      const act = this.m.act(d, "notes");
      if (act === null || (n?.notes != null && !this.m.clash(act, place))) return;
      if (d.notes === "gone") {
        if (own !== null) this.words(own, "<a:p/>");
      } else if (own !== null && t !== null) this.words(own, this.m.carrier.markup(t.body.paragraphs.map((p) => sourceOf(t, p.src.token)).join(""), t.part, own.part));
      else if (now.notes === null && theirs.notes !== null) {
        const part = this.m.carrier.part(theirs.notes.part, "notesSlide");
        const type = relationshipsOf(this.m.theirs.s.doc, theirs.part).find((r) => r.part === theirs.notes?.part)?.type;
        if (part !== null && type !== undefined) this.m.plan.relate(now.part, type, { part });
      }
      return;
    }
    if (b === null || t === null) return;
    if (own === null) {
      for (const k of d.notes.pairs) for (const a of [this.m.act(k, "text"), this.m.act(k, "format")]) if (a !== null) this.m.clash(a, place);
      return;
    }
    const other = n === null || typeof n.notes === "string" ? null : n.notes;
    mergeBody(this.m, d.notes, other, b, t, own, ownActs(this.m, d.notes), (k) => ({ slide: to, unit: "paragraph", path: [-1], at: k }));
  }

  /** All paragraphs of a body given anew. */
  words(x: BodyAt, xml: string): void {
    const e = this.m.edit(x.part);
    x.body.paragraphs.forEach((p, k) => (k === 0 ? e.replace(p.src.token, xml) : e.cut(p.src.token)));
    if (x.body.paragraphs.length === 0) e.append(x.body.src.token, xml);
  }

  /** The list of slides, and what else in the presentation names a slide. */
  list(): void {
    const { m } = this;
    const { diff } = m.t;
    const { deck } = m.now.s;
    const e = m.edit(deck.part);
    const { t } = e;
    const entries = slideEntries(t);
    const cut = new Set<number>();
    const back = new Map([...diff.slidePairs].map(([a, b]) => [b, a] as const));

    for (const a of diff.gone) {
      const [act, to] = [m.act(diff, `gone ${a}`), this.nowOf(a)];
      if (act === null || to === null) continue;
      const own = m.n.diff.slides.find((s) => s.a === a);
      const isChanged = own !== undefined && (own.props.length + own.sheet.pieces.length + own.sheet.gone.length + own.sheet.added.length + own.comments.length > 0 || own.notes !== null);
      const remarks = newRemarks(own?.comments ?? []);
      if (isChanged && !m.clash(act, { slide: to, unit: "slide", path: [] }, wroteOnSlide(own) || remarks.length > 0 ? "now" : null, { comments: remarks })) continue;
      const slide = this.slideOf("now", to);
      cut.add(to);
      e.cut(entries[to]?.el ?? -1);
      this.#order.splice(this.#order.findIndex((o) => o.now === to), 1);
      for (const x of descendants(t, t.root, "sld", P)) if (nsAttr(t, x, R, "id") === slide.rel) e.cut(x);
      m.plan.unrelate(deck.part, slide.rel);
      this.#unlink(slide.part);
    }

    for (const { slide, piece } of m.carried.cut) {
      const own = m.edit(this.slideOf("now", slide).part);
      own.cut(outer(own.t, piece.piece.src.token));
    }

    if (cut.size > 0) {
      const layouts = (slides: readonly SlideModel[]): Set<PartName> => new Set(slides.map((s) => s.layout));
      dropGrounds(m, layouts(diff.gone.map((a) => this.slideOf("base", a))), layouts(deck.slides.filter((_, k) => !cut.has(k))));
    }

    const used = new Set<number>(entries.map((x) => Number(x.key)));
    let top = Math.max(255, ...used);
    /** Behind the nearest slide before it there that now has too, or first. */
    const put = (b: number, xml: string, id: string): void => {
      const own = { id, now: null, theirs: b };
      for (let k = b - 1; k >= 0; k--) {
        const a = back.get(k);
        const to = a === undefined ? null : this.nowOf(a);
        if (a === undefined || to === null || cut.has(to)) continue;
        const behind = behindOwn(a, to, m.n.diff);
        e.after(entries[behind]?.el ?? -1, xml);
        // Behind all that were set in behind the same slide before.
        let at = this.#order.findIndex((o) => o.now === behind) + 1;
        while (this.#order[at]?.now === null) at++;
        this.#order.splice(at, 0, own);
        return;
      }
      const first = entries[0]?.el;
      const list = kid(t, t.root, "sldIdLst", P);
      if (first !== undefined) e.before(first, xml);
      else if (list !== undefined) e.append(list, xml);
      else e.before(kid(t, t.root, "sldSz", P) ?? t.root, `<p:sldIdLst>${xml}</p:sldIdLst>`);
      let at = 0;
      while (this.#order[at]?.now === null) at++;
      this.#order.splice(at, 0, own);
    };
    const placed: { readonly b: number; readonly set: () => void }[] = [];
    const news = [...this.#news, ...this.#back].sort((x, y) => x - y);
    for (const b of [...diff.slidePairs].filter(([a]) => diff.slides.some((s) => s.a === a && s.moved)).map(([, x]) => x)) {
      const a = back.get(b) ?? 0;
      const d = diff.slides.find((s) => s.a === a);
      const [act, to] = [d === undefined ? null : m.act(d, "moved"), this.nowOf(a)];
      if (act === null || to === null || cut.has(to) || isInPlace(a, orderIn(diff.slidePairs), orderIn(m.n.diff.slidePairs))) continue;
      if (m.n.diff.slides.some((s) => s.a === a && s.moved) && !m.clash(act, { slide: to, unit: "slide", path: [] })) continue;
      const [entry, slide] = [e.cut(entries[to]?.el ?? -1), String(this.slideOf("now", to).key)];
      this.#order.splice(this.#order.findIndex((o) => o.now === to), 1);
      cut.add(to);
      placed.push({ b, set: () => put(b, entry, slide) });
    }
    for (const b of news) {
      const slide = this.slideOf("theirs", b);
      const name = m.carrier.part(slide.part, "slide");
      if (name === null) continue;
      m.carrier.copy(slide.part, name, undefined, (r) => relKind(r.type) === "comments");
      const type = relationshipsOf(m.theirs.s.doc, m.theirs.s.deck.part).find((r) => r.part === slide.part)?.type ?? "";
      const id = used.has(Number(slide.key)) ? ++top : Number(slide.key);
      top = Math.max(top, id);
      used.add(id);
      this.went.set(slide.key, id as SlideKey);
      const entry = `<p:sldId id="${id}" r:id="${m.plan.relate(deck.part, type, { part: name })}"/>`;
      placed.push({ b, set: () => put(b, entry, String(id)) });
      const theirs = commentsOf(m.theirs, slide, this.#authors[0]);
      for (const c of theirs) if (c.answers === null || c.kind === "old") this.comments.bring(c, name, id);
    }
    for (const p of placed.sort((x, y) => x.b - y.b)) p.set();
  }

  /**
   * The sections over the slides as they stand now, each slide in its own. One that is new there or moved is in the one
   * that theirs has it in, where that is one its neighbours are in, else in that of the slide before it.
   */
  sections(theirsCome: boolean): void {
    const [now, theirs] = [this.m.now.s.deck, this.m.theirs.s.deck];
    const list = theirsCome ? theirs.sections : this.#withTheirs(now.sections);
    if (list.length === 0 && now.sections.length === 0) return;
    const theirsOf = new Map([...this.m.t.diff.slidePairs].flatMap(([a, b]) => (this.nowOf(a) === null ? [] : [[this.nowOf(a), b] as const])));
    const homeOf = (o: ListedSlide): number => {
      const b = o.theirs ?? (o.now === null ? null : (theirsOf.get(o.now) ?? null));
      if (theirsCome) return b === null ? -1 : list.findIndex((s) => s.slides.includes(theirs.slides[b]?.key as SlideKey));
      if (o.now !== null) return list.findIndex((s) => s.slides.includes(now.slides[o.now as number]?.key as SlideKey));
      const name = theirs.sections.find((s) => s.slides.includes(theirs.slides[b ?? -1]?.key as SlideKey))?.name;
      return list.findIndex((s) => s.name === name);
    };
    const ownHome = (from: number): number => {
      const next = this.#order.slice(from).find((o) => o.now !== null);
      return next === undefined ? list.length - 1 : homeOf(next);
    };
    const held: string[][] = list.map(() => []);
    let at = 0;
    for (const [k, o] of this.#order.entries()) {
      at = Math.max(at, o.now !== null || theirsCome ? homeOf(o) : Math.min(homeOf(o), ownHome(k)));
      held[at]?.push(o.id);
    }
    const said = (ss: readonly { readonly name: string; readonly id: string }[], ids: readonly (readonly string[])[]): string =>
      ss.map((s, k) => `<p14:section name="${escapeAttribute(s.name, '"')}" id="${s.id}"><p14:sldIdLst>${(ids[k] ?? []).map((id) => `<p14:sldId id="${id}"/>`).join("")}</p14:sldIdLst></p14:section>`).join("");
    const xml = said(list, held);
    if (xml === said(now.sections, now.sections.map((s) => s.slides.map(String)))) return;
    const e = this.m.edit(now.part);
    const { t } = e;
    const own = descendants(t, t.root, "sectionLst", P14)[0];
    const made = `<p14:sectionLst xmlns:p14="${P14}">${xml}</p14:sectionLst>`;
    if (own !== undefined) {
      if (xml === "") e.cut(t.parent[own] ?? own);
      else e.replace(own, made);
      return;
    }
    const ext = `<p:ext uri="{521415D9-36F7-43E2-AB2F-B90AF26B5E84}">${made}</p:ext>`;
    const all = kid(t, t.root, "extLst", P);
    if (all === undefined) e.append(t.root, `<p:extLst>${ext}</p:extLst>`);
    else e.append(all, ext);
  }

  #name(b: number): void {
    const { part } = this.slideOf("theirs", b);
    this.m.carrier.set(part, this.m.carrier.nameFor(part));
  }

  /** By theirs' new slides, those of now that are the same, each for one. */
  readonly #twins = new Map<number, number>();
  /** Whether now put in the same slide by itself. */
  #has(b: number): boolean {
    if (this.#twins.has(b)) return true;
    const own = this.m.theirs.tokens(this.slideOf("theirs", b).part).source;
    const taken = new Set(this.#twins.values());
    const twin = this.m.n.diff.added.find((k) => !taken.has(k) && this.m.now.tokens(this.slideOf("now", k).part).source === own);
    if (twin === undefined) return false;
    this.#twins.set(b, twin);
    this.went.set(this.slideOf("theirs", b).key, this.slideOf("now", twin).key);
    return true;
  }

  /** The links of now's slides that lead to one that goes. */
  /** Now's sections with those of theirs that come with a slide, each behind the one before it there. */
  #withTheirs(own: DeckModel["sections"]): DeckModel["sections"] {
    const { deck } = this.m.theirs.s;
    const out = [...own];
    if (own.length === 0) return out;
    const came = new Set(this.#order.flatMap((o) => (o.theirs === null ? [] : [deck.slides[o.theirs]?.key])));
    for (const [k, s] of deck.sections.entries()) {
      if (out.some((x) => x.name === s.name) || !s.slides.some((id) => came.has(id))) continue;
      const before = deck.sections.slice(0, k).findLast((x) => out.some((y) => y.name === x.name));
      out.splice(before === undefined ? 0 : out.findIndex((y) => y.name === before.name) + 1, 0, s);
    }
    return out;
  }

  #unlink(gone: PartName): void {
    const { deck, doc } = this.m.now.s;
    for (const s of deck.slides) {
      if (s.part === gone) continue;
      for (const r of relationshipsOf(doc, s.part)) {
        if (r.part !== gone) continue;
        // In the text as it is written in the end, where a paragraph may stand anew with now's link in it.
        this.m.plan.reshape(s.part, (xml) => without(xml, [r.id]));
        this.m.plan.unrelate(s.part, r.id);
      }
    }
  }
}

/** Of elements some of which stand in others, those that stand in none. */
function topmost(t: XmlTokens, els: ReadonlySet<number>): number[] {
  return [...els].filter((el) => {
    for (let p = t.parent[el] ?? -1; p !== -1; p = t.parent[p] ?? -1) if (els.has(p)) return false;
    return true;
  });
}

