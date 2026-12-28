// A cut that was changed, back in the long file: each element of the small file that a change made another one takes its
// place there, one that came goes in beside the one it stands next to, and one that went goes. Everything else of the long
// file stays the same bytes.
import type { OpenDocument, PackageRefusal } from "@agentic-office/contracts";
import type { PartName } from "@agentic-office/types";
import { markupAt } from "../constructs/xml.ts";
import { Root, withAttributes } from "../join/parts.ts";
import { mainDocumentPart, packagePart, packageParts, partBytes, relationshipsOf, savePackage } from "../opc/index.ts";
import { withoutLostLinks } from "../opc/link-rels.ts";
import { attr, child, children, nameElements, sectionProps, type Named } from "../wml/index.ts";
import { elementRange, spliceXml, type XmlSplice } from "../xml/index.ts";
import { aligned, markupOf, wordsOf, type Pair } from "./align.ts";
import { Carry } from "./carry.ts";
import { bodyOf, paragraphsBefore } from "./units.ts";

/** Where a stretch of the small file stands in the long one. */
export interface Block {
  readonly part: PartName;
  /** The number of its first paragraph in the long file and in the small one, and how many it has. */
  readonly at: number;
  readonly cutAt: number;
  readonly count: number;
}
/** Where a small file stands in the long one that it was cut from. */
export interface Standing {
  readonly blocks: readonly Block[];
  /** The lists it has beside the long file's, each by the one that its items are of. */
  readonly lists: readonly { readonly numId: number; readonly from: number }[];
  /** The section of the long file, from 0, that each of its own is; null for one of its own alone. */
  readonly sections: readonly (number | null)[];
}
export type PasteOutcome =
  | { readonly ok: true; readonly doc: OpenDocument; readonly bytes: Uint8Array; readonly stands: Standing }
  /** `columns`: a table of which the small file has some rows has other columns there now. */
  | { readonly ok: false; readonly why: "columns" | PackageRefusal };

/** `long`: the file the cut was made of; `small`: the cut as it was made, which `stood` so there; `now`: the cut as it is now. */
export function pasteCut(long: OpenDocument, small: OpenDocument, stood: Standing, now: OpenDocument): PasteOutcome {
  const carry = new Carry(long, small, stood.lists, now);
  const blocks: Block[] = [];
  let sections = stood.sections;
  const main = mainDocumentPart(long);
  for (const { name } of packageParts(now)) {
    const [c, n, j] = [small, long, now].map((doc) => namedOf(doc, name));
    if (n === undefined || j === undefined) continue;
    const root = j.name[j.t.root] ?? "";
    const own = stood.blocks.filter((p) => p.part === name);
    if (c !== undefined && (name === main || /^w:(?:hdr|ftr)$/u.test(root))) {
      const story = new Story(name, c, n, j, own, carry);
      if (!story.sync(name === main ? stood.sections : [])) return { ok: false, why: "columns" };
      story.write();
      blocks.push(...story.places());
      if (name === main && sectionProps(j).length !== sections.length) sections = sectionProps(j).map(() => null);
    } else if (LISTS.test(root)) listed(name, c, n, j, carry);
  }
  for (const { name } of packageParts(now)) others(long, small, now, name, carry);
  const made = carry.finish(small);
  if (!made.ok) return { ok: false, why: made.refusal };
  const { doc } = withoutLostLinks(long, made.doc);
  return { ok: true, doc, bytes: savePackage(doc), stands: { blocks, lists: carry.others(), sections } };
}

const namedOf = (doc: OpenDocument, name: string): Named | undefined => {
  const xml = packagePart(doc, name)?.xml;
  return xml === null || xml === undefined ? undefined : nameElements(xml.tokens);
};
const endOf = (n: Named, el: number): number => n.t.pair[el] ?? el;
const paragraphsIn = (n: Named, el: number): number => (paragraphsBefore(n)[endOf(n, el) + 1] ?? 0) - (paragraphsBefore(n)[el] ?? 0);
const HOLDERS: ReadonlySet<string> = new Set(["w:body", "w:hdr", "w:ftr", "w:tbl", "w:tr", "w:tc", "w:sdt", "w:sdtContent", "w:customXml"]);
const COLUMNS = "w:tblGrid";

/** Text for a range of the story in the long file, and how the number of its paragraphs changes with it. */
interface Edit extends XmlSplice {
  readonly went: number;
  readonly came: number;
}
/** A block of the small file as it is now, and where it stands in the long file's text; `edit`: one that came. */
interface Stand {
  readonly el: number;
  readonly from: number;
  readonly edit: Edit | null;
}

class Story {
  private readonly edits: Edit[] = [];
  private readonly stands: Stand[] = [];
  /** By element of the small file as it was: the one it is in the long file. */
  private readonly there = new Map<number, number>();
  private readonly units = new Set<number>();
  /** The section properties that paragraphs of the cut held, as the long file has them; "" for the cut's own. */
  private readonly breaks = new Map<string, string>();
  private readonly part: PartName;
  private readonly c: Named;
  private readonly n: Named;
  private readonly j: Named;
  private readonly carry: Carry;
  private readonly root: Root;
  private readonly more: string;

  constructor(part: PartName, c: Named, n: Named, j: Named, blocks: readonly Block[], carry: Carry) {
    this.part = part;
    this.c = c;
    this.n = n;
    this.j = j;
    this.carry = carry;
    this.root = new Root(n);
    this.more = this.root.admit(j);
    const [own, there] = [c, n].map((x) => x.name.flatMap((name, i) => (name === "w:p" ? [i] : [])));
    for (const { at, cutAt, count } of blocks) {
      // The struck paragraphs or rows of a block stand beside the one it is of.
      for (let k = 0; k < count;) {
        const [mine, its] = [blocksFrom(c, own?.[cutAt + k] ?? -1, count - k), blocksFrom(n, there?.[at + k] ?? -1, count - k)];
        // The outermost that both have there: a table with one row in the cut is that row in a longer one.
        const b = its.findLast((x) => mine.some((y) => c.name[y] === n.name[x] && paragraphsIn(c, y) === paragraphsIn(n, x))) ?? -1;
        const a = mine.findLast((y) => c.name[y] === n.name[b] && paragraphsIn(c, y) === paragraphsIn(n, b)) ?? -1;
        if (a < 0 || b < 0) break;
        this.unit(a, b);
        k += Math.max(1, paragraphsIn(c, a));
      }
    }
    for (const sect of sectionProps(c)) {
      const p = c.t.parent[c.t.parent[sect] ?? -1] ?? -1;
      const own = this.there.get(p);
      if (c.name[p] === "w:p") this.breaks.set(markupOf(c, sect), own === undefined ? "" : markupOf(n, child(n, child(n, own, "w:pPr"), "w:sectPr")));
    }
  }

  private unit(own: number, el: number): void {
    this.units.add(own);
    this.there.set(own, el);
    // The tables and controls round it are the same in both.
    for (let [a, b] = [this.c.t.parent[own] ?? -1, this.n.t.parent[el] ?? -1]; a >= 0 && b >= 0 && !this.there.has(a); [a, b] = [this.c.t.parent[a] ?? -1, this.n.t.parent[b] ?? -1])
      this.there.set(a, b);
  }

  /**
   * Every change of the small file as edits of the long one; false where a table it has in part has other columns.
   * `sections`: which of the long file's each section of the cut was.
   */
  sync(sections: Standing["sections"]): boolean {
    const { c, n, j } = this;
    const top = (x: Named): number => (x.name[x.t.root] === "w:document" ? bodyOf(x) : x.t.root);
    if (!this.holder(top(c), top(j), top(n), false)) return false;
    const [was, now, there] = [sectionProps(c), sectionProps(j), sectionProps(n)];
    if (was.length !== now.length) return true;
    sections.forEach((section, k) => {
      const [x, y, own] = [was[k] ?? -1, now[k] ?? -1, there[section ?? -1] ?? -1];
      // One in a paragraph of the file is written with it.
      if (x < 0 || y < 0 || own < 0 || markupOf(c, x) === markupOf(j, y) || [...this.units].some((u) => u < x && x < endOf(c, u))) return;
      this.edits.push({ ...elementRange(n.t, own), text: sectionOf(c, x, j, y, n, own), went: 0, came: 0 });
    });
    return true;
  }

  /** The children of an element that holds blocks. `whole`: the cut has all of it, so each child has its own place. */
  private holder(c: number, j: number, n: number, whole: boolean): boolean {
    const [cs, js, ns] = [children(this.c, c), children(this.j, j), whole ? children(this.n, n) : []];
    // The body's last section properties are those of some section of the file.
    const at = new Map(cs.map((el, k) => [el, whole ? (ns[k] ?? -1) : (this.there.get(el) ?? (this.c.name[el] === "w:sectPr" ? -1 : this.propertyAt(el, n)))] as const));
    let before: number | null = null;
    const pending: number[] = [];
    for (const pair of aligned(this.c, cs, this.j, js)) {
      const own = pair.was === null ? -1 : (at.get(pair.was) ?? -1);
      if (own >= 0) {
        for (const el of pending.splice(0)) this.insert(el, this.n.t.start[own] ?? 0, whole);
        before = this.n.t.start[endOf(this.n, own) + 1] ?? this.n.t.source.length;
        if (!this.child(pair, own, whole)) return false;
        continue;
      }
      // A block of the cut's own stands nowhere: what was typed into it is new.
      const came = pair.now !== null && !pair.same && isBlock(this.j, pair.now) && (pair.was === null || (wordsOf(this.j, pair.now) !== "" && wordsOf(this.c, pair.was) === "")) ? pair.now : null;
      if (came === null) continue;
      if (before === null) pending.push(came);
      else this.insert(came, before, whole);
    }
    const last = this.n.t.start[endOf(this.n, n)] ?? 0;
    for (const el of pending) this.insert(el, last, whole);
    return true;
  }

  /** A property of a table or control that the cut has in part, in the long file. */
  private propertyAt(el: number, holder: number): number {
    const name = this.c.name[el] ?? "";
    return /Pr$|^w:tblGrid$/u.test(name) ? child(this.n, holder, name) : -1;
  }

  private child({ was, now, same }: Pair, own: number, whole: boolean): boolean {
    if (was === null) return true;
    const inside = whole || this.units.has(was);
    if (now === null) {
      // With a table or a control of which the cut had a part, that part goes; all of it, where nothing is left.
      const held = [...this.there].flatMap(([unit, el]) => (this.units.has(unit) && was < unit && unit < endOf(this.c, was) ? [el] : []));
      if (inside || blocksIn(this.n, own).every((b) => held.includes(b))) this.replace(own, null, this.breakLeft(was));
      else for (const el of held) this.replace(el, null, "");
      return true;
    }
    const name = this.c.name[was] ?? "";
    // What the cut had whole stands whole in the long file, whatever changed in it.
    if (inside && !whole) this.stands.push({ el: now, from: this.n.t.start[own] ?? 0, edit: null });
    if (HOLDERS.has(name) && !(same && inside)) return this.holder(was, now, own, inside);
    if (same) return true;
    if (name === COLUMNS && !inside && children(this.c, was).length !== children(this.j, now).length) return false;
    this.replace(own, now, this.carry.text(this.part, this.j, now, this.kept(was, now, own)));
    return true;
  }

  /**
   * The paragraph left where one with a section break goes, whose section has headers or the like that the cut did not
   * show: nobody asked for these to go. "" where the break goes too, or stands in another paragraph now.
   */
  private breakLeft(was: number): string {
    const sect = child(this.c, child(this.c, was, "w:pPr"), "w:sectPr");
    if (this.c.name[was] !== "w:p" || sect < 0) return "";
    const own = markupOf(this.c, sect);
    const there = this.breaks.get(own) ?? "";
    if (there === own || sectionProps(this.j).some((x) => markupOf(this.j, x) === own)) return "";
    const { el } = markupAt(this.n, this.there.get(was) ?? 0).w;
    return `<${el("p")}><${el("pPr")}>${there}</${el("pPr")}></${el("p")}>`;
  }

  /** What the cut wrote its own way among a paragraph's properties, its list or its section's, as the long file has it. */
  private kept(was: number, now: number, own: number): XmlSplice[] {
    const { c, j, n } = this;
    if (c.name[was] !== "w:p") return [];
    const [a, b, d] = [child(c, was, "w:pPr"), child(j, now, "w:pPr"), child(n, own, "w:pPr")];
    const out: XmlSplice[] = [];
    for (const name of ["w:numPr", "w:ind"]) {
      const [x, y, z] = [child(c, a, name), child(j, b, name), child(n, d, name)];
      const [had, has, there] = [x < 0 ? "" : markupOf(c, x), y < 0 ? "" : markupOf(j, y), z < 0 ? "" : markupOf(n, z)];
      if (had === there || y < 0) continue;
      if (has === had) out.push({ ...elementRange(j.t, y), text: there });
    }
    const [x, z] = [child(c, a, "w:sectPr"), child(n, d, "w:sectPr")];
    return [...out, ...this.sectionIn(now, (y) => (x < 0 || z < 0 ? null : sectionOf(c, x, j, y, n, z)))];
  }

  /**
   * The section properties a paragraph holds now, as the long file has them: a break can come to stand in a paragraph
   * beside the one it was in. `changed`: those the paragraph had, with what is another there now.
   */
  private sectionIn(now: number, changed: (sect: number) => string | null = () => null): XmlSplice[] {
    const sect = child(this.j, child(this.j, now, "w:pPr"), "w:sectPr");
    if (sect < 0) return [];
    const text = this.breaks.get(markupOf(this.j, sect)) ?? changed(sect);
    return text === null ? [] : [{ ...elementRange(this.j.t, sect), text }];
  }

  private replace(own: number, el: number | null, text: string): void {
    this.edits.push({ ...elementRange(this.n.t, own), text: withAttributes(text, this.more), went: paragraphsIn(this.n, own), came: el === null ? (text === "" ? 0 : 1) : paragraphsIn(this.j, el) });
  }

  private insert(el: number, at: number, whole: boolean): void {
    const text = this.carry.text(this.part, this.j, el, this.sectionIn(el));
    const edit = { from: at, to: at, text: withAttributes(text, this.more), went: 0, came: paragraphsIn(this.j, el) };
    this.edits.push(edit);
    if (!whole) this.stands.push({ el, from: at, edit });
  }

  write(): void {
    if (this.edits.length === 0) return;
    this.carry.fill.put({ part: this.part, text: spliceXml(this.n.t.source, [...(this.more === "" && this.edits.every((e) => e.text === "") ? [] : this.root.splices()), ...this.edits]) }, null);
  }

  /** Where the paragraphs of the small file as it is now stand in the long one with the edits. */
  places(): Block[] {
    const { n, j } = this;
    const order = [...this.edits].map((edit, k) => ({ edit, k })).sort((a, b) => a.edit.from - b.edit.from || a.edit.to - b.edit.to || a.k - b.k).map((x) => x.edit);
    const shift = new Map<Edit, number>();
    let by = 0;
    for (const e of order) {
      shift.set(e, by);
      by += e.came - e.went;
    }
    const starts = paragraphStarts(n);
    const numberAt = (offset: number): number => lowest(starts, offset);
    const out: Block[] = [];
    for (const { el, from, edit } of this.stands) {
      const count = paragraphsIn(j, el);
      if (count === 0) continue;
      // What came right before a block stands before it.
      const moved = edit === null ? order.reduce((sum, e) => (e.to <= from ? sum + e.came - e.went : sum), 0) : (shift.get(edit) ?? 0);
      out.push({ part: this.part, at: numberAt(from) + moved, cutAt: paragraphsBefore(j)[el] ?? 0, count });
    }
    return out.sort((a, b) => a.cutAt - b.cutAt);
  }
}

/** The blocks that a paragraph begins, of at most so many paragraphs, from itself outwards. */
function blocksFrom(n: Named, paragraph: number, most: number): number[] {
  const out: number[] = [];
  for (let at = paragraph; at >= 0 && paragraphsBefore(n)[at] === paragraphsBefore(n)[paragraph]; at = n.t.parent[at] ?? -1)
    if (isBlock(n, at) && n.name[at] !== "w:tc" && paragraphsIn(n, at) <= most) out.push(at);
  return out;
}

/** The rows of a table, or the blocks of a control. */
const blocksIn = (n: Named, el: number): number[] =>
  children(n, el).flatMap((c) => (n.name[c] === "w:sdtContent" ? blocksIn(n, c) : isBlock(n, c) ? [c] : []));
const isBlock = (n: Named, el: number): boolean => ["w:p", "w:tbl", "w:sdt", "w:customXml", "w:tr", "w:tc"].includes(n.name[el] ?? "");

/** Where each paragraph of a part starts in its text. */
const paragraphStarts = (n: Named): number[] => n.name.flatMap((name, i) => (name === "w:p" ? [n.t.start[i] ?? 0] : []));
/** How many of these, in order, are before an offset. */
function lowest(starts: readonly number[], offset: number): number {
  let [lo, hi] = [0, starts.length];
  while (lo < hi) {
    const mid = (lo + hi) >> 1;
    if ((starts[mid] ?? 0) < offset) lo = mid + 1;
    else hi = mid;
  }
  return lo;
}

/** A section's properties of the long file with what a change made another in the small one. */
function sectionOf(c: Named, was: number, j: Named, now: number, n: Named, own: number): string {
  const splices: XmlSplice[] = [];
  for (const name of new Set([...children(c, was).map((x) => c.name[x] ?? ""), ...children(j, now).map((x) => j.name[x] ?? "")])) {
    const [x, y, z] = [child(c, was, name), child(j, now, name), child(n, own, name)];
    const [had, has] = [x < 0 ? "" : markupOf(c, x), y < 0 ? "" : markupOf(j, y)];
    if (had === has) continue;
    const { from, to } = z < 0 ? { from: n.t.start[endOf(n, own)] ?? 0, to: n.t.start[endOf(n, own)] ?? 0 } : elementRange(n.t, z);
    splices.push({ from, to, text: has });
  }
  const range = elementRange(n.t, own);
  return spliceXml(
    n.t.source.slice(range.from, range.to),
    splices.map((s) => ({ from: s.from - range.from, to: s.to - range.from, text: s.text })),
  );
}

/** The roots of the parts that hold notes, comments and what is said of them, each under its id. */
const LISTS = /^(?:w:(?:footnotes|endnotes|comments)|w15:commentsEx|w15:people|w16cid:commentsIds|w16cex:commentsExtensible)$/u;
/** The key by which an element of a list part is one and the same in every file that has it. */
function keyIn(n: Named, el: number): string {
  const [ns = "", ] = (n.name[el] ?? "").split(":");
  return `${n.name[el]} ${attr(n, el, "w", "id") ?? attr(n, el, ns, "paraId") ?? attr(n, el, ns, "durableId") ?? attr(n, el, ns, "author") ?? ""}`;
}

/** A part whose root holds notes, comments or what is said of them, each under its id: those that changed, came or went. */
function listed(part: PartName, c: Named | undefined, n: Named, j: Named, carry: Carry): void {
  const by = (x: Named | undefined): Map<string, number> => new Map((x === undefined ? [] : children(x, x.t.root)).map((el) => [keyIn(x as Named, el), el] as const));
  const [had, has, there] = [by(c), by(j), by(n)];
  const root = new Root(n);
  const more = root.admit(j);
  const splices: XmlSplice[] = [];
  const end = n.t.start[endOf(n, n.t.root)] ?? 0;
  for (const [key, el] of has) {
    const [old, own] = [had.get(key), there.get(key)];
    if (old !== undefined && c !== undefined && markupOf(c, old) === markupOf(j, el)) continue;
    const text = withAttributes(carry.text(part, j, el), more);
    splices.push(old !== undefined && own !== undefined ? { ...elementRange(n.t, own), text } : { from: end, to: end, text });
  }
  for (const [key] of had) if (!has.has(key) && there.has(key)) splices.push({ ...elementRange(n.t, there.get(key) ?? 0), text: "" });
  if (splices.length > 0) carry.fill.put({ part, text: spliceXml(n.t.source, [...root.splices(), ...splices]) }, null);
}

const STORIES = /^(?:w:(?:document|hdr|ftr|footnotes|endnotes|comments|styles|numbering|settings|fonts)|w15:commentsEx|w15:people|w16cid:commentsIds|w16cex:commentsExtensible)$/u;
/** Any other part: one the small file had, with other bytes now, as a chart with new figures; and one of the serving kinds that the long file has none of. */
function others(long: OpenDocument, small: OpenDocument, now: OpenDocument, name: PartName, carry: Carry): void {
  if (/_rels\/|\[Content_Types\]|^\/docProps\//u.test(name)) return;
  const root = namedOf(now, name);
  const serves = root !== undefined && STORIES.test(root.name[root.t.root] ?? "");
  if (serves) {
    const related = relationshipsOf(now, mainDocumentPart(now)).some((r) => r.part === name);
    if (packagePart(small, name) === undefined && packagePart(long, name) === undefined && related && !/^w:(?:hdr|ftr|numbering|styles)$/u.test(root?.name[root.t.root] ?? ""))
      carry.part(name, carry.text(name, root as Named, (root as Named).t.root));
    return;
  }
  const [was, is] = [partBytes(small, name), partBytes(now, name)];
  if (was?.ok !== true || is?.ok !== true || packagePart(long, name) === undefined) return;
  if (was.bytes.length !== is.bytes.length || was.bytes.some((b, k) => b !== is.bytes[k])) carry.fill.put({ part: name, bytes: is.bytes }, null);
}
