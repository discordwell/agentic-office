// A cut that was changed, back in the long file: each element of the small file that a change made another one takes its
// place there, one that came goes in beside the one it stands next to, and one that went goes. Everything else of the long
// file stays the same bytes.
import type { OpenDocument, PackageRefusal } from "@agentic-office/contracts";
import type { PartName } from "@agentic-office/types";
import { markupAt } from "../constructs/xml.ts";
import type { IdKind } from "../join/ids.ts";
import { Root, withAttributes } from "../join/parts.ts";
import { mainDocumentPart, packagePart, packageParts, partBytes, relationshipsOf, savePackage } from "../opc/index.ts";
import { withoutLostLinks } from "../opc/link-rels.ts";
import { attr, child, children, nameElements, sectionProps, type Named } from "../wml/index.ts";
import { elementRange, spliceXml, type XmlSplice } from "../xml/index.ts";
import { aligned, markupOf, wordsOf, type Pair } from "./align.ts";
import { Carry, openRoot, type Renamed } from "./carry.ts";
import { besideOf, type Beside } from "./found.ts";
import { fieldLeft, marksLeft, Remarks } from "./halves.ts";
import { bodyOf, paragraphsBefore, paragraphsIn } from "./units.ts";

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
  /** What has another name in the long file. */
  readonly renamed: readonly Renamed[];
  /** The lines of the long file beside the blocks. */
  readonly beside: readonly Beside[];
}
/** Why a cut cannot go back: a table of which it has some rows has other columns now, or it does not stand where it says. */
type Astray = "columns" | "places";
export type PasteOutcome =
  | { readonly ok: true; readonly doc: OpenDocument; readonly bytes: Uint8Array; readonly stands: Standing }
  | { readonly ok: false; readonly why: Astray | PackageRefusal };

/** `long`: the file the cut was made of; `small`: the cut as it was made, which `stood` so there; `now`: the cut as it is now. */
export function pasteCut(long: OpenDocument, small: OpenDocument, stood: Standing, now: OpenDocument): PasteOutcome {
  const carry = new Carry(long, small, stood, now);
  const main = mainDocumentPart(long);
  const parts = packageParts(now).flatMap(({ name }) => {
    const part = carry.partOf(name);
    const [c, n, j] = [namedOf(small, name), namedOf(long, part), namedOf(now, name)];
    return n === undefined || j === undefined ? [] : [{ name, part, c, n, j, root: j.name[j.t.root] ?? "" }];
  });
  const [stories, texts] = [new Map<PartName, Story>(), new Map(packageParts(long).flatMap((p) => (p.xml === null ? [] : [[p.name, p.xml.text] as const])))];
  for (const { name, part, c, n, j, root } of parts) {
    if (c === undefined || !(part === main || /^w:(?:hdr|ftr)$/u.test(root))) continue;
    const story = new Story({ part, name, c, n, j }, stood.blocks.filter((p) => p.part === part), part === main ? stood.sections : [], carry);
    const astray = story.sync();
    if (astray !== null) return { ok: false, why: astray };
    texts.set(part, story.write());
    stories.set(part, story);
  }
  const remarks = new Remarks([...texts.values()], long);
  for (const x of parts) if (LISTS.test(x.root)) listed(x, carry, remarks);
  for (const { name } of packageParts(now)) others(long, small, now, name, carry);
  const made = carry.finish();
  if (!made.ok) return { ok: false, why: made.refusal };
  const { doc } = withoutLostLinks(long, made.doc);
  const [blocks, beside] = [[...stories].flatMap(([, story]) => story.places()), [...stories].flatMap(([, story]) => story.beside(stood.beside))];
  for (const { part, n, j, root } of parts) {
    if (!NOTES.test(root) || !stood.blocks.some((b) => b.part === part)) continue;
    const now = namedOf(doc, part) ?? n;
    const own = notesIn(part, j, now, carry);
    blocks.push(...own);
    beside.push(...besideOf(now, part, own));
  }
  const sections = stories.get(main)?.sectionsIn(namedOf(doc, main), blocks) ?? stood.sections;
  return { ok: true, doc, bytes: savePackage(doc), stands: { blocks, lists: carry.others(), sections, renamed: carry.renamed(), beside } };
}

const namedOf = (doc: OpenDocument, name: string): Named | undefined => {
  const xml = packagePart(doc, name)?.xml;
  return xml === null || xml === undefined ? undefined : nameElements(xml.tokens);
};
const endOf = (n: Named, el: number): number => n.t.pair[el] ?? el;
const HOLDERS: ReadonlySet<string> = new Set(["w:body", "w:hdr", "w:ftr", "w:tbl", "w:tr", "w:tc", "w:sdt", "w:sdtContent", "w:customXml"]);
const COLUMNS = "w:tblGrid";

/** Text for a range of the story in the long file, and how the number of its paragraphs changes with it. */
interface Edit extends XmlSplice {
  readonly went: number;
  readonly came: number;
  /** The element of the long file that goes. */
  readonly gone?: number;
}
/** A block of the small file as it is now, and where it stands in the long file's text; `edit`: one that came. */
interface Stand {
  readonly el: number;
  readonly from: number;
  readonly edit: Edit | null;
}

interface Parts {
  /** The part in the long file, and what the small one calls it. */
  readonly part: PartName;
  readonly name: PartName;
  /** Its elements in the small file as it was, in the long one, and in the small one now. */
  readonly c: Named;
  readonly n: Named;
  readonly j: Named;
}

class Story {
  private edits: Edit[] = [];
  private readonly stands: Stand[] = [];
  /** By element of the small file as it was: the one it is in the long file. */
  private readonly there = new Map<number, number>();
  private readonly units = new Set<number>();
  /** By the properties of a section as the small file has it now: those it had, by their element. */
  private readonly sects: ReadonlyMap<number, number>;
  private readonly sections: Standing["sections"];
  private astray: Astray | null = null;
  private readonly part: PartName;
  private readonly name: PartName;
  private readonly c: Named;
  private readonly n: Named;
  private readonly j: Named;
  private readonly carry: Carry;
  private readonly root: Root;
  private readonly more: string;

  /** `sections`: which of the long file's each section of the cut was. */
  constructor({ part, name, c, n, j }: Parts, blocks: readonly Block[], sections: Standing["sections"], carry: Carry) {
    this.part = part;
    this.name = name;
    this.sections = sections;
    this.c = c;
    this.n = n;
    this.j = j;
    this.carry = carry;
    this.root = new Root(n);
    this.more = this.root.admit(j);
    this.sects = sectionsPaired(c, j);
    for (const { at, cutAt, count } of blocks) {
      // The struck paragraphs or rows of a block stand beside the one it is of.
      for (let k = 0; k < count;) {
        const [mine, its] = [blocksFrom(c, paragraphAt(c, cutAt + k), count - k), blocksFrom(n, paragraphAt(n, at + k), count - k)];
        // The outermost that both have there: a table with one row in the cut is that row in a longer one.
        const b = its.findLast((x) => mine.some((y) => c.name[y] === n.name[x] && paragraphsIn(c, y) === paragraphsIn(n, x))) ?? -1;
        const a = mine.findLast((y) => c.name[y] === n.name[b] && paragraphsIn(c, y) === paragraphsIn(n, b)) ?? -1;
        // Where the cut says it stands, its lines do.
        if (a < 0 || b < 0 || wordsOf(c, a) !== wordsOf(n, b)) {
          this.astray = "places";
          return;
        }
        this.unit(a, b);
        k += Math.max(1, paragraphsIn(c, a));
      }
    }
  }

  private unit(own: number, el: number): void {
    this.units.add(own);
    this.there.set(own, el);
    // The tables and controls round it are the same in both.
    for (let [a, b] = [this.c.t.parent[own] ?? -1, this.n.t.parent[el] ?? -1]; a >= 0 && b >= 0 && !this.there.has(a); [a, b] = [this.c.t.parent[a] ?? -1, this.n.t.parent[b] ?? -1])
      this.there.set(a, b);
  }

  /** Every change of the small file as edits of the long one, or why it does not go there. */
  sync(): Astray | null {
    const { c, n, j } = this;
    const top = (x: Named): number => (x.name[x.t.root] === "w:document" ? bodyOf(x) : x.t.root);
    if (this.astray === null) this.holder(top(c), top(j), top(n), false);
    if (this.astray !== null) return this.astray;
    for (const [now, was] of this.sects) {
      const own = this.sectionThere(was);
      // One in a paragraph of the file is written with it.
      if (own < 0 || this.there.has(holderOf(c, was)) || markupOf(c, was) === markupOf(j, now)) continue;
      this.edits.push({ ...elementRange(n.t, own), text: sectionOf(c, was, j, now, n, own), went: 0, came: 0 });
    }
    return null;
  }

  /** The properties in the long file of a section that the cut had; -1 for one of the cut's own. */
  private sectionThere(was: number): number {
    return sectionProps(this.n)[this.sections[sectionProps(this.c).indexOf(was)] ?? -1] ?? -1;
  }

  /** The children of an element that holds blocks. `whole`: the cut has all of it, so each child has its own place. */
  private holder(c: number, j: number, n: number, whole: boolean): void {
    const [cs, js, ns] = [children(this.c, c), children(this.j, j), whole ? children(this.n, n) : []];
    // The body's last section properties are those of some section of the file.
    const at = new Map(cs.map((el, k) => [el, whole ? (ns[k] ?? -1) : (this.there.get(el) ?? (this.c.name[el] === "w:sectPr" ? -1 : this.propertyAt(el, n)))] as const));
    let before: number | null = null;
    const pending: number[] = [];
    for (const pair of aligned(this.c, cs, this.j, js)) {
      const own = pair.was === null ? -1 : (at.get(pair.was) ?? -1);
      if (own >= 0) {
        this.child(pair, own, whole);
        // The properties of a table of which the cut has some rows stand far from these.
        if (!whole && pair.was !== null && !isBlock(this.c, pair.was)) continue;
        for (const el of pending.splice(0)) this.insert(el, this.n.t.start[own] ?? 0, whole);
        before = this.n.t.start[endOf(this.n, own) + 1] ?? this.n.t.source.length;
        continue;
      }
      if (pair.was !== null && !pair.same && isBlock(this.c, pair.was) && wordsOf(this.c, pair.was) !== "") this.astray ??= "places";
      // A block of the cut's own stands nowhere: what was typed into it is new.
      const came = pair.now !== null && !pair.same && isBlock(this.j, pair.now) && (pair.was === null || (wordsOf(this.j, pair.now) !== "" && wordsOf(this.c, pair.was) === "")) ? pair.now : null;
      if (came === null) continue;
      if (before === null) pending.push(came);
      else this.insert(came, before, whole);
    }
    const last = this.n.t.start[endOf(this.n, n)] ?? 0;
    for (const el of pending) this.insert(el, last, whole);
  }

  /** A property of a table or control that the cut has in part, in the long file. */
  private propertyAt(el: number, holder: number): number {
    const name = this.c.name[el] ?? "";
    return /Pr$|^w:tblGrid$/u.test(name) ? child(this.n, holder, name) : -1;
  }

  private child({ was, now, same }: Pair, own: number, whole: boolean): void {
    if (was === null) return;
    const inside = whole || this.units.has(was);
    if (now === null) {
      // With a table or a control of which the cut had a part, that part goes; all of it, where nothing is left.
      const held = [...this.there].flatMap(([unit, el]) => (this.units.has(unit) && was < unit && unit < endOf(this.c, was) ? [el] : []));
      if (inside || blocksIn(this.n, own).every((b) => held.includes(b))) this.replace(own, null, this.breakLeft(was));
      else for (const el of held) this.replace(el, null, "");
      return;
    }
    const name = this.c.name[was] ?? "";
    // What the cut had whole stands whole in the long file, whatever changed in it.
    if (inside && !whole) this.stands.push({ el: now, from: this.n.t.start[own] ?? 0, edit: null });
    if (HOLDERS.has(name) && !(same && inside)) this.holder(was, now, own, inside);
    else if (same) return;
    else if (name === COLUMNS && !inside && children(this.c, was).length !== children(this.j, now).length && !this.hasAll(this.n.t.parent[own] ?? -1)) this.astray ??= "columns";
    else this.replace(own, now, this.carry.text(this.name, this.j, now, this.kept(was, now, own)));
  }

  /** Whether the cut has every row of a table. */
  private hasAll(table: number): boolean {
    const own = new Set([...this.units].map((u) => this.there.get(u)));
    return blocksIn(this.n, table).every((row) => own.has(row));
  }

  /**
   * The paragraph left where one with a section break goes, whose section has headers or the like that the cut did not
   * show: nobody asked for these to go. "" where the break goes too, or stands in another paragraph now.
   */
  private breakLeft(was: number): string {
    const sect = child(this.c, child(this.c, was, "w:pPr"), "w:sectPr");
    if (this.c.name[was] !== "w:p" || sect < 0 || [...this.sects.values()].includes(sect)) return "";
    const there = child(this.n, child(this.n, this.there.get(was) ?? -1, "w:pPr"), "w:sectPr");
    if (there < 0 || markupOf(this.n, there) === markupOf(this.c, sect)) return "";
    const { el } = markupAt(this.n, this.there.get(was) ?? 0).w;
    return `<${el("p")}><${el("pPr")}>${markupOf(this.n, there)}</${el("pPr")}></${el("p")}>`;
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
    return [...out, ...this.sectionIn(now)];
  }

  /**
   * The section properties a paragraph holds now, as the long file has them: a break can come to stand in a paragraph
   * beside the one it was in. One that the cut had in a paragraph of its own stands elsewhere in the long file.
   */
  private sectionIn(now: number): XmlSplice[] {
    const { c, j, n } = this;
    const sect = child(j, child(j, now, "w:pPr"), "w:sectPr");
    const was = this.sects.get(sect);
    if (sect < 0 || was === undefined) return [];
    const there = this.there.get(holderOf(c, was));
    const own = there === undefined ? -1 : child(n, child(n, there, "w:pPr"), "w:sectPr");
    return [{ ...elementRange(j.t, sect), text: own < 0 ? "" : markupOf(c, was) === markupOf(j, sect) ? markupOf(n, own) : sectionOf(c, was, j, sect, n, own) }];
  }

  private replace(own: number, el: number | null, text: string): void {
    this.edits.push({ ...elementRange(this.n.t, own), text: withAttributes(text, this.more), went: paragraphsIn(this.n, own), came: el === null ? (text === "" ? 0 : 1) : paragraphsIn(this.j, el), ...(el === null ? { gone: own } : {}) });
  }

  private insert(el: number, at: number, whole: boolean): void {
    const text = this.carry.text(this.name, this.j, el, this.sectionIn(el));
    const edit = { from: at, to: at, text: withAttributes(text, this.more), went: 0, came: paragraphsIn(this.j, el) };
    this.edits.push(edit);
    if (!whole) this.stands.push({ el, from: at, edit });
  }

  /** The part with the edits, which is the text it has from now on. */
  write(): string {
    const { source } = this.n.t;
    if (this.edits.length === 0) return source;
    const gone = this.edits.flatMap((e) => e.gone ?? []);
    const fields = fieldLeft(this.n, gone);
    this.edits = this.edits.map((e) => (e.gone === undefined ? e : this.withHalves(e, marksLeft(this.n, gone, e.gone), fields.get(e.gone) ?? "")));
    const text = spliceXml(source, [...(this.more === "" && this.edits.every((e) => e.text === "") ? [] : this.root.splices()), ...this.edits]);
    this.carry.fill.put({ part: this.part, text }, null);
    return text;
  }

  /** What stays where a paragraph goes: the marks of ranges, and in a paragraph the runs of a field. */
  private withHalves(e: Edit, marks: string, runs: string): Edit {
    const gone = e.gone ?? -1;
    if (runs === "" || this.n.name[gone] !== "w:p") return marks === "" ? e : { ...e, text: `${marks}${e.text}` };
    const { el } = markupAt(this.n, gone).w;
    const pPr = child(this.n, gone, "w:pPr");
    const text = e.text === "" ? `<${el("p")}>${pPr < 0 ? "" : markupOf(this.n, pPr)}${runs}</${el("p")}>` : e.text.replace(/<\/[^<]*>$/u, (end) => `${runs}${end}`);
    return { ...e, text: `${marks}${text}`, came: 1 };
  }

  /** Which section of the long file, as it is now, each of the small one's is. */
  sectionsIn(now: Named | undefined, blocks: readonly Block[]): Standing["sections"] {
    const { c, j, n } = this;
    if (now === undefined) return sectionProps(j).map(() => null);
    const all = sectionProps(now);
    const breaks = (e: Edit): number => (e.text.match(/<(?:[\w.-]+:)?sectPr[\s>/]/gu)?.length ?? 0) - sectionProps(n).filter((s) => e.from <= (n.t.start[s] ?? 0) && (n.t.start[s] ?? 0) < e.to).length;
    return sectionProps(j).map((sect) => {
      const p = holderOf(j, sect);
      const at = p < 0 ? -1 : (paragraphsBefore(j)[p] ?? 0);
      const block = p < 0 ? undefined : blocks.find((b) => b.part === this.part && b.cutAt <= at && at < b.cutAt + b.count);
      if (block !== undefined) {
        const there = child(now, child(now, paragraphAt(now, block.at + at - block.cutAt), "w:pPr"), "w:sectPr");
        return there < 0 ? null : all.indexOf(there);
      }
      const own = this.sectionThere(this.sects.get(sect) ?? -1);
      const start = n.t.start[own] ?? 0;
      return own < 0 ? null : sectionProps(n).indexOf(own) + this.edits.reduce((sum, e) => (e.to <= start ? sum + breaks(e) : sum), 0);
    });
  }

  /** How many paragraphs more the long file has, with the edits, before a place in it. */
  private movedAt(from: number): number {
    return this.edits.reduce((sum, e) => (e.to <= from ? sum + e.came - e.went : sum), 0);
  }

  /** The lines beside the cut's, which no edit is of, where they stand with the edits. */
  beside(lines: readonly Beside[]): Beside[] {
    const { n, part } = this;
    return lines.flatMap((x) => (x.part === part ? [{ ...x, at: x.at + this.movedAt(n.t.start[paragraphAt(n, x.at)] ?? 0) }] : []));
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
      const moved = edit === null ? this.movedAt(from) : (shift.get(edit) ?? 0);
      out.push({ part: this.part, at: numberAt(from) + moved, cutAt: paragraphsBefore(j)[el] ?? 0, count });
    }
    return out.sort((a, b) => a.cutAt - b.cutAt);
  }
}

/** The paragraph of a part by its number; -1 for none. */
function paragraphAt(n: Named, number: number): number {
  const before = paragraphsBefore(n);
  let [lo, hi] = [0, n.t.count];
  while (lo < hi) {
    const mid = (lo + hi) >> 1;
    if ((before[mid + 1] ?? 0) > number) hi = mid;
    else lo = mid + 1;
  }
  return number < 0 || lo >= n.t.count ? -1 : lo;
}

/** The paragraph that holds a section's properties; -1 for the last section's, which end the body. */
function holderOf(n: Named, sect: number): number {
  const p = n.t.parent[n.t.parent[sect] ?? -1] ?? -1;
  return n.name[p] === "w:p" ? p : -1;
}

/** The sections of the small file as it is now that it had before, by their properties' element. */
function sectionsPaired(c: Named, j: Named): Map<number, number> {
  const out = new Map<number, number>();
  const [was, now] = [c, j].map((n) => sectionProps(n));
  if (was === undefined || now === undefined) return out;
  const lastOf = (n: Named, all: readonly number[]): number => all.find((s) => holderOf(n, s) < 0) ?? -1;
  const [end, endNow] = [lastOf(c, was), lastOf(j, now)];
  if (end >= 0 && endNow >= 0) out.set(endNow, end);
  const left = new Set(was.filter((s) => s !== end));
  if (left.size === 0) return out;
  const sectIn = (n: Named, p: number | null): number => (p === null ? -1 : child(n, child(n, p, "w:pPr"), "w:sectPr"));
  const pair = (y: number, x: number): void => {
    if (y >= 0 && left.delete(x)) out.set(y, x);
  };
  for (const p of aligned(c, children(c, bodyOf(c)), j, children(j, bodyOf(j)))) pair(sectIn(j, p.now), sectIn(c, p.was));
  for (const y of now) if (y !== endNow && !out.has(y)) pair(y, [...left].find((x) => markupOf(c, x) === markupOf(j, y)) ?? -1);
  return out;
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
const NOTES = /^w:(?:footnotes|endnotes)$/u;
/** The attribute by which an element of a list part is one and the same in every file that has it, and the kind of id it is. */
const KEYS: Readonly<Record<string, readonly [ns: string, local: string, kind: IdKind | null]>> = {
  "w:footnote": ["w", "id", "footnote"],
  "w:endnote": ["w", "id", "endnote"],
  "w:comment": ["w", "id", "comment"],
  "w15:commentEx": ["w15", "paraId", "para"],
  "w16cid:commentId": ["w16cid", "paraId", "para"],
  "w16cex:commentExtensible": ["w16cex", "durableId", "durable"],
  "w15:person": ["w15", "author", null],
};
/** The key of an element; with `carry` the one it has in the long file. */
function keyIn(n: Named, el: number, carry: Carry | null = null): string {
  const name = n.name[el] ?? "";
  const [ns, local, kind] = KEYS[name] ?? ["", "", null];
  const value = attr(n, el, ns, local) ?? "";
  const own = kind === null || (attr(n, el, "w", "type") ?? "normal") !== "normal";
  return `${name} ${carry === null || own ? value : carry.id(kind, value)}`;
}
const byKey = (n: Named | undefined, carry: Carry | null = null): Map<string, number> => new Map((n === undefined ? [] : children(n, n.t.root)).map((el) => [keyIn(n as Named, el, carry), el] as const));

/** A part whose root holds notes, comments or what is said of them, each under its id: those that changed, came or went. */
function listed({ part, name, c, n: held, j }: Omit<Parts, "c"> & { readonly c: Named | undefined }, carry: Carry, remarks: Remarks): void {
  const n = openRoot(held);
  const [had, has, there] = [byKey(c), byKey(j), byKey(n)];
  const root = new Root(n);
  const more = root.admit(j);
  const splices: XmlSplice[] = [];
  const end = n.t.start[endOf(n, n.t.root)] ?? 0;
  for (const [key, el] of has) {
    const old = had.get(key);
    if (old !== undefined && c !== undefined && markupOf(c, old) === markupOf(j, el)) continue;
    const own = old === undefined ? undefined : there.get(keyIn(j, el, carry));
    const text = withAttributes(carry.text(name, j, el), more);
    splices.push(own !== undefined ? { ...elementRange(n.t, own), text } : { from: end, to: end, text });
  }
  for (const [key, el] of had) {
    const own = has.has(key) || c === undefined ? undefined : there.get(keyIn(c, el, carry));
    if (own !== undefined && !remarks.stays(n, own)) splices.push({ ...elementRange(n.t, own), text: "" });
  }
  if (splices.length > 0) carry.fill.put({ part, text: spliceXml(n.t.source, [...root.splices(), ...splices]) }, null);
}

/** Where the notes of the small file as it is now stand in the long one's part of them. */
function notesIn(part: PartName, j: Named, now: Named, carry: Carry): Block[] {
  const there = byKey(now);
  return children(j, j.t.root).flatMap((el): Block[] => {
    const own = there.get(keyIn(j, el, carry));
    if (own === undefined || (attr(j, el, "w", "type") ?? "normal") !== "normal") return [];
    return [{ part, at: paragraphsBefore(now)[own] ?? 0, cutAt: paragraphsBefore(j)[el] ?? 0, count: paragraphsIn(j, el) }];
  });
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
  if (was?.ok !== true || is?.ok !== true || packagePart(long, carry.partOf(name)) === undefined) return;
  if (was.bytes.length !== is.bytes.length || was.bytes.some((b, k) => b !== is.bytes[k])) carry.fill.put({ part: carry.partOf(name), bytes: is.bytes }, null);
}
