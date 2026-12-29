// A cut that was changed, back in the long file: each element of the small file that a change made another one takes its
// place there, one that came goes in beside the one it stands next to, and one that went goes. Everything else of the long
// file stays the same bytes.
import type { OpenDocument, PackageRefusal } from "@agentic-office/contracts";
import type { PartName, TurnStamp } from "@agentic-office/types";
import { markupAt } from "../constructs/xml.ts";
import type { IdKind } from "../join/ids.ts";
import { Root, withAttributes } from "../join/parts.ts";
import { first, placed } from "../join/source.ts";
import { recounted } from "../onto/index.ts";
import { mainDocumentPart, packagePart, packageParts, partBytes, relationshipsOf, replaceParts, savePackage, type Relationship } from "../opc/index.ts";
import { wordRecorded } from "../own-record.ts";
import { withoutLostLinks } from "../opc/link-rels.ts";
import { attr, child, children, nameElements, placesOf, readDocument, referencesOf, relTypeIs, sectionProps, type Named } from "../wml/index.ts";
import { attributesOf, decodeAttribute, elementRange, spliceXml, type XmlSplice } from "../xml/index.ts";
import { partsOf } from "./parts.ts";
import { aligned, alike, markupOf, wordsOf, type Pair } from "./align.ts";
import { Carry, openRoot, type Renamed } from "./carry.ts";
import { besideOf, idIn, isBlankKey, isLine, keyAt, keysOf, linesApart, wordsAt, type LineBeside, type LineBy } from "./found.ts";
import { remarkedIn, withMarks, type Remarked } from "./comments.ts";
import { fieldLeft, hasMark, longFields, marksLeft, marksOf, openEnds, Remarks, withoutLoneMarks, withoutMarksOf } from "./halves.ts";
import { renumbers } from "./renumbers.ts";
import { asBefore, goingOn, kindOf, unshownIn, type SectionOut } from "./sections-out.ts";
import { bodyOf, paragraphAt, paragraphsBefore, paragraphsIn } from "./units.ts";

/** Where a stretch of the small file stands in the long one. */
export interface Block {
  readonly part: PartName;
  /**
   * The number of its first paragraph in the long file and in the small one, and how many it has. None: something that a
   * change took out stood there, and what comes in between the same two paragraphs of the small file goes back there.
   */
  readonly at: number;
  readonly cutAt: number;
  readonly count: number;
  /**
   * Of one with none: each paragraph that stood there, in their order, by its key (found.ts). Of an empty line: the key of
   * the line it was, whose words were deleted in the cut.
   */
  readonly gone?: readonly string[];
  /** Nobody asked for it: it stands beside the first line of the cut, or the last. */
  readonly shown?: true;
}
/** A paragraph taken out before, by its key, or something typed among such: `els`, what comes in there of the small file now. */
interface Item {
  readonly words: string | null;
  readonly els: number[];
}
/** Something that comes in among what was taken out before, and at which place. */
interface Placed {
  readonly spot: Spot;
  readonly item: Item;
}
/** What was taken out at one place of the long file, which is before paragraph `at`. */
interface Spot {
  readonly at: number;
  readonly items: Item[];
  /** Where in the text of the long file: in the element where something came in, else in the outermost. */
  from: number;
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
  readonly beside: readonly LineBeside[];
  /** The ends of its sections that a change took out. */
  readonly ends?: readonly SectionOut[] | undefined;
}
export type PasteOutcome =
  | {
      readonly ok: true;
      readonly doc: OpenDocument;
      readonly bytes: Uint8Array;
      readonly stands: Standing;
      /** How many lines name a number that is another one now, of the cut, where `now` shows the older one, and beside it. */
      readonly renewed: { readonly inside: number; readonly outside: number };
      /** The edits have marks of comments, bookmarks or moves in them, or took such out: only then can one be without its other half. */
      readonly marked: boolean;
      /** A comment stays on other lines that the small file has no more. */
      readonly left: boolean;
      /** The words of each header and footer that went with the end of a section, and that no page shows any more. */
      readonly unshown: readonly string[];
      /** How many sections are back without a header or footer that they had, since it is out of the file. */
      readonly bare: number;
      /** The small file as it is now, where a line has its own paragraph id again there too; null where none was given another. */
      readonly small: Uint8Array | null;
    }
  /**
   * "places": it does not stand where it says; `words`: those that would be lost, or stand there though nobody wrote them,
   * in their order; `misplaced`: those of a line that would stand before one that it stands after in the small file.
   */
  | { readonly ok: false; readonly why: "places" | { readonly words: readonly string[] } | { readonly misplaced: readonly string[] } | PackageRefusal };

/**
 * `long`: the file the cut was made of; `small`: the cut as it was made, which `stood` so there; `now`: the cut as it is now;
 * `stamp`: whose tracked changes the numbers are that lines name otherwise after it, null where they are none; `theirs`:
 * what somebody made of the small file, which `now` has with what the whole one says.
 */
export function pasteCut(long: OpenDocument, small: OpenDocument, stood: Standing, now: OpenDocument, stamp: TurnStamp | null = null, theirs?: OpenDocument): PasteOutcome {
  const carry = new Carry(long, small, stood, now);
  const main = mainDocumentPart(long);
  const parts = packageParts(now).flatMap(({ name }) => {
    const part = carry.partOf(name);
    const [c, n, j] = [namedOf(small, name), namedOf(long, part), namedOf(now, name)];
    return n === undefined || j === undefined || isStray(long, part, j) ? [] : [{ name, part, c, n, j, root: j.name[j.t.root] ?? "" }];
  });
  const [stories, texts] = [new Map<PartName, Story>(), new Map(packageParts(long).flatMap((p) => (p.xml === null ? [] : [[p.name, p.xml.text] as const])))];
  const remarked = remarkedIn(small, now, long, (id) => carry.id("comment", id));
  for (const { name, part, c, n, j, root } of parts) {
    if (c === undefined || !(part === main || /^w:(?:hdr|ftr)$/u.test(root))) continue;
    const story = new Story({ part, name, c, n, j, brings: namedOf(theirs ?? now, name) }, stood.blocks.filter((p) => p.part === part), part === main ? stood : { sections: [] }, carry, relationshipsOf(long, part));
    if (!story.sync()) return { ok: false, why: "places" };
    texts.set(part, story.write({ ...remarked, taken: story.takenOff(remarked.taken) }));
    const words = story.wordsOff();
    if (words.length > 0) return { ok: false, why: { words } };
    stories.set(part, story);
  }
  // A note is there while its mark is, and a comment while its own is, which can be in a note.
  const marks = new Remarks([...texts.values()], long);
  for (const x of parts) if (NOTES.test(x.root)) texts.set(x.part, listed(x, carry, marks, new Set()));
  const remarks = new Remarks([...texts.values()], long);
  // A comment without a mark in the text is none.
  const unmarked = new Set(
    [...readDocument(now).comments.values()].flatMap((c) => (remarks.has("comment", carry.id("comment", c.id)) ? [] : [`comment ${c.id}`, `para ${c.paraId}`, `durable ${c.durableId?.toUpperCase() ?? ""}`])),
  );
  for (const x of parts) if (LISTS.test(x.root) && !NOTES.test(x.root)) listed(x, carry, remarks, unmarked);
  for (const { name } of packageParts(now)) others(long, small, now, name, carry);
  // A part with a comment in it leads to the comments: LibreOffice opens no file in which a note's does not.
  const comments = relationshipsOf(now, mainDocumentPart(now)).find((x) => relTypeIs(x.type, "comments"));
  for (const { part, j } of parts)
    if (part !== main && comments?.part != null && placesOf(j, "w:commentReference").length > 0 && !relationshipsOf(long, part).some((x) => relTypeIs(x.type, "comments")))
      carry.fill.link(part, { type: comments.type, part: carry.partOf(comments.part) });
  for (const { cut, of } of remarked.again) {
    // From now on it is that comment, by all its ids.
    const [is, there] = [readDocument(now).comments.get(cut), readDocument(long).comments.get(of)];
    if (is === undefined || there === undefined || !remarks.has("comment", of)) continue;
    carry.is("comment", cut, of);
    if (is.paraId !== "" && there.paraId !== "") carry.is("para", is.paraId, there.paraId);
    if (is.durableId != null && there.durableId != null) carry.is("durable", is.durableId, there.durableId);
  }
  const made = carry.finish();
  if (!made.ok) return { ok: false, why: made.refusal };
  const { doc: laid } = withoutLostLinks(long, made.doc);
  // What comes or goes gives the lines after it other numbers, which references and captions name in all the file.
  const rewritten = [...stories.values()].flatMap((s) => s.rewritten());
  const marked = [...stories.values()].some((s) => s.touchesMarks(remarked));
  const doc = renumbers(long, now, rewritten) ? recounted({ now: long, theirs: now, stamp }, laid) : laid;
  const [blocks, before] = [[...stories].flatMap(([, story]) => story.places()), [...stories].flatMap(([, story]) => story.beside(stood.beside))];
  const misplaced = blocks.find((b, k) => b.count > 0 && blocks.slice(0, k).some((x) => x.part === b.part && x.count > 0 && x.cutAt < b.cutAt && x.at + x.count > b.at));
  if (misplaced !== undefined) return { ok: false, why: { misplaced: wordsAmong(namedOf(laid, misplaced.part), misplaced.at) } };
  const own = new Set(blocks.flatMap((b) => range(b.at, b.at + b.count).map((at) => `${b.part} ${at}`)));
  const apart = doc === laid ? [] : packageParts(doc).flatMap(({ name }) => linesApart(namedOf(laid, name), namedOf(doc, name)).map((at) => `${name} ${at}`));
  const inside = apart.filter((x) => own.has(x)).length;
  const beside = doc === laid ? before : before.map((x) => ({ ...x, words: wordsAt(namedOf(doc, x.part), x.at) ?? x.words }));
  for (const { part, n, j, root } of parts) {
    if (!NOTES.test(root) || !stood.blocks.some((b) => b.part === part)) continue;
    const now = namedOf(doc, part) ?? n;
    const own = notesIn(part, j, now, carry);
    blocks.push(...own);
    beside.push(...besideOf(now, part, own));
  }
  const sections = stories.get(main)?.sectionsIn(namedOf(doc, main), blocks) ?? stood.sections;
  const ends = stories.get(main)?.ends() ?? stood.ends ?? [];
  const named = [...stories.values()].flatMap((s) => s.named());
  const again = named.length === 0 ? null : replaceParts(now, named);
  const finished = wordRecorded(doc);
  return { ok: true, doc: finished, bytes: savePackage(finished), stands: { blocks, lists: carry.others(), sections, renamed: carry.renamed(), beside, ...(ends.length === 0 ? {} : { ends }) }, renewed: { inside, outside: apart.length - inside }, marked, unshown: unshownIn(long, main, namedOf(long, main), namedOf(doc, main)), bare: stories.get(main)?.bare() ?? 0, left: [...stories.values()].some((s) => s.leaves(remarked.taken)), small: again?.ok === true ? savePackage(again.doc) : null };
}

const namedOf = (doc: OpenDocument, name: string): Named | undefined => {
  const xml = packagePart(doc, name)?.xml;
  return xml === null || xml === undefined ? undefined : nameElements(xml.tokens);
};
const endOf = (n: Named, el: number): number => n.t.pair[el] ?? el;
const HOLDERS: ReadonlySet<string> = new Set(["w:body", "w:hdr", "w:ftr", "w:tbl", "w:tr", "w:tc", "w:sdt", "w:sdtContent", "w:customXml"]);

/** Text for a range of the story in the long file, and how the number of its paragraphs changes with it. */
interface Edit extends XmlSplice {
  readonly went: number;
  readonly came: number;
  /** The element of the long file that goes. */
  readonly gone?: number;
  /** The words of the paragraphs that stood here and are out: of one that goes, and of a place where nothing is written. */
  readonly out?: readonly string[];
}
/**
 * A block of the small file as it is now, and where it stands in the long file's text; `edit`: of one that came, the number
 * of the edit that writes it, since `write` makes edits anew.
 */
interface Stand {
  readonly el: number;
  readonly from: number;
  readonly edit: number | null;
  /** The key of the line that an empty one was. */
  readonly was?: string | undefined;
  readonly shown?: boolean;
}

interface Parts {
  /** The part in the long file, and what the small one calls it. */
  readonly part: PartName;
  readonly name: PartName;
  /** Its elements in the small file as it was, in the long one, and in the small one now. */
  readonly c: Named;
  readonly n: Named;
  readonly j: Named;
  /** In the file that somebody made of the small one, before it was joined with what the whole one has. */
  readonly brings?: Named | undefined;
}

class Story {
  private edits: Edit[] = [];
  private readonly stands: Stand[] = [];
  /** By element of the small file as it was: the one it is in the long file. */
  private readonly there = new Map<number, number>();
  private readonly units = new Set<number>();
  /** The units that the small file has still, changed or not, with words where they had some. */
  private readonly stay = new Set<number>();
  /** Those that go, or whose words do. */
  private readonly went = new Set<number>();
  /** By the properties of a section as the small file has it now: those it had, by their element. */
  private readonly sects: ReadonlyMap<number, number>;
  private readonly sections: Standing["sections"];
  /** The ends of sections that are out of the long file, and those of the small file now that come back, by their properties. */
  private readonly out: SectionOut[];
  private readonly back = new Map<number, { readonly had: SectionOut; readonly text: string; readonly lacks: boolean; readonly at: number | null }>();
  /** Whether it stands where it says. */
  private stood = true;
  /** The lines that are only shown, by their elements in the long file. */
  private readonly shown = new Set<number>();
  /** What the empty lines were whose words were deleted in the cut, by their elements in the long file. */
  private readonly emptied = new Map<number, string>();
  /** The lines of the file that somebody handed in, where they are those of the small file now, in its order; else null. */
  private sameLines: readonly number[] | null | undefined;
  /** Where the small file gets other paragraph ids. */
  private readonly ids: XmlSplice[] = [];
  /** Where in the long file something was taken out before, in order. */
  private readonly spots: readonly Spot[];
  private readonly part: PartName;
  private readonly name: PartName;
  private readonly c: Named;
  private readonly n: Named;
  private readonly j: Named;
  private readonly brings: Named | undefined;
  private brought: ReadonlyMap<string, readonly string[]> | null = null;
  private readonly carry: Carry;
  private readonly root: Root;
  private readonly fields: ReturnType<typeof longFields>;
  private readonly more: string;

  /** `sections`: which of the long file's each section of the cut was; `rels`: what the part leads to there. */
  constructor({ part, name, c, n, j, brings }: Parts, blocks: readonly Block[], { sections, ends = [] }: Pick<Standing, "sections" | "ends">, carry: Carry, rels: readonly Relationship[]) {
    this.part = part;
    this.name = name;
    this.sections = sections;
    this.c = c;
    this.n = n;
    this.j = j;
    this.brings = brings;
    this.carry = carry;
    this.root = new Root(n);
    this.fields = longFields(n);
    this.more = this.root.admit(j);
    this.sects = sectionsPaired(c, j);
    this.out = [...ends];
    for (const sect of this.out.length === 0 ? [] : sectionProps(j)) {
      const p = holderOf(j, sect);
      const key = p < 0 || this.sects.has(sect) ? undefined : this.wordsIn(p)[0];
      if (key === undefined) continue;
      const its = this.out.findIndex(({ line, beside }) => beside !== true && (isLine(line, key, "id") || (isLine(line, key, "words") && !(isBlankKey(key) && idIn(line) !== null))));
      const k = its >= 0 || wordsOf(j, p) !== "" ? its : this.out.findIndex((x) => x.beside === true && this.lineOf(x) >= 0);
      const had = this.out[k];
      const back = had === undefined ? null : asBefore(n, rels, had.section, j, sect);
      if (had === undefined || back === null) continue;
      this.out.splice(k, 1);
      this.back.set(sect, { had, ...back, at: had.beside === true ? this.lineOf(had) : null });
    }
    const top = topOf(n);
    this.spots = blocks
      .flatMap((b) => (b.count > 0 ? [] : [{ at: b.at, items: (b.gone ?? []).map((words) => ({ words, els: [] })), from: this.offsetOf(b.at, top) ?? endIn(n, top) }]))
      .sort((a, b) => a.at - b.at);
    for (const { at, cutAt, count, gone, shown } of blocks) {
      if (shown === true) this.shown.add(paragraphAt(n, at));
      if (count === 1 && gone?.[0] !== undefined) this.emptied.set(paragraphAt(n, at), gone[0]);
      // The struck paragraphs or rows of a block stand beside the one it is of.
      for (let k = 0; k < count;) {
        const [mine, its] = [blocksFrom(c, paragraphAt(c, cutAt + k), count - k), blocksFrom(n, paragraphAt(n, at + k), count - k)];
        // The outermost that both have there: a table with one row in the cut is that row in a longer one.
        const b = its.findLast((x) => mine.some((y) => c.name[y] === n.name[x] && paragraphsIn(c, y) === paragraphsIn(n, x))) ?? -1;
        const a = mine.findLast((y) => c.name[y] === n.name[b] && paragraphsIn(c, y) === paragraphsIn(n, b)) ?? -1;
        // Where the cut says it stands, its lines do.
        if (a < 0 || b < 0 || wordsOf(c, a) !== wordsOf(n, b)) {
          this.stood = false;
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
    // The controls round it are the same in both.
    for (let [a, b] = [this.c.t.parent[own] ?? -1, this.n.t.parent[el] ?? -1]; a >= 0 && b >= 0 && !this.there.has(a); [a, b] = [this.c.t.parent[a] ?? -1, this.n.t.parent[b] ?? -1])
      this.there.set(a, b);
  }

  /** Every change of the small file as edits of the long one; false where it does not stand there. */
  sync(): boolean {
    const { c, n, j } = this;
    if (this.stood) this.holder(topOf(c), topOf(j), topOf(n), false);
    if (!this.stood) return false;
    for (const spot of this.spots) this.settle(spot);
    for (const [now, was] of this.sects) {
      const own = this.sectionThere(was);
      // One in a paragraph of the file is written with it.
      if (own < 0 || this.there.has(holderOf(c, was)) || markupOf(c, was) === markupOf(j, now)) continue;
      this.edits.push({ ...elementRange(n.t, own), text: sectionOf(c, was, j, now, n, own), went: 0, came: 0 });
    }
    this.headsOn();
    return true;
  }

  /**
   * The headers and footers of a section whose end goes, which the cut did not show, go on with the section after it, as in
   * Word: nobody asked for these to go. That one has them no more by itself when the end is back.
   */
  private headsOn(): void {
    const { c, n } = this;
    const stay = new Set(this.sects.values());
    const out = new Map(
      sectionProps(c).flatMap((sect) => {
        const own = holderOf(c, sect) < 0 || stay.has(sect) ? -1 : this.sectionThere(sect);
        return own < 0 ? [] : [[own, sect] as const];
      }),
    );
    const isOwn = (sect: number): boolean => { const p = holderOf(c, sect); return ![...this.units].some((unit) => unit <= p && p <= endOf(c, unit)); };
    // In a paragraph of the cut's own, of a line that the cut has not: that line stays.
    for (const [own, sect] of out) if (isOwn(sect)) this.edits.push({ ...elementRange(n.t, own), text: "", went: 0, came: 0 });
    // One that the cut showed is out where the small file has it no more.
    const wasShown = (ref: number): boolean => referencesOf(c, out.get(n.t.parent[ref] ?? -1) ?? -1).some((x) => kindOf(c, x) === kindOf(n, ref));
    const on = new Map([...goingOn(n, new Set(out.keys()))].map(([sect, refs]) => [sect, refs.filter((ref) => !wasShown(ref))] as const).filter(([, refs]) => refs.length > 0));
    for (const [sect, refs] of on) this.inSection(sect, refs.map((ref) => markupOf(n, ref)).join(""), true);
    for (const [own, sect] of out) {
      const next = sectionProps(n).find((s) => s > own && !out.has(s)) ?? -1;
      const went = referencesOf(n, own).filter((ref) => on.get(next)?.includes(ref) === true).map((ref) => kindOf(n, ref));
      const beside = isOwn(sect) || undefined;
      if (beside === true || markupOf(n, own) !== markupOf(c, sect)) this.out.push({ line: keyAt(n, paragraphsBefore(n)[holderOf(n, own)] ?? 0), section: markupOf(n, own), on: went, ...(beside === true ? { beside } : {}) });
    }
    for (const { had, text } of this.back.values()) {
      const at = this.edits.find((e) => e.text.includes(text))?.to ?? n.t.source.length;
      const next = sectionProps(n).find((s) => (n.t.start[s] ?? 0) >= at);
      for (const ref of next === undefined ? [] : referencesOf(n, next)) if (had.on.includes(kindOf(n, ref)) && had.section.includes(markupOf(n, ref))) this.inSection(next ?? -1, markupOf(n, ref), false);
    }
  }

  /** A reference put first into the properties of a section of the long file, or taken out of them: where an edit writes these anew, in what it writes. */
  private inSection(sect: number, xml: string, comes: boolean): void {
    const { n } = this;
    const at = n.t.start[sect] ?? 0;
    const over = this.edits.findIndex((e) => e.from <= at && at < e.to);
    const k = over < 0 || SECTION.test(this.edits[over]?.text ?? "") ? over : this.edits.findIndex((e) => e.text.includes(markupOf(n, sect)));
    const edit = this.edits[k];
    if (edit !== undefined) {
      const text = comes ? edit.text.replace(SECTION, (tag, name: string) => (tag.endsWith("/>") ? `${tag.slice(0, -2)}>${xml}</${name}>` : `${tag}${xml}`)) : edit.text.replace(xml, "");
      this.edits[k] = { ...edit, text };
    } else if (over < 0 && comes) this.edits.push({ ...first(n, sect, xml), went: 0, came: 0 });
    else if (over < 0) {
      const from = at + markupOf(n, sect).indexOf(xml);
      this.edits.push({ from, to: from + xml.length, text: "", went: 0, came: 0 });
    }
  }

  /** How many sections are back without a header or footer that they had. */
  bare(): number {
    return [...this.back.values()].filter((x) => x.lacks).length;
  }

  /** The ends of sections that are out of the long file now. */
  ends(): readonly SectionOut[] {
    return this.out;
  }

  /** The line of the long file whose section's end is out, and that ends none now; -1 for none. */
  private lineOf({ line }: SectionOut): number {
    const keys = keysOf(this.n);
    const at = [(key: string) => isLine(line, key, "id"), (key: string) => !isBlankKey(key) && isLine(line, key, "words")].map((is) => keys.findIndex(is)).find((k) => k >= 0) ?? -1;
    const p = at < 0 ? -1 : paragraphAt(this.n, at);
    return p < 0 || sectOf(this.n, p) >= 0 ? -1 : p;
  }

  /** The properties in the long file of a section that the cut had; -1 for one of the cut's own. */
  private sectionThere(was: number): number {
    return sectionProps(this.n)[this.sections[sectionProps(this.c).indexOf(was)] ?? -1] ?? -1;
  }

  /** The children of an element that holds blocks. `whole`: the cut has all of it, so each child has its own place. */
  private holder(c: number, j: number, n: number, whole: boolean): void {
    // A mark between two lines of the cut says nothing of which line is which.
    const lines = (x: Named, el: number): number[] => (whole ? children(x, el) : children(x, el).filter((k) => !BETWEEN.test(x.name[k] ?? "")));
    const [cs, js, ns] = [lines(this.c, c), lines(this.j, j), whole ? children(this.n, n) : []];
    // The body's last section properties are those of some section of the file.
    const at = new Map(cs.map((el, k) => [el, whole ? (ns[k] ?? -1) : (this.there.get(el) ?? (this.c.name[el] === "w:sectPr" ? -1 : this.propertyAt(el, n)))] as const));
    const ownOf = ({ was }: Pair): number => (was === null ? -1 : (at.get(was) ?? -1));
    const idOf = { was: (el: number) => attr(this.c, el, "w14", "paraId")?.toUpperCase() ?? null, now: (el: number) => this.idBrought(el, js) };
    const parted = whole ? { pairs: aligned(this.c, cs, this.j, js), fronts: new Map<number, number>(), blanks: new Set<number>() } : partsOf(this.c, cs, this.j, js, idOf);
    const pairs = whole ? parted.pairs : this.inEmptied(parted.pairs, ownOf).flatMap((one) => this.apart(one, ownOf(one)));
    if (!whole) for (const p of pairs) if (p.was !== null && this.units.has(p.was) && (p.now === null || (wordsOf(this.j, p.now) === "" && wordsOf(this.c, p.was) !== ""))) this.went.add(p.was);
    /** The offset at which the next line begins that both have; one that goes is no border. */
    const nextFrom = (k: number): number => {
      const next = pairs.slice(k + 1).find((p) => p.was !== null && p.now !== null && ownOf(p) >= 0 && isBlock(this.c, p.was));
      return next === undefined ? endIn(this.n, n) : (this.n.t.start[ownOf(next)] ?? 0);
    };
    // Whether the cut has a line of the whole file here still.
    const alone = !pairs.some((p) => p.now !== null && ownOf(p) >= 0 && p.was !== null && isBlock(this.c, p.was));
    let before: number | null = null;
    // Where the last line ends that both have.
    let from = 0;
    // What came in last, where it stands among what was taken out before.
    let last: Placed | null = null;
    // The same, whatever went since: nothing that comes after it stands before it.
    let reached: Placed | null = null;
    const pending: number[] = [];
    for (const [k, one] of pairs.entries()) {
      const pair = one.same && one.now !== null && this.carry.leadsElsewhere(this.name, this.j, one.now) ? { ...one, same: false } : one;
      const own = ownOf(pair);
      if (own >= 0) {
        this.child(pair, own, whole);
        // The properties of a control of which the cut has some blocks stand far from these.
        if (!whole && pair.was !== null && !isBlock(this.c, pair.was)) continue;
        for (const el of pending.splice(0)) this.insert(el, whole ? (this.n.t.start[own] ?? 0) : this.outside(el, this.n.t.start[own] ?? 0, n, -1), whole);
        [before, last] = [this.n.t.start[endOf(this.n, own) + 1] ?? this.n.t.source.length, null];
        if (pair.now !== null) [from, reached] = [before, null];
        continue;
      }
      if (pair.was !== null && !pair.same && isBlock(this.c, pair.was) && wordsOf(this.c, pair.was) !== "") this.stood = false;
      const { now } = pair;
      if (now === null || pair.same) continue;
      // A row or a cell can come to have properties; nothing else that is no block comes in by itself.
      if (!isBlock(this.j, now)) {
        if (whole && pair.was === null && PROPERTIES.has(this.j.name[now] ?? "")) pending.push(now);
        continue;
      }
      // A block of the cut's own stands nowhere: what was typed into it is new.
      if (pair.was !== null && (wordsOf(this.j, now) === "" || wordsOf(this.c, pair.was) !== "")) continue;
      if (!whole && (this.isOwnMark(now) || this.endsBeside(now))) continue;
      const front = at.get(parted.fronts.get(now) ?? -1);
      const place: Placed | null = whole ? null : parted.blanks.has(now) ? last : this.placeOf(now, from, nextFrom(k), n, front === undefined ? last : null, reached, alone);
      if (place !== null) {
        place.item.els.push(now);
        [last, reached] = [place, place];
      } else if (front !== undefined && reached !== null && reached.spot.from === this.n.t.start[front]) {
        // A line that came back right before that one stands before this one.
        reached.item.els.push(now);
      } else if (front !== undefined && pending.length === 0) this.insert(now, this.outside(now, this.n.t.start[front] ?? 0, n, -1), whole);
      else if (before === null) pending.push(now);
      else this.insert(now, whole ? before : this.outside(now, before, n, 1), whole);
    }
    for (const el of pending) this.insert(el, endIn(this.n, n), whole);
  }

  /** Whether a blank paragraph is the end of a section that comes back to a line which the cut has not: it goes there. */
  private endsBeside(el: number): boolean {
    const { j, n } = this;
    const back = this.back.get(sectOf(j, el));
    if (back === undefined || back.at === null) return false;
    const pPr = child(n, back.at, "w:pPr");
    const { el: named } = markupAt(n, back.at).w;
    const put = pPr < 0 ? [first(n, back.at, `<${named("pPr")}>${back.text}</${named("pPr")}>`)] : placed(n, pPr, children(n, pPr), [{ name: "w:sectPr", xml: back.text }], ["w:sectPr", "w:pPrChange"]);
    for (const splice of put) this.edits.push({ ...splice, went: 0, came: 0 });
    return true;
  }

  /**
   * Word's id of a line in the file that somebody handed in: a join can give it that of another, in whose row it came. The
   * lines of the two files are the same where nobody else changed any; else its words tell.
   */
  private idBrought(el: number, lines: readonly number[]): string | null {
    const { j, brings } = this;
    if (j.name[el] !== "w:p") return null;
    if (this.sameLines === undefined) {
      const theirs = brings === undefined ? [] : children(brings, topOf(brings)).filter((k) => !BETWEEN.test(brings.name[k] ?? ""));
      this.sameLines = brings !== undefined && theirs.length === lines.length && lines.every((x, k) => wordsOf(j, x) === wordsOf(brings, theirs[k] ?? -1)) ? theirs : null;
    }
    const [own, k] = [this.sameLines, lines.indexOf(el)];
    if (own !== null && brings !== undefined) return attr(brings, own[k] ?? -1, "w14", "paraId")?.toUpperCase() ?? null;
    return idIn(this.wordsIn(el)[0] ?? "");
  }

  /** Whether a blank paragraph is the one that a cut has for the mark of a comment, which reaches beyond its lines. */
  private isOwnMark(el: number): boolean {
    const { c, n: long, j, brings } = this;
    if (brings === undefined || !isBlank(j, el, true)) return false;
    const lineBefore = (n: Named, at: number): string => {
      const line = children(n, topOf(n)).findLast((x) => x < at && isBlock(n, x) && wordsOf(n, x) !== "");
      return line === undefined ? "" : wordsOf(n, line);
    };
    // One on a line of the cut, or that nobody had before, came into this paragraph with Enter.
    const isBeyond = (id: string | undefined): boolean =>
      ["w:commentRangeStart", "w:commentRangeEnd", "w:commentReference"].some((name) => placesOf(long, name).some((at) => attr(long, at, "w", "id") === id)) &&
      !placesOf(c, "w:commentReference").some((at) => attr(c, at, "w", "id") === id && [...this.units].some((unit) => unit < at && at < endOf(c, unit)));
    return placesOf(brings, "w:commentReference").some((mark) => {
      if (!isBeyond(attr(brings, mark, "w", "id"))) return false;
      const p = children(brings, topOf(brings)).find((x) => x < mark && mark < endOf(brings, x)) ?? -1;
      return p >= 0 && isBlank(brings, p, true) && lineBefore(brings, p) === lineBefore(j, el);
    });
  }

  /**
   * An empty line of the cut, and several that come in: those that have a place of their own among what was taken out go
   * there, and the one that has none is what was written in the empty line.
   */
  private inEmptied(pairs: readonly Pair[], ownOf: (pair: Pair) => number): Pair[] {
    const out = [...pairs];
    const hasPlace = (el: number | null): boolean => {
      const words = el === null ? [] : this.wordsIn(el);
      return words.length > 0 && !words.every(isBlankKey) && this.spots.some((s) => itemAt(s, words, null, SURE) >= 0);
    };
    for (const [k, p] of out.entries()) {
      if (p.was === null || p.same || ownOf(p) < 0 || !isBlank(this.c, p.was, true) || p.now === null || this.wasLine(ownOf(p), this.wordsIn(p.now))) continue;
      const isBeside = (q: Pair): boolean => q.was === null && q.now !== null && isBlock(this.j, q.now) && !hasPlace(q.now) && wordsOf(this.j, q.now) !== "";
      const next = out.findIndex((q, i) => i > k && q.was !== null && ownOf(q) >= 0);
      const last = out.findLastIndex((q, i) => i < k && q.was !== null && ownOf(q) >= 0);
      const isHere = (q: Pair, i: number): boolean => i > last && (next < 0 || i < next) && q.was === null && q.now !== null;
      const its = out.findIndex((q, i) => isHere(q, i) && this.wasLine(ownOf(p), this.wordsIn(q.now ?? -1)));
      const at = its >= 0 || !hasPlace(p.now) ? its : out.findIndex((q, i) => isHere(q, i) && isBeside(q));
      const other = out[at];
      if (other === undefined) continue;
      out[k] = { was: null, now: p.now, same: false };
      out[at] = { was: p.was, now: other.now, same: false };
    }
    return out;
  }

  /** Whether an empty line of the long file is one that these are the words of, deleted in the cut before. */
  private wasLine(own: number, words: readonly string[]): boolean {
    const [key, first] = [this.emptied.get(own), words[0]];
    return key !== undefined && first !== undefined && words.length === 1 && (isLine(key, first, "id") || isLine(key, first, "words") || isLine(key, first, "likeness"));
  }

  /** A line that was taken out before and comes back in the row of another that goes: no change of that one. */
  private apart(pair: Pair, own: number): Pair[] {
    const { was, now } = pair;
    if (was === null || now === null || own < 0 || pair.same || !isBlock(this.j, now)) return [pair];
    const words = this.wordsIn(now);
    const [old, text] = [wordsOf(this.c, was), wordsOf(this.j, now)];
    if (old === text || this.wasLine(own, words)) return [pair];
    if (isLine(keyAt(this.c, paragraphsBefore(this.c)[was] ?? 0), words[0] ?? "", "id")) return [pair];
    // One that is like the line in whose row it stands is that one, changed; what stands in an empty line is typed there.
    const ways: readonly LineBy[] = old.trim() === "" || alike(old, text) >= 0.5 ? SURE : [...SURE, "likeness"];
    const spot = words.every(isBlankKey) ? undefined : this.spots.find((s) => itemAt(s, words, null, ways) >= 0);
    if (spot === undefined) return [pair];
    const [goes, comes] = [{ was, now: null, same: false }, { was: null, now, same: false }];
    return spot.from <= (this.n.t.start[own] ?? 0) ? [comes, goes] : [goes, comes];
  }

  /**
   * The key of each paragraph of a block of the small file now, as a place keeps it; with the id that it has in the file that
   * brings it, since a join can give it that of the line in whose row it came.
   */
  private wordsIn(el: number): string[] {
    const first = paragraphsBefore(this.j)[el] ?? 0;
    this.brought ??= Map.groupBy(this.brings === undefined ? [] : keysOf(this.brings), (key) => key.split(" ")[0] ?? "");
    return range(first, first + paragraphsIn(this.j, el)).map((at) => {
      const key = keyAt(this.j, at);
      const its = isBlankKey(key) ? undefined : this.brought?.get(key.split(" ")[0] ?? "");
      return its?.length === 1 ? (its[0] ?? key) : key;
    });
  }

  /**
   * Where a block that comes in stands among what was taken out between two offsets: where it stood itself; else right after
   * what came in before it. Only where the cut has no line beside it (`alone`) is it at the first place at which nothing is
   * yet. Null for one that stands beside a line of the cut.
   */
  private placeOf(el: number, from: number, to: number, holder: number, last: Placed | null, reached: Placed | null, alone: boolean): Placed | null {
    const words = this.wordsIn(el);
    const some = this.spots.flatMap((spot) => {
      const offset = this.offsetOf(spot.at, holder);
      return offset === null || offset < from || offset > to ? [] : [{ spot, offset }];
    });
    for (const { spot, offset, ways } of [SURE, ["likeness"] as const].flatMap((ways) => some.map((x) => ({ ...x, ways })))) {
      const k = itemAt(spot, words, reached?.spot === spot ? reached.item : null, ways);
      const item = spot.items[k];
      if (item === undefined) continue;
      // What was taken out at several times is in no order that the small file's lines would have to follow: theirs goes first.
      if (reached !== null && (spot.at < reached.spot.at || (spot === reached.spot && k < spot.items.indexOf(reached.item)))) {
        spot.items.splice(k, words.length);
        return last;
      }
      spot.from = offset;
      // The other paragraphs of a table are back with it.
      spot.items.splice(k + 1, words.length - 1);
      return { spot, item };
    }
    if (last !== null || !alone) return last;
    const free = some.find(({ spot }) => spot.items.length === 0 || spot.items.some((x) => x.words !== null && x.els.length === 0));
    if (free === undefined) return null;
    const item: Item = { words: null, els: [] };
    free.spot.from = free.offset;
    free.spot.items.splice(Math.max(0, free.spot.items.findIndex((x) => x.els.length === 0)), 0, item);
    return { spot: free.spot, item };
  }

  /**
   * Where a block goes that stands beside a line of a long field, as a table of contents, and not in the field: before (-1)
   * all of it or after (1), as in the small file, since what is in it goes when a program works it out anew.
   */
  private outside(el: number, at: number, holder: number, by: 1 | -1): number {
    const { n, j } = this;
    const field = this.fields.find(({ from, to }) => (n.t.start[from] ?? 0) < at && at <= (n.t.start[to] ?? 0));
    if (field === undefined || longFields(j).some(({ from, to }) => from <= el && el <= to)) return at;
    let block = by < 0 ? field.from : field.to;
    while (block >= 0 && n.t.parent[block] !== holder) block = n.t.parent[block] ?? -1;
    return block < 0 ? at : (n.t.start[by < 0 ? block : endOf(n, block) + 1] ?? at);
  }

  /** What comes in at a place, and the places of what is still out before, between and after it. */
  private settle({ items, from }: Spot): void {
    let at = from;
    let out: string[] = [];
    const leave = (): void => {
      if (out.length > 0) this.edits.push({ from: at, to: at, text: "", went: 0, came: 0, out });
      out = [];
    };
    for (const { words, els } of items) {
      if (els.length === 0 && words !== null) out.push(words);
      if (els.length > 0) leave();
      for (const [k, el] of els.entries()) at = this.putBack(el, at, k === 0 && words !== null ? idIn(words) : null);
    }
    leave();
  }

  /** A property of a control that the cut has in part, in the long file. */
  private propertyAt(el: number, holder: number): number {
    const name = this.c.name[el] ?? "";
    return name.endsWith("Pr") ? child(this.n, holder, name) : -1;
  }

  /** Where in the text of an element of the long file the place before a paragraph is; null where it is in another. */
  private offsetOf(at: number, holder: number): number | null {
    const { n } = this;
    const inHolder = (number: number): number => {
      let el = paragraphAt(n, number);
      while (el >= 0 && n.t.parent[el] !== holder) el = n.t.parent[el] ?? -1;
      return el;
    };
    const [after, before] = [inHolder(at), inHolder(at - 1)];
    if (after < 0 && before < 0) return null;
    return after >= 0 ? (n.t.start[after] ?? 0) : (n.t.start[endOf(n, before) + 1] ?? 0);
  }

  /** What was taken out comes back where it stood, under the id that it had. Gives the place after it. */
  private putBack(el: number, spot: number, id: string | null): number {
    const { n, j } = this;
    // It ends what began before it, whose end stayed where it stood.
    let at = spot;
    for (let ends = openEnds(j, el); ends > 0; ends--) {
      const end = n.t.start.lastIndexOf(at) - 1;
      const mark = n.t.pair[end] !== undefined && (n.t.pair[end] ?? -1) >= 0 ? (n.t.pair[end] ?? end) : end;
      if (!/^w:bookmarkEnd$/u.test(n.name[Math.min(mark, end)] ?? "")) break;
      at = n.t.start[Math.min(mark, end)] ?? at;
    }
    this.insert(el, at, false, id);
    return at < spot ? at : spot;
  }

  private child({ was, now, same }: Pair, own: number, whole: boolean): void {
    if (was === null) return;
    const inside = whole || this.units.has(was);
    if (now !== null && this.units.has(was) && !this.went.has(was)) this.stay.add(was);
    if (now === null) {
      // With a control of which the cut had a part, that part goes; all of it, where nothing is left.
      const held = [...this.there].flatMap(([unit, el]) => (this.units.has(unit) && was < unit && unit < endOf(this.c, was) ? [el] : []));
      if (inside || blocksIn(this.n, own).every((b) => held.includes(b))) this.replace(own, null, "", !whole);
      else for (const el of held) this.replace(el, null, "", !whole);
      return;
    }
    const name = this.c.name[was] ?? "";
    // What the cut had whole stands whole in the long file, whatever changed in it.
    if (inside && !whole) this.stands.push({ el: now, from: this.n.t.start[own] ?? 0, edit: null, shown: this.shown.has(own), ...(isBlank(this.j, now, true) ? { was: isBlank(this.c, was, true) ? this.emptied.get(own) : keyAt(this.n, paragraphsBefore(this.n)[own] ?? 0) } : {}) });
    if (HOLDERS.has(name) && !(same && inside)) this.holder(was, now, own, inside);
    else if (same) return;
    else this.replace(own, now, this.carry.text(this.name, this.j, now, this.kept(was, now, own)));
  }

  /** What the cut wrote its own way among a paragraph's properties, its list or its section's, as the long file has it. */
  private kept(was: number, now: number, own: number): XmlSplice[] {
    const { c, j, n, brings } = this;
    if (c.name[was] !== "w:p") return [];
    const [a, b, d] = [child(c, was, "w:pPr"), child(j, now, "w:pPr"), child(n, own, "w:pPr")];
    const out: XmlSplice[] = [];
    for (const name of ["w:numPr", "w:ind"]) {
      const [x, y, z] = [child(c, a, name), child(j, b, name), child(n, d, name)];
      const [had, has, there] = [x < 0 ? "" : markupOf(c, x), y < 0 ? "" : markupOf(j, y), z < 0 ? "" : markupOf(n, z)];
      if (had === there || y < 0) continue;
      if (has === had) out.push({ ...elementRange(j.t, y), text: there });
    }
    const first = j.t.start[b < 0 ? now + 1 : endOf(j, b) + 1] ?? 0;
    const last = j.t.start[endOf(j, now)] ?? 0;
    const inWas = (at: number): boolean => was < at && at < endOf(c, was);
    // A comment that begins here and whose mark goes with another line begins here still.
    for (const start of placesOf(c, "w:commentRangeStart")) if (inWas(start) && this.isLeft(attr(c, start, "w", "id"))) out.push({ from: first, to: first, text: this.carry.text(this.name, c, start) });
    // One whose mark alone came with the words is on them as in the file that brings them.
    for (const mark of placesOf(j, "w:commentReference")) {
      const id = attr(j, mark, "w", "id");
      const has = (n: Named, name: string): number | undefined => placesOf(n, name).find((at) => attr(n, at, "w", "id") === id);
      if (!(now < mark && mark < endOf(j, now)) || brings === undefined || wordsOf(j, now) === "" || ["w:commentRangeStart", "w:commentRangeEnd"].some((name) => has(j, name) !== undefined)) continue;
      const [from, to] = [has(brings, "w:commentRangeStart"), has(brings, "w:commentRangeEnd")];
      if (from === undefined || to === undefined || !placesOf(brings, "w:t").some((at) => from < at && at < to)) continue;
      const end = j.t.start[j.t.parent[mark] ?? mark] ?? last;
      out.push({ from: first, to: first, text: markupOf(brings, from) }, { from: end, to: end, text: markupOf(brings, to) });
    }
    // So does a bookmark that no line has any more, as when nothing is left of this one's words, and one that the long file
    // has here and the cut between its lines.
    for (const [name, at] of [["w:bookmarkStart", first], ["w:bookmarkEnd", last]] as const) {
      const had = placesOf(c, name);
      const here = had.filter(inWas).map((mark) => ({ id: this.markOf(c, mark), text: () => this.carry.text(this.name, c, mark) }));
      const there = placesOf(n, name).flatMap((mark) => (own < mark && mark < endOf(n, own) ? [{ id: attr(n, mark, "w", "id") ?? "", text: () => markupOf(n, mark) }] : []));
      const known = new Set(had.map((mark) => this.markOf(c, mark)));
      for (const { id, text } of [...here, ...there.filter((x) => known.has(x.id) && !here.some((y) => y.id === x.id))]) if (!this.isInLines(name, id)) out.push({ from: at, to: at, text: text() });
    }
    return [...out, ...this.sectionIn(now)];
  }

  /** The number of a mark of the small file in the long one. */
  private markOf(n: Named, mark: number): string {
    return this.carry.id("mark", attr(n, mark, "w", "id") ?? "");
  }

  /** Whether a line of the small file now has the mark with this number in the long one. */
  private isInLines(name: string, id: string): boolean {
    return placesOf(this.j, name).some((mark) => isInLine(this.j, mark) && this.markOf(this.j, mark) === id);
  }

  /** Whether a comment is gone from the small file since the line with its mark went. */
  private isLeft(id: string | undefined): boolean {
    const { c, j } = this;
    const mark = placesOf(c, "w:commentReference").find((at) => attr(c, at, "w", "id") === id);
    return mark !== undefined && [...this.went].some((el) => el < mark && mark < endOf(c, el)) && !placesOf(j, "w:commentReference").some((at) => attr(j, at, "w", "id") === id);
  }

  /**
   * The section properties a paragraph holds now, as the long file has them: a break can come to stand in a paragraph
   * beside the one it was in. One that the cut had in a paragraph of its own stands elsewhere in the long file.
   */
  private sectionIn(now: number): XmlSplice[] {
    const { c, j, n } = this;
    const sect = sectOf(j, now);
    const was = this.sects.get(sect);
    if (sect >= 0 && was === undefined) {
      const back = this.back.get(sect);
      return back === undefined ? [] : [{ ...elementRange(j.t, sect), text: back.text }];
    }
    if (sect < 0 || was === undefined) return [];
    const there = this.there.get(holderOf(c, was));
    const own = there === undefined ? -1 : sectOf(n, there);
    return [{ ...elementRange(j.t, sect), text: own < 0 ? "" : markupOf(c, was) === markupOf(j, sect) ? markupOf(n, own) : sectionOf(c, was, j, sect, n, own) }];
  }

  /** `kept`: what goes can come back, and its place is kept. */
  private replace(own: number, el: number | null, text: string, kept = false): void {
    const { n } = this;
    const went = paragraphsIn(n, own);
    const first = paragraphsBefore(n)[own] ?? 0;
    const out = kept && went > 0 ? { out: range(first, first + went).map((at) => this.emptied.get(paragraphAt(n, at)) ?? keyAt(n, at)) } : {};
    this.edits.push({ ...elementRange(n.t, own), text: withAttributes(text, this.more), went, came: el === null ? (text === "" ? 0 : 1) : paragraphsIn(this.j, el), ...(el === null ? { gone: own } : {}), ...out });
  }

  /** `id`: Word's id of the paragraph, which it had before and no other has. */
  private insert(el: number, at: number, whole: boolean, id: string | null = null): void {
    const { before, after } = whole ? { before: [], after: [] } : this.marksOn(el);
    const text = [...before, el, ...after].map((x) => this.carry.text(this.name, this.j, x, x === el ? [...this.sectionIn(el), ...this.withId(el, id)] : [])).join("");
    if (!whole) this.stands.push({ el, from: at, edit: this.edits.length });
    this.edits.push({ from: at, to: at, text: withAttributes(text, this.more), went: 0, came: paragraphsIn(this.j, el) });
  }

  /** Whether one of these comments, which the small file has no more, was not taken off. */
  leaves(ids: readonly string[]): boolean {
    return this.takenOff(ids).length < ids.length;
  }

  /** Which of these comments of the small file were taken off: a line they were on is there still. One that went with its lines stays on the others. */
  takenOff(ids: readonly string[]): string[] {
    const { c } = this;
    const at = (name: string, id: string): number[] => placesOf(c, name).filter((i) => attr(c, i, "w", "id") === id);
    return ids.filter((id) => {
      const marks = ["w:commentRangeStart", "w:commentRangeEnd", "w:commentReference"].flatMap((name) => at(name, id));
      const [from, to] = [Math.min(...marks), Math.max(...marks)];
      // Its mark went with the line that had it.
      if (this.isLeft(id)) return false;
      return [...this.stay].some((el) => el <= to && from <= endOf(c, el));
    });
  }

  /**
   * The splice that gives a paragraph its own id again, where a join gave it that of the line in whose row it came. The small
   * file has it too from then on: under two ids it would be two lines at the next join.
   */
  private withId(el: number, id: string | null): XmlSplice[] {
    const { j, n } = this;
    const own = id === null || j.name[el] !== "w:p" ? undefined : attributesOf(j.t, el).find((a) => a.name === "w14:paraId");
    if (own === undefined || own.raw.toUpperCase() === id || [n, j].some((x) => x.t.source.toUpperCase().includes(`W14:PARAID="${id ?? ""}"`))) return [];
    const splice = { from: own.valueStart, to: own.valueEnd, text: id ?? "" };
    this.ids.push(splice);
    return [splice];
  }

  /** The part of the small file with these ids; none where it has no such line. */
  named(): { readonly part: PartName; readonly text: string }[] {
    return this.ids.length === 0 ? [] : [{ part: this.name, text: spliceXml(this.j.t.source, this.ids) }];
  }

  /**
   * The marks beside a block that comes in, of the comments of which it is the first line, or the last: in the file that
   * brings it, for a comment that the small file had, and in the small file as it is now for one that is new to it.
   */
  private marksOn(el: number): { readonly before: readonly number[]; readonly after: readonly number[] } {
    const { c, j, brings } = this;
    const [before, after]: [number[], number[]] = [[], []];
    const find = (n: Named, name: string, id: string | undefined): number | undefined => placesOf(n, name).find((at) => attr(n, at, "w", "id") === id);
    for (const mark of placesOf(j, "w:commentReference")) {
      const id = attr(j, mark, "w", "id");
      const [start, end] = [find(j, "w:commentRangeStart", id), find(j, "w:commentRangeEnd", id)];
      const n = find(c, "w:commentReference", id) === undefined ? j : brings;
      const [from, to] = n === undefined ? [] : [find(n, "w:commentRangeStart", id), find(n, "w:commentRangeEnd", id)];
      if (n === undefined || from === undefined || to === undefined) continue;
      const on = children(n, topOf(n)).filter((x) => isBlock(n, x) && wordsOf(n, x) !== "" && x < to && from < endOf(n, x));
      const is = (x: number | undefined): boolean => x !== undefined && isLine(keyAt(n, paragraphsBefore(n)[x] ?? 0), keyAt(j, paragraphsBefore(j)[el] ?? 0), "words");
      if (is(on[0]) && start !== undefined && !(el <= start && start <= endOf(j, el))) before.push(start);
      if (is(on.at(-1)) && end !== undefined && !(el <= end && end <= endOf(j, el))) after.push(end, j.t.parent[mark] ?? mark);
    }
    return { before, after };
  }

  /** The part with the edits, which is the text it has from now on. */
  write(remarked: Remarked): string {
    const { source } = this.n.t;
    if (this.edits.every(isPlace) && remarked.taken.length + remarked.answers.length === 0) return source;
    const gone = this.edits.flatMap((e) => e.gone ?? []);
    const astray = this.astray();
    const isElsewhere = (name: string, id: string): boolean => name.startsWith("w:bookmark") && this.isInLines(name, id) && !astray.has(`${name} ${id}`);
    const fields = fieldLeft(this.n, gone);
    this.edits = this.edits.map((e) => (e.gone === undefined ? e : this.withHalves(e, marksLeft(this.n, gone, e.gone, isElsewhere), fields.get(e.gone) ?? "")));
    if (this.edits.some((e) => e.gone === undefined && /<w:bookmark(?:Start|End)\b/u.test(e.text))) {
      const real = this.edits.filter((e) => !isPlace(e));
      const [whole, rest] = [spliceXml(source, real), spliceXml(source, real.map((e) => ({ ...e, text: "" })))];
      this.edits = this.edits.map((e) => (e.gone === undefined ? { ...e, text: withoutLoneMarks(withoutMarksOf(e.text, (name, id) => hasMark(rest, name, id) || astray.has(`${name} ${id}`)), whole) } : e));
    }
    const edited = spliceXml(source, [...(this.more === "" && this.edits.every((e) => e.text === "") ? [] : this.root.splices()), ...this.edits.filter((e) => !isPlace(e))]);
    const text = this.touchesMarks(remarked) ? withMarks(edited, source, remarked) : edited;
    this.carry.fill.put({ part: this.part, text }, null);
    return text;
  }

  /**
   * The halves of bookmarks that the edits would put on the wrong side of their other half, which stays on a line that the
   * cut has not: in the small file the lines round that one are neighbours.
   */
  private astray(): ReadonlySet<string> {
    const { n } = this;
    const real = this.edits.filter((e) => !isPlace(e));
    const others = (["w:bookmarkStart", "w:bookmarkEnd"] as const).flatMap((name) => placesOf(n, name).map((el) => ({ name, id: attr(n, el, "w", "id") ?? "", at: n.t.start[el] ?? 0 }))).filter(({ at }) => !real.some((e) => e.from <= at && at < e.to));
    return new Set(real.flatMap((e) => marksOf(e.text).filter(({ name, id }) => others.some((x) => x.id === id && x.name !== name && (name === "w:bookmarkEnd" ? x.at > e.from : x.at < e.from))).map(({ name, id }) => `${name} ${id}`)));
  }

  /** The markup of the long file that the edits write anew, and what they write. */
  rewritten(): { readonly was: string; readonly now: string }[] {
    return this.edits.flatMap((e) => (isPlace(e) ? [] : [{ was: this.n.t.source.slice(e.from, e.to), now: e.text }]));
  }

  /** Whether marks of comments, bookmarks or moves came, went or were written anew. */
  touchesMarks({ taken, answers, again }: Remarked): boolean {
    return taken.length + answers.length + again.length > 0 || this.rewritten().some((e) => MARKS.test(e.was) || MARKS.test(e.now));
  }

  /** The words that the long file would lose with the edits, by how many more or fewer the small one has now; else those it would have too often. */
  wordsOff(): string[] {
    const { c, j, n } = this;
    const count = new Map<string, number>();
    const add = (text: string, by: 1 | -1): void => {
      for (const word of text.split(/\s+/u)) if (word !== "") count.set(word, (count.get(word) ?? 0) + by);
    };
    add(textOf(j.t.source), 1);
    add(textOf(c.t.source), -1);
    for (const e of this.edits) {
      add(textOf(e.text), -1);
      add(textOf(n.t.source.slice(e.from, e.to)), 1);
    }
    const off = (by: 1 | -1): string[] => [...count].flatMap(([word, times]) => (Math.sign(times) === by ? [word] : []));
    const lost = off(1);
    return lost.length > 0 ? lost : off(-1);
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
      const line = this.back.get(sect)?.at ?? null;
      if (line !== null) return all.indexOf(sectOf(now, paragraphAt(now, (paragraphsBefore(n)[line] ?? 0) + this.movedAt(n.t.start[line] ?? 0))));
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
  beside(lines: readonly LineBeside[]): LineBeside[] {
    const { n, part } = this;
    return lines.flatMap((x) => (x.part === part ? [{ ...x, at: x.at + this.movedAt(n.t.start[paragraphAt(n, x.at)] ?? 0) }] : []));
  }

  /** Where the paragraphs of the small file as it is now stand in the long one with the edits. */
  places(): Block[] {
    const { n, j } = this;
    const order = this.edits.map((edit, k) => ({ edit, k })).sort((a, b) => a.edit.from - b.edit.from || a.edit.to - b.edit.to || a.k - b.k);
    /** By the number of an edit: how many paragraphs more the long file has before it. */
    const shift: number[] = [];
    let by = 0;
    for (const { edit, k } of order) {
      shift[k] = by;
      by += edit.came - edit.went;
    }
    const starts = paragraphStarts(n);
    const numberAt = (offset: number): number => lowest(starts, offset);
    const out: Block[] = [];
    for (const { el, from, edit, was, shown } of this.stands) {
      const count = paragraphsIn(j, el);
      if (count === 0) continue;
      // What came right before a block stands before it.
      const moved = edit === null ? this.movedAt(from) : (shift[edit] ?? 0);
      out.push({ part: this.part, at: numberAt(from) + moved, cutAt: paragraphsBefore(j)[el] ?? 0, count, ...(was === undefined ? {} : { gone: [was] }), ...(shown === true ? { shown } : {}) });
    }
    // Of what goes, a paragraph may stay for a break or half of a field: the place is before it.
    const places = order.flatMap(({ edit: e, k }) => (e.out === undefined ? [] : [{ at: numberAt(e.from) + (shift[k] ?? 0), out: e.out }]));
    const blocks = [...out];
    for (const [at, all] of Map.groupBy(places, (p) => p.at)) {
      const cutAt = Math.max(0, ...blocks.filter((b) => b.at + b.count <= at).map((b) => b.cutAt + b.count));
      out.push({ part: this.part, at, cutAt, count: 0, gone: all.flatMap((p) => p.out) });
    }
    return out.sort((a, b) => a.cutAt - b.cutAt || a.count - b.count || a.at - b.at);
  }
}

const splitWords = (text: string): string[] => text.split(/\s+/u).filter((w) => w !== "");
/** The words of a paragraph of a part. */
const wordsAmong = (n: Named | undefined, at: number): string[] => (n === undefined ? [] : splitWords(wordsOf(n, paragraphAt(n, at))));

/** Whether something of a story is in a paragraph. */
function isInLine(n: Named, at: number): boolean {
  let el = at;
  while (el >= 0 && n.name[el] !== "w:p") el = n.t.parent[el] ?? -1;
  return el >= 0;
}

/** Marks that stand between blocks. */
const BETWEEN = /^w:(?:bookmark(?:Start|End)|comment(?:Range|Reference)|(?:move(?:From|To)Range|perm|customXml(?:Ins|Del|Move)\w*Range)(?:Start|End)|proofErr)/u;
const MARKS = /<(?:[\w.-]+:)?(?:bookmark(?:Start|End)|comment(?:Range|Reference)|move(?:From|To)Range)/u;

/** The element of a part that holds its blocks. */
const topOf = (n: Named): number => (n.name[n.t.root] === "w:document" ? bodyOf(n) : n.t.root);
/** Where the last block of an element ends at the latest: before the properties of the last section, or its end. */
function endIn(n: Named, holder: number): number {
  const last = children(n, holder).at(-1) ?? -1;
  return n.t.start[n.name[last] === "w:sectPr" ? last : endOf(n, holder)] ?? n.t.source.length;
}
const PROPERTIES: ReadonlySet<string> = new Set(["w:trPr", "w:tcPr"]);
const SURE: readonly LineBy[] = ["id", "words"];
/** The start of a section's properties. */
const SECTION = /<((?:[\w.-]+:)?sectPr)(?=[\s/>])[^>]*>/u;
/** An edit that writes nothing: it says where something is out. */
const isPlace = (e: Edit): boolean => e.out !== undefined && e.gone === undefined;

/**
 * The first of what is still out at a place that these paragraphs are, after `last` where it can be; -1 for none. `ways`: how
 * it is known, the surest first.
 */
function itemAt({ items }: Spot, words: readonly string[], last: Item | null, ways: readonly LineBy[]): number {
  const is = (k: number, by: LineBy): boolean =>
    words.every((w, i) => {
      const item = items[k + i];
      // Blank lines all read alike: where they have ids, these tell.
      const says = by === "words" && isBlankKey(w) && item?.words != null && idIn(item.words) !== null ? "id" : by;
      return item !== undefined && item.words !== null && item.els.length === 0 && isLine(item.words, w, says);
    });
  const after = last === null ? -1 : items.indexOf(last);
  for (const by of ways) {
    const all = range(0, items.length).filter((k) => is(k, by));
    const found = all.find((k) => k > after) ?? all[0];
    if (found !== undefined) return found;
  }
  return -1;
}

/** Markup that shows nothing. */
const SHOWS_NOTHING: ReadonlySet<string> = new Set(["w:bookmarkStart", "w:bookmarkEnd", "w:proofErr", "w:lastRenderedPageBreak"]);
const HOLDS_WORDS: ReadonlySet<string> = new Set(["w:p", "w:r", "w:t"]);

/** The paragraph of a story that has no other block and nothing in it; else -1. `marked`: but the marks of a comment. */
export function onlyBlank(n: Named, marked = false): number {
  const [only, ...more] = children(n, topOf(n)).filter((el) => n.name[el] !== "w:sectPr" && !SHOWS_NOTHING.has(n.name[el] ?? "") && !(marked && (n.name[el] ?? "").startsWith("w:comment")));
  return only !== undefined && more.length === 0 && isBlank(n, only, marked) ? only : -1;
}

/** Whether an element is a paragraph with nothing in it, no break of a section either; `marked`: but the marks of a comment. */
export function isBlank(n: Named, el: number, marked = false): boolean {
  if (n.name[el] !== "w:p" || sectOf(n, el) >= 0 || wordsOf(n, el) !== "") return false;
  for (let i = el; i <= endOf(n, el); i++) {
    const name = n.name[i] ?? "";
    if (/^w:[pr]Pr$/u.test(name)) i = endOf(n, i);
    else if (name !== "" && !HOLDS_WORDS.has(name) && !SHOWS_NOTHING.has(name) && !(marked && name.startsWith("w:comment"))) return false;
  }
  return true;
}

/** The section's properties that a paragraph holds, or -1. */
const sectOf = (n: Named, p: number): number => child(n, child(n, p, "w:pPr"), "w:sectPr");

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

const range = (from: number, to: number): number[] => Array.from({ length: Math.max(0, to - from) }, (_, k) => from + k);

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

/** The words that markup shows or strikes, those of each paragraph apart. */
const textOf = (xml: string): string =>
  [...xml.matchAll(/<(?:[\w.-]+:)?(?:t|delText)(?:\s[^>]*)?>([^<]*)<|<\/(?:[\w.-]+:)?p>/gu)].map((m) => (m[1] === undefined ? " " : decodeAttribute(m[1]))).join("");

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
/** Whether a part of that kind lies in a file with nothing that leads to it: it is no part of what the file says. */
const isStray = (doc: OpenDocument, part: PartName, { name, t }: Named): boolean => LISTS.test(name[t.root] ?? "") && !relationshipsOf(doc, mainDocumentPart(doc)).some((r) => r.part === part);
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

/** A part whose root holds notes, comments or what is said of them, each under its id: those that changed, came or went. Gives its text. */
function listed({ part, name, c, n: held, j }: Omit<Parts, "c"> & { readonly c: Named | undefined }, carry: Carry, remarks: Remarks, unmarked: ReadonlySet<string>): string {
  const n = openRoot(held);
  const isMarked = (el: number): boolean => {
    const [ns, local, kind] = KEYS[j.name[el] ?? ""] ?? ["", "", null];
    const value = attr(j, el, ns, local) ?? "";
    return !unmarked.has(`${kind} ${kind === "comment" ? value : value.toUpperCase()}`);
  };
  const [had, there] = [byKey(c), byKey(n)];
  const has = new Map([...byKey(j)].filter(([, el]) => isMarked(el)));
  const root = new Root(n);
  const more = root.admit(j);
  const splices: XmlSplice[] = [];
  const end = n.t.start[endOf(n, n.t.root)] ?? 0;
  for (const [key, el] of has) {
    const old = had.get(key);
    if (old !== undefined && c !== undefined && markupOf(c, old) === markupOf(j, el) && !carry.leadsElsewhere(name, j, el)) continue;
    const own = old === undefined ? undefined : there.get(keyIn(j, el, carry));
    const text = withAttributes(carry.text(name, j, el), more);
    splices.push(own !== undefined ? { ...elementRange(n.t, own), text } : { from: end, to: end, text });
  }
  for (const [key, el] of had) {
    const own = has.has(key) || c === undefined ? undefined : there.get(keyIn(c, el, carry));
    if (own !== undefined && !remarks.stays(n, own)) splices.push({ ...elementRange(n.t, own), text: "" });
  }
  if (splices.length === 0) return held.t.source;
  const text = spliceXml(n.t.source, [...root.splices(), ...splices]);
  carry.fill.put({ part, text }, null);
  return text;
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
    if (packagePart(small, name) === undefined && (packagePart(long, name) === undefined || isStray(long, name, root as Named)) && related && !/^w:(?:hdr|ftr|numbering|styles)$/u.test(root?.name[root.t.root] ?? ""))
      carry.part(name, carry.text(name, root as Named, (root as Named).t.root));
    return;
  }
  const [was, is] = [partBytes(small, name), partBytes(now, name)];
  if (was?.ok !== true || is?.ok !== true || packagePart(long, carry.partOf(name)) === undefined) return;
  if (was.bytes.length !== is.bytes.length || was.bytes.some((b, k) => b !== is.bytes[k])) carry.fill.put({ part: carry.partOf(name), bytes: is.bytes }, null);
}
