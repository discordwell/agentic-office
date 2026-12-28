// A cut that was changed, back in the long file: each element of the small file that a change made another one takes its
// place there, one that came goes in beside the one it stands next to, and one that went goes. Everything else of the long
// file stays the same bytes.
import type { OpenDocument, PackageRefusal } from "@agentic-office/contracts";
import type { PartName, TurnStamp } from "@agentic-office/types";
import { markupAt } from "../constructs/xml.ts";
import type { IdKind } from "../join/ids.ts";
import { Root, withAttributes } from "../join/parts.ts";
import { recounted } from "../onto/index.ts";
import { mainDocumentPart, packagePart, packageParts, partBytes, relationshipsOf, savePackage } from "../opc/index.ts";
import { withoutLostLinks } from "../opc/link-rels.ts";
import { attr, child, children, nameElements, sectionProps, type Named } from "../wml/index.ts";
import { decodeAttribute, elementRange, spliceXml, type XmlSplice } from "../xml/index.ts";
import { aligned, markupOf, wordsOf, type Pair } from "./align.ts";
import { Carry, openRoot, type Renamed } from "./carry.ts";
import { besideOf, linesApart, wordsAt, type LineBeside } from "./found.ts";
import { fieldLeft, marksLeft, Remarks } from "./halves.ts";
import { renumbers } from "./renumbers.ts";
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
  /** Of one with none: the words of each paragraph that stood there, as a LineBeside keeps them. */
  readonly gone?: readonly string[];
}
/** What was taken out at one place of the long file: before which paragraph it stood, and its paragraphs' words. */
interface Spot {
  readonly at: number;
  readonly gone: readonly string[];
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
}
export type PasteOutcome =
  | {
      readonly ok: true;
      readonly doc: OpenDocument;
      readonly bytes: Uint8Array;
      readonly stands: Standing;
      /** How many lines name a number that is another one now, of the cut, where `now` shows the older one, and beside it. */
      readonly renewed: { readonly inside: number; readonly outside: number };
    }
  /** "places": it does not stand where it says; `words`: those that would be lost, or stand there though nobody wrote them, in their order. */
  | { readonly ok: false; readonly why: "places" | { readonly words: readonly string[] } | PackageRefusal };

/**
 * `long`: the file the cut was made of; `small`: the cut as it was made, which `stood` so there; `now`: the cut as it is now;
 * `stamp`: whose tracked changes the numbers are that lines name otherwise after it, null where they are none.
 */
export function pasteCut(long: OpenDocument, small: OpenDocument, stood: Standing, now: OpenDocument, stamp: TurnStamp | null = null): PasteOutcome {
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
    if (!story.sync()) return { ok: false, why: "places" };
    texts.set(part, story.write());
    const words = story.wordsOff();
    if (words.length > 0) return { ok: false, why: { words } };
    stories.set(part, story);
  }
  const remarks = new Remarks([...texts.values()], long);
  for (const x of parts) if (LISTS.test(x.root)) listed(x, carry, remarks);
  for (const { name } of packageParts(now)) others(long, small, now, name, carry);
  const made = carry.finish();
  if (!made.ok) return { ok: false, why: made.refusal };
  const { doc: laid } = withoutLostLinks(long, made.doc);
  // What comes or goes gives the lines after it other numbers, which references and captions name in all the file.
  const doc = renumbers(long, now, [...stories.values()].flatMap((s) => s.rewritten())) ? recounted({ now: long, theirs: now, stamp }, laid) : laid;
  const [blocks, before] = [[...stories].flatMap(([, story]) => story.places()), [...stories].flatMap(([, story]) => story.beside(stood.beside))];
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
  return { ok: true, doc, bytes: savePackage(doc), stands: { blocks, lists: carry.others(), sections, renamed: carry.renamed(), beside }, renewed: { inside, outside: apart.length - inside } };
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
  /** The element of the long file that goes, and the number of the paragraph of the small file now that stands after it. */
  readonly gone?: number;
  readonly spot?: number;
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
  /** Whether it stands where it says. */
  private stood = true;
  /** Where in the long file something was taken out before, by the number of the paragraph that follows in the small one. */
  private readonly spots = new Map<number, readonly Spot[]>();
  /** Those at which something came back. */
  private readonly used = new Set<Spot>();
  /** The other places by the small file as it is now. */
  private readonly spotsNow: { readonly spot: Spot; readonly cutAt: number }[] = [];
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
    for (const b of blocks) if (b.count === 0) this.spots.set(b.cutAt, [...(this.spots.get(b.cutAt) ?? []), { at: b.at, gone: b.gone ?? [] }]);
    for (const { at, cutAt, count } of blocks) {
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
    const top = (x: Named): number => (x.name[x.t.root] === "w:document" ? bodyOf(x) : x.t.root);
    if (this.stood) this.holder(top(c), top(j), top(n), false);
    if (!this.stood) return false;
    for (const [now, was] of this.sects) {
      const own = this.sectionThere(was);
      // One in a paragraph of the file is written with it.
      if (own < 0 || this.there.has(holderOf(c, was)) || markupOf(c, was) === markupOf(j, now)) continue;
      this.edits.push({ ...elementRange(n.t, own), text: sectionOf(c, was, j, now, n, own), went: 0, came: 0 });
    }
    return true;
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
    // The number of the paragraph that is next in the small file, as it was and as it is now.
    let [next, nextNow] = [cs[0] ?? c + 1, js[0] ?? j + 1].map((el, k) => paragraphsBefore(k === 0 ? this.c : this.j)[el] ?? 0) as [number, number];
    // The paragraph after the last one that the long file has too: the cut's own stand nowhere there.
    let gap = next;
    const left = whole ? -1 : this.nothingLeft();
    for (const one of aligned(this.c, cs, this.j, js)) {
      const found = left >= 0 && one.now === left ? { ...one, now: null, same: false } : one;
      const pair = found.same && found.now !== null && this.carry.leadsElsewhere(this.name, this.j, found.now) ? { ...found, same: false } : found;
      const [first, here] = [next, nextNow];
      if (pair.was !== null) {
        if (!whole && pair.now !== null) this.spotsStay(first, here);
        next += paragraphsIn(this.c, pair.was);
      }
      if (pair.now !== null) nextNow += paragraphsIn(this.j, pair.now);
      const own = pair.was === null ? -1 : (at.get(pair.was) ?? -1);
      if (own >= 0) {
        gap = next;
        this.child(pair, own, whole, here);
        // The properties of a control of which the cut has some blocks stand far from these.
        if (!whole && pair.was !== null && !isBlock(this.c, pair.was)) continue;
        for (const el of pending.splice(0)) this.insert(el, this.n.t.start[own] ?? 0, whole);
        before = this.n.t.start[endOf(this.n, own) + 1] ?? this.n.t.source.length;
        continue;
      }
      if (pair.was !== null && !pair.same && isBlock(this.c, pair.was) && wordsOf(this.c, pair.was) !== "") this.stood = false;
      // A block of the cut's own stands nowhere: what was typed into it is new.
      const came = pair.now !== null && !pair.same && isBlock(this.j, pair.now) && (pair.was === null || (wordsOf(this.j, pair.now) !== "" && wordsOf(this.c, pair.was) === "")) ? pair.now : null;
      if (came === null) continue;
      const spot = whole ? null : this.spotFor(came, range(gap, first + 1), n);
      // What came with it stands right after it.
      if (spot !== null) before = this.putBack(came, spot, n);
      else if (before === null) pending.push(came);
      else this.insert(came, before, whole);
    }
    if (!whole) this.spotsStay(next, nextNow);
    const last = this.n.t.start[endOf(this.n, n)] ?? 0;
    for (const el of pending) this.insert(el, last, whole);
  }

  /**
   * The blank paragraph of the small file now where it has nothing else and the cut had: every line went, and a file has
   * one paragraph at least. Else -1, as where the cut had a blank line, which this one is, or the long file has no other.
   */
  private nothingLeft(): number {
    const { c, j, n } = this;
    const only = onlyBlank(j);
    const had = only < 0 ? [] : [...this.units];
    const stood = had.reduce((sum, el) => sum + paragraphsIn(c, el), 0);
    return stood > 0 && paragraphsIn(n, n.t.root) > stood && !had.some((el) => isBlank(c, el, true)) ? only : -1;
  }

  /** A property of a control that the cut has in part, in the long file. */
  private propertyAt(el: number, holder: number): number {
    const name = this.c.name[el] ?? "";
    return name.endsWith("Pr") ? child(this.n, holder, name) : -1;
  }

  /**
   * Where something that comes back stood, among what was taken out before these paragraphs of the small file: by its
   * words, or else the first place at which nothing came back yet. Null where there is none in this element of the long file.
   */
  private spotFor(el: number, before: readonly number[], holder: number): Spot | null {
    const all = before.flatMap((k) => this.spots.get(k) ?? []).filter((s) => this.offsetOf(s, holder) !== null);
    const first = paragraphsBefore(this.j)[el] ?? 0;
    const words = range(first, first + paragraphsIn(this.j, el)).map((at) => wordsAt(this.j, at) ?? "");
    return all.find((s) => words.some((w) => w !== "" && s.gone.includes(w))) ?? all.find((s) => !this.used.has(s)) ?? null;
  }

  /** Where in the text of an element of the long file a place is; null where it is in another. */
  private offsetOf({ at }: Spot, holder: number): number | null {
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

  /** The places before a paragraph of the small file: before the same one now, where nothing comes back there. */
  private spotsStay(was: number, now: number): void {
    for (const spot of this.spots.get(was) ?? []) this.spotsNow.push({ spot, cutAt: now });
  }

  /** What was taken out comes back where it stood. Gives the place after it. */
  private putBack(el: number, place: Spot, holder: number): number {
    this.used.add(place);
    const spot = this.offsetOf(place, holder) ?? 0;
    const { n, j } = this;
    const left = this.leftFor(el, spot);
    if (left < 0) {
      this.insert(el, spot, false);
      return spot;
    }
    const [own, there] = [sectOf(j, el), sectOf(n, left)];
    const text = this.carry.text(this.name, j, el, [{ ...elementRange(j.t, own), text: markupOf(n, there) }]);
    const edit = { ...elementRange(n.t, left), text: withAttributes(text, this.more), went: 1, came: 1 };
    this.edits.push(edit);
    this.stands.push({ el, from: edit.from, edit });
    return edit.to;
  }

  /** The paragraph that stayed for the break of one that comes back (see breakLeft): it has no more than a section's properties, and those say all that the cut had of them. */
  private leftFor(el: number, spot: number): number {
    const { n, j } = this;
    const at = lowest(paragraphStarts(n), spot);
    const p = paragraphAt(n, at);
    const [own, there] = [j.name[el] === "w:p" ? sectOf(j, el) : -1, p < 0 ? -1 : sectOf(n, p)];
    if (own < 0 || there < 0 || n.t.start[p] !== spot || children(n, p).length > 1) return -1;
    const says = (x: Named, sect: number): string[] => children(x, sect).flatMap((k) => (/^w:(?:foot|end)notePr$/u.test(x.name[k] ?? "") ? [] : [markupOf(x, k)]));
    const [had, has] = [says(j, own), says(n, there)];
    return has.length > had.length && had.every((s) => has.includes(s)) ? p : -1;
  }

  private child({ was, now, same }: Pair, own: number, whole: boolean, spot: number): void {
    if (was === null) return;
    const inside = whole || this.units.has(was);
    if (now === null) {
      // With a control of which the cut had a part, that part goes; all of it, where nothing is left.
      const held = [...this.there].flatMap(([unit, el]) => (this.units.has(unit) && was < unit && unit < endOf(this.c, was) ? [el] : []));
      if (inside || blocksIn(this.n, own).every((b) => held.includes(b))) this.replace(own, null, this.breakLeft(was), spot);
      else for (const el of held) this.replace(el, null, "", spot);
      return;
    }
    const name = this.c.name[was] ?? "";
    // What the cut had whole stands whole in the long file, whatever changed in it.
    if (inside && !whole) this.stands.push({ el: now, from: this.n.t.start[own] ?? 0, edit: null });
    if (HOLDERS.has(name) && !(same && inside)) this.holder(was, now, own, inside);
    else if (same) return;
    else this.replace(own, now, this.carry.text(this.name, this.j, now, this.kept(was, now, own)));
  }

  /**
   * The paragraph left where one with a section break goes, whose section has headers or the like that the cut did not
   * show: nobody asked for these to go. "" where the break goes too, or stands in another paragraph now.
   */
  private breakLeft(was: number): string {
    const sect = sectOf(this.c, was);
    if (this.c.name[was] !== "w:p" || sect < 0 || [...this.sects.values()].includes(sect)) return "";
    const there = sectOf(this.n, this.there.get(was) ?? -1);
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
    const sect = sectOf(j, now);
    const was = this.sects.get(sect);
    if (sect < 0 || was === undefined) return [];
    const there = this.there.get(holderOf(c, was));
    const own = there === undefined ? -1 : sectOf(n, there);
    return [{ ...elementRange(j.t, sect), text: own < 0 ? "" : markupOf(c, was) === markupOf(j, sect) ? markupOf(n, own) : sectionOf(c, was, j, sect, n, own) }];
  }

  private replace(own: number, el: number | null, text: string, spot?: number): void {
    this.edits.push({ ...elementRange(this.n.t, own), text: withAttributes(text, this.more), went: paragraphsIn(this.n, own), came: el === null ? (text === "" ? 0 : 1) : paragraphsIn(this.j, el), ...(el === null ? { gone: own } : {}), ...(spot === undefined ? {} : { spot }) });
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

  /** The markup of the long file that the edits write anew, and what they write. */
  rewritten(): { readonly was: string; readonly now: string }[] {
    return this.edits.map((e) => ({ was: this.n.t.source.slice(e.from, e.to), now: e.text }));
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
    // Of what goes, a paragraph may stay for a break or half of a field: the place is before it.
    const words = (from: number, count: number): string[] => range(from, from + count).map((at) => wordsAt(n, at) ?? "");
    const gone = [
      ...order.flatMap((e) => (e.spot !== undefined ? [{ at: numberAt(e.from) + (shift.get(e) ?? 0), cutAt: e.spot, gone: words(numberAt(e.from), e.went) }] : [])),
      ...this.spotsNow.filter(({ spot }) => !this.used.has(spot)).map(({ spot: { at, gone }, cutAt }) => ({ at: at + this.movedAt(n.t.start[paragraphAt(n, at)] ?? n.t.source.length), cutAt, gone })),
    ];
    for (const all of Map.groupBy(gone, (g) => `${g.cutAt} ${g.at}`).values()) for (const { at, cutAt } of all.slice(0, 1)) out.push({ part: this.part, at, cutAt, count: 0, gone: [...new Set(all.flatMap((g) => g.gone))] });
    return out.sort((a, b) => a.cutAt - b.cutAt || a.count - b.count || a.at - b.at);
  }
}

/** Markup that shows nothing. */
const SHOWS_NOTHING: ReadonlySet<string> = new Set(["w:bookmarkStart", "w:bookmarkEnd", "w:proofErr", "w:lastRenderedPageBreak"]);
const HOLDS_WORDS: ReadonlySet<string> = new Set(["w:p", "w:r", "w:t"]);

/** The paragraph of a body that has no other block and nothing in it; else -1. */
function onlyBlank(n: Named): number {
  if (n.name[n.t.root] !== "w:document") return -1;
  const [only, ...more] = children(n, bodyOf(n)).filter((el) => n.name[el] !== "w:sectPr" && !SHOWS_NOTHING.has(n.name[el] ?? ""));
  return only !== undefined && more.length === 0 && isBlank(n, only) ? only : -1;
}

/** Whether an element is a paragraph with nothing in it, no break of a section either; `marked`: but the marks of a comment. */
function isBlank(n: Named, el: number, marked = false): boolean {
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
    if (old !== undefined && c !== undefined && markupOf(c, old) === markupOf(j, el) && !carry.leadsElsewhere(name, j, el)) continue;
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
