// The blocks of one part in three versions made one: paragraphs, tables, rows, cells, content controls. What `theirs`
// put in goes after what it stands after there, what it took out goes, what it moved is moved with all that `now` did to
// it, and a block that both have is made one from the inside. Where one side took out what the other changed, that is
// a clash. `now`'s markup is written in only where something changes.
import { atOnce, type Steps } from "@agentic-office/contracts/turns";
import { paraOf } from "../bring/atoms.ts";
import type { PartName, TurnStamp } from "@agentic-office/types";
import { heaviest, pairLines, type Item } from "../compare/pair-lines.ts";
import { keyOf, turnsOf, type Turn } from "../compare/look.ts";
import { canonical } from "../compare/format.ts";
import type { Wrap } from "../bring/atoms.ts";
import { relationshipsOf } from "../opc/index.ts";
import { attr, child, children, namedPart, otherForm, placesOf, sectionProps } from "../wml/index.ts";
import { decodeAttribute, decodeText, elementRange, spliceXml, textContent, TOKEN, type XmlSplice } from "../xml/index.ts";
import type { Carrying } from "./carry.ts";
import { emptied, fitting, type Column } from "./columns.ts";
import { heldIn, namesIn, openedAs, sameControls } from "./controls.ts";
import { DECIDED, markedWith, mergedParagraph, paragraphLike, pendingEnd, recordedPara, type Asking, type MergedLine } from "./paragraph.ts";
import { decidedIn, elementsOf, insert, patched, propsIn, withProp, wrapped, type Kind, type Prop } from "./props.ts";
import { kindred } from "./shared.ts";
import type { Side } from "./side.ts";
import { takenLines } from "./taken.ts";
import { elements, movedHalf, struck, written } from "./tracked.ts";
import { movesMarked } from "../revisions/write/index.ts";

/** Which element of `base` is which of the others, for the lines a compare paired; `lines`: all that are lines. */
export interface Kin {
  readonly theirs: ReadonlyMap<number, number>;
  readonly now: ReadonlyMap<number, number>;
  readonly lines: { readonly base: ReadonlySet<number>; readonly theirs: ReadonlySet<number>; readonly now: ReadonlySet<number> };
  readonly touched: Touched;
}
/** The lines that `theirs` changed, by their elements: any other is passed over. */
export interface Touched {
  readonly base: ReadonlySet<number>;
  readonly theirs: ReadonlySet<number>;
}
/** The changes asked for: the elements of the lines they are on, and the revisions they are; null for all. */
export interface Only {
  readonly base: ReadonlySet<number>;
  readonly theirs: ReadonlySet<number>;
  readonly revisions: ReadonlySet<string>;
  /** The text boxes, each of which has a line of its own beside its paragraph's, by an element in it. */
  readonly boxes: { readonly base: ReadonlySet<number>; readonly theirs: ReadonlySet<number> };
}
export interface Met {
  readonly base: number | null;
  readonly theirs: number | null;
  readonly now: number | null;
  /** Whose stands, where that is no matter of what the caller prefers. */
  readonly stands?: "now" | "theirs";
  /** Of a clash over what stands on each page: the part of it in each version, null in one that has none. */
  readonly head?: { readonly base: string | null; readonly theirs: string | null; readonly now: string | null };
  /** The other paragraphs of a clash over several. */
  readonly more?: readonly { readonly base: number | null; readonly theirs: number | null; readonly now: number | null }[];
}
export interface Wishes {
  readonly prefer: "now" | "theirs";
  readonly stamp: TurnStamp | null;
  readonly habit: (t: Turn) => boolean;
  /** `theirs` was written whole by another program, which draws objects by markup of its own. */
  readonly anew: boolean;
  readonly only: Only | null;
  readonly shifted: ReadonlySet<string>;
  /** `theirs` or `base` has a tracked change in this part. */
  readonly revised: boolean;
  /** The elements of this part of `theirs` that hold a mark of a comment that is brought. */
  readonly remarked: ReadonlySet<number>;
  /** The elements of this part of `theirs` and of `now` that hold a mark of what was said there since `base`. */
  readonly newer: { readonly theirs: ReadonlySet<number>; readonly now: ReadonlySet<number> };
  /** An element of `theirs` comes back whole, which `now` took out. */
  readonly back: (el: number) => void;
  /** The markup of a block of `theirs` that comes over whole, with the marks on it of comments that `now` has too. */
  readonly whole: (made: () => string) => string;
  /** The markup of a block of `now` that stands twice, struck where it was and put in elsewhere: the comments on it are others there. */
  readonly again: (xml: string) => string;
  /** The comments that `theirs` and `now` both have, by their numbers in each. */
  readonly both: ReadonlyMap<string, string>;
  /** A comment of `theirs` stands where a line taken as it is has it. */
  readonly keeps: (id: string) => void;
  /** By the part of a page head in each version, the part it is in `base`; `only`: those asked for, null for all. */
  readonly heads: { readonly theirs: ReadonlyMap<string, string>; readonly now: ReadonlyMap<string, string>; readonly only: ReadonlySet<string> | null };
}

/** The blocks of one container in all three versions, and which is which. */
interface Kids {
  readonly B: readonly number[];
  readonly T: readonly number[];
  readonly N: readonly number[];
  readonly toT: ReadonlyMap<number, number>;
  readonly toN: ReadonlyMap<number, number>;
  readonly fromT: ReadonlyMap<number, number>;
  readonly fromN: ReadonlyMap<number, number>;
}
/** What a pending change did to the end of a paragraph. */
const MARKED = /^<w:p\b[^>]*>\s*<w:pPr>(?:(?!<\/w:pPr>).)*?<w:rPr>\s*(<w:(?:ins|del|moveFrom|moveTo)\b)/su;
/** Whether the end of a paragraph waits as put in: rejected, the paragraph goes into the next one. */
const isPutIn = (xml: string): boolean => /^<w:(?:ins|moveTo)$/u.test(MARKED.exec(xml)?.[1] ?? "");
/** What one did to a row. */
const MARKED_ROW = /^<w:tr\b[^>]*>\s*(?:<w:tblPrEx\b.*?<\/w:tblPrEx>\s*)?<w:trPr>(?:(?!<\/w:trPr>).)*?(<w:(?:ins|del)\b)/su;
/** Two new lines at one place are one line, further on in one file, where they share more than this of the longer one's words. */
const ONE_LINE = 0.6;
/** So many words somebody can have written to the rest of a line that was cut, for it to be known however short it is. */
const MORE = 3;
/** A line that shares so many of its words with one that went stands in its place. */
const KIN = 0.3;
/** New lines by lines that went are held against each other up to so many. */
const MOST = 2500;
/** What a line weighs beside its letters where some keep their order and others moved (compare/pair-lines.ts). */
const A_LINE = 5;
/** So many letters tell that one paragraph holds the end of another. */
const TELLS = 8;
/** What a pending change put in. */
const PUT_IN = /<w:(ins|moveTo)\b[^>]*[^/]>.*?<\/w:\1>/gsu;
/** A paragraph that waits to be moved. */
const MOVED = /<w:move(?:From|To)\b/u;
/** So many paragraphs to each side of a new one are looked at for one with its look. */
const NEAR = 6;
const BLOCKS: ReadonlySet<string> = new Set(["w:p", "w:tbl", "w:tr", "w:tc", "w:sdt", "w:gridCol", "w:customXml"]);
/** What says nothing: also that the blanks at both ends of some words stay, where there are none. */
const NOISE = /\s(?:w:rsid\w*|w14:(?:paraId|textId))="[^"]*"|\sxml:space="preserve"(?=>(?:[^\s<](?:[^<]*[^\s<])?)?<)|<w:(?:proofErr|lastRenderedPageBreak)\b[^>]*>/gu;
const quiet = (xml: string): string => xml.replace(NOISE, "");
/** Halves of ranges that may begin in one block and end in another. */
const RANGES = /<w:(bookmark|commentRange|moveFromRange|moveToRange|perm)(Start|End)\b[^>]*\sw:id="([^"]*)"[^>]*>/gu;

/** A bookmark that goes from a line of `now` to one of `theirs`, with its numbers in both. */
interface Handed {
  readonly from: number;
  readonly to: number;
  readonly id: string;
  readonly idThere: string;
}
/** The bookmarks that begin and end in one line, by their names, with the words between. */
function bookmarksWhole({ n }: Side): Map<string, { readonly line: number; readonly id: string; readonly words: string }> {
  const out = new Map<string, { readonly line: number; readonly id: string; readonly words: string }>();
  for (const start of placesOf(n, "w:bookmarkStart")) {
    const [name, id] = [attr(n, start, "w", "name") ?? "", attr(n, start, "w", "id") ?? ""];
    let line = start;
    while (line >= 0 && n.name[line] !== "w:p") line = n.t.parent[line] ?? -1;
    let words = "";
    let i = start;
    const last = line < 0 ? -1 : (n.t.pair[line] ?? line);
    for (; i <= last && !(n.name[i] === "w:bookmarkEnd" && attr(n, i, "w", "id") === id); i++) if (n.name[i] === "w:t") words += textContent(n.t, i);
    if (i <= last && name !== "_GoBack") out.set(name, { line, id, words });
  }
  return out;
}
/** The lines of a stretch in `base`, in `theirs` and in `now`. */
type Lines = readonly [base: readonly number[], theirs: readonly number[], now: readonly number[]];

export class Blocks {
  readonly clashes: Met[] = [];
  /** What came over that Word keeps no tracked change of, where the rest is tracked. */
  readonly untracked: Set<string> = new Set();
  readonly splices: XmlSplice[] = [];
  /** Blocks came, went or moved, or words that a bookmark names changed: a reference can show another number or text. */
  renumbers = false;
  /** The paragraphs of `base` that were made one with others, or parted, as one stretch of text. */
  readonly together: Set<number> = new Set();
  readonly #b: Side;
  readonly #t: Side;
  readonly #n: Side;
  readonly #kin: Kin;
  readonly #carry: Carrying;
  readonly #ask: Wishes;

  constructor(base: Side, theirs: Side, now: Side, kin: Kin, carry: Carrying, ask: Wishes) {
    [this.#b, this.#t, this.#n, this.#kin, this.#carry, this.#ask] = [base, theirs, now, kin, carry, ask];
    const round = (s: Side, touched: ReadonlySet<number>): Set<number> => {
      const out = new Set<number>();
      for (const el of touched) for (let at = el; at >= 0 && !out.has(at); at = s.n.t.parent[at] ?? -1) out.add(at);
      return out;
    };
    // A section that shows another page head than it did is told by the head's lines, and not by the one that ends it.
    this.#ending = new Set(
      sectionProps(theirs.n).flatMap((sect) => {
        const y = theirs.n.t.parent[theirs.n.t.parent[sect] ?? -1] ?? -1;
        const [x] = theirs.n.name[y] === "w:p" ? this.#before(y) : [];
        const was = x === undefined ? -1 : child(base.n, child(base.n, x, "w:pPr"), "w:sectPr");
        return was >= 0 && this.#headTurns(this.#headsOf(base, was), this.#headsOf(theirs, sect)).length > 0 ? [y] : [];
      }),
    );
    // A line without words that ends a section is no line of its own to a compare, which tells of its section alone.
    const blank = (s: Side): number[] =>
      sectionProps(s.n).flatMap((sect) => {
        const p = s.n.t.parent[s.n.t.parent[sect] ?? -1] ?? -1;
        return s.n.name[p] === "w:p" && this.#words(s, p, true) === "\u0002" ? [p] : [];
      });
    const known = new Set(kin.theirs.values());
    const isOther = (x: number | undefined, y: number | undefined): boolean => x === undefined || y === undefined || quiet(base.source(x)) !== quiet(theirs.source(y));
    this.#blank = {
      base: new Set(blank(base).filter((x) => isOther(x, kin.theirs.get(x)))),
      theirs: new Set(blank(theirs).filter((y) => !known.has(y) || isOther(this.#before(y)[0], y))),
    };
    this.#closings = ask.only === null ? this.#closingsOf() : [];
    const moved = this.#closings.filter((c) => c.goes === "theirs" && c.base !== null);
    this.#holds = {
      base: round(base, new Set([...kin.touched.base, ...this.#blank.base, ...moved.flatMap((c) => c.base?.el ?? [])])),
      theirs: round(theirs, new Set([...kin.touched.theirs, ...this.#ending, ...this.#blank.theirs, ...moved.flatMap((c) => c.theirs?.el ?? [])])),
    };
  }
  /** The ends of sections in the text of the three files. */
  readonly #closings: readonly Closing[];
  /**
   * Which end of a section is which, and whose place it has: that of `theirs` where `theirs` alone has it in another line
   * than it was, and else that of `now`, with a clash where both have, each in its own.
   */
  #closingsOf(): Closing[] {
    const [b, t, n] = [this.#b, this.#t, this.#n];
    const ends = (s: Side): End[] => sectionProps(s.n).flatMap((sect) => ((el) => (s.n.name[el] === "w:p" ? [{ el, sect }] : []))(s.n.t.parent[s.n.t.parent[sect] ?? -1] ?? -1));
    const [B, T, N] = [ends(b), ends(t), ends(n)];
    /** As many are the same ones; of others, those with the same pages. */
    const pairs = (s: Side, some: readonly End[]): (End | null)[] => {
      const left = [...some];
      return B.map((x, k) => (some.length === B.length ? (some[k] ?? null) : ((at) => (at < 0 ? null : (left.splice(0, at + 1).at(-1) ?? null)))(left.findIndex((y) => canonical(b.n, x.sect) === canonical(s.n, y.sect)))));
    };
    const [toT, toN] = [pairs(t, T), pairs(n, N)];
    const { theirs, now } = this.#kin;
    const known = B.map((x, k): Closing => {
      const [y, z] = [toT[k] ?? null, toN[k] ?? null];
      const [isT, isN] = [y === null || theirs.get(x.el) !== y.el, z === null || now.get(x.el) !== z.el];
      const isOne = y !== null && z !== null && this.#words(t, y.el) === this.#words(n, z.el) && this.#words(t, y.el) !== "\u0002";
      if (isT && isN && !isOne && !(y === null && z === null)) this.clashes.push({ base: x.el, theirs: y?.el ?? null, now: z?.el ?? null, stands: "now" });
      return { base: x, theirs: y, now: z, goes: isT && !isN ? "theirs" : "now", stays: !isT && !isN };
    });
    const isNew = (s: Side, y: End): boolean => !N.some((z) => !toN.includes(z) && canonical(n.n, z.sect) === canonical(s.n, y.sect));
    return [
      ...known,
      ...T.flatMap((y): Closing[] => (toT.includes(y) || !isNew(t, y) ? [] : [{ base: null, theirs: y, now: null, goes: "theirs", stays: false }])),
      ...N.flatMap((z): Closing[] => (toN.includes(z) ? [] : [{ base: null, theirs: null, now: z, goes: "now", stays: false }])),
    ];
  }
  readonly #pages = new Map<Closing, string>();
  /** The properties of a section that stands, as markup, with what `theirs` did to its pages. */
  #pagesOf(c: Closing): string {
    const had = this.#pages.get(c);
    if (had !== undefined) return had;
    const { base, theirs, now } = c;
    const pages = base === null || theirs === null || now === null ? null : this.section(base.sect, theirs.sect, now.sect, true);
    if (pages !== null || c.goes === "theirs") this.untracked.add("the pages of a section");
    const made = pages ?? (now !== null ? this.#n.source(now.sect) : theirs === null ? "" : this.#carry.element(this.#t.n, this.#t.story.part, theirs.sect, this.#n.story.part));
    this.#pages.set(c, made);
    return made;
  }
  /** The end of a section that a line of `theirs`, or one of `now`, has in the file; null for none. */
  #endOf(side: "theirs" | "now", el: number): string | null {
    const c = this.#closings.find((x) => x.goes === side && x[side]?.el === el);
    if (c === undefined) return null;
    this.#placed.add(c);
    return this.#pagesOf(c);
  }
  readonly #placed = new Set<Closing>();
  /** By the end of a section that left its line of `now` for one of `theirs`, how it comes back there. */
  readonly #backs = new Map<Closing, (sect: string) => void>();
  /** A line of `now` loses the end of its section to one of `theirs`. */
  #leaves(z: number, back: (sect: string) => void): void {
    const c = this.#closings.find((x) => x.goes === "theirs" && x.now?.el === z);
    if (c !== undefined) this.#backs.set(c, back);
  }
  /** No section goes without a word: one whose line of `theirs` did not come into the file stays where `now` has it. */
  keepSections(): void {
    for (const [c, back] of this.#backs) {
      if (this.#placed.has(c) || c.theirs === null) continue;
      back(this.#pagesOf(c));
      this.clashes.push({ base: c.base?.el ?? null, theirs: c.theirs.el, now: c.now?.el ?? null, stands: "now" });
    }
  }
  /** Writes a splice that was made anew. */
  #instead(was: XmlSplice, text: string): void {
    const k = this.splices.indexOf(was);
    if (k >= 0) this.splices[k] = { ...was, text };
  }
  /** The lines without words that end a section and are otherwise than in the other file, or not there. */
  readonly #blank: Touched;
  /** The paragraphs of `theirs` that end a section with another page head than it had. */
  readonly #ending: ReadonlySet<number>;
  /** The lines that changed, and all that such a line stands in: the row round a table in a cell. */
  readonly #holds: Touched;

  #asked(b: number | null, t: number | null, whole: boolean): boolean {
    const { only } = this.#ask;
    const has = (some: ReadonlySet<number>, s: Side, el: number): boolean => some.has(el) || (s.n.name[el] === "w:sdt" && some.has(this.#paraIn(s, el)));
    return whole || only === null || (b !== null && has(only.base, this.#b, b)) || (t !== null && has(only.theirs, this.#t, t));
  }
  /** A control round one paragraph has that one's line: its paragraph; the control itself where it holds more. */
  #paraIn(s: Side, el: number): number {
    const last = s.n.t.pair[el] ?? el;
    const paras: number[] = [];
    for (let i = el; i <= last && paras.length < 2; i++) if (s.n.name[i] === "w:p") paras.push(i);
    return paras.length === 1 ? (paras[0] ?? el) : el;
  }
  /** Whether a line that only one file has is one that a compare tells: what a program built anew is passed over. */
  #told(side: "base" | "theirs", el: number): boolean {
    return !this.#kin.lines[side].has(el) || this.#kin.touched[side].has(el) || this.#blank[side].has(el);
  }
  /** The name that Word gives a paragraph or a row; empty for none. */
  #name(s: Side, el: number): string {
    return attr(s.n, el, "w14", "paraId") ?? "";
  }
  /** What a block reads: its words, and its objects by what they are. `struck`: with what pending changes strike. */
  #words(s: Side, el: number, struck = false): string {
    return this.#text(s.source(el), struck);
  }
  #text(xml: string, struck = false): string {
    // A sign can be written as itself or by its name or its number.
    return decodeText(quiet(xml)
      .replace(/>\s*\n\s*</gu, "><")
      .replace(struck ? /<w:(?:instrText|delInstrText)\b.*?<\/w:(?:instrText|delInstrText)>/gsu : /<w:(?:del|moveFrom)\b[^>]*[^/]>.*?<\/w:(?:del|moveFrom)>|<w:instrText\b.*?<\/w:instrText>/gsu, "")
      .replace(/<\/w:p>|<w:p(?:\s[^>]*)?\/>/gu, "\u0002")
      .replace(/<w:(?:drawing|pict|object|footnoteReference|endnoteReference)\b/gu, "\u0003$&")
      .replace(/<w:tab\/>/gu, "\t")
      .replace(/<[^>]*>/gu, ""));
  }
  #same(x: Side, a: number, y: Side, b: number): boolean {
    return (this.#ask.anew || x.leads(a) === y.leads(b)) && (quiet(x.source(a)) === quiet(y.source(b)) || (this.#words(x, a) === this.#words(y, b) && heldIn(x.source(a)) === heldIn(y.source(b))));
  }

  /** Which of two containers' blocks is which: the lines as a compare paired them, the others by what they read. */
  #paired(x: Side, xs: readonly number[], y: Side, ys: readonly number[], known: ReadonlyMap<number, number>, linesY: ReadonlySet<number>): Map<number, number> {
    const out = new Map<number, number>();
    const there = new Set(ys);
    for (const a of xs) {
      const b = known.get(a);
      if (b !== undefined && there.has(b)) out.set(a, b);
    }
    // As many cells of a row are the same ones; a control is known by its id, whatever stands in it.
    const only = (s: Side, some: readonly number[], name: string): number[] => some.filter((el) => s.n.name[el] === name);
    if (out.size === 0 && xs.length === ys.length && only(x, xs, "w:tc").length === xs.length && only(y, ys, "w:tc").length === ys.length) return new Map(xs.map((a, k) => [a, ys[k] as number] as const));
    const [cx, cy] = [only(x, xs, "w:sdt").filter((a) => !out.has(a)), only(y, ys, "w:sdt").filter((b) => ![...out.values()].includes(b))];
    // A control round one paragraph is one in it to some programs.
    const names = (s: Side, el: number): string => (this.#paraIn(s, el) === el && s.n.name[el] !== "w:p" ? "" : namesIn(s.source(el)));
    for (const [p, ps, q, qs] of [[x, cx, y, only(y, ys, "w:p")], [y, cy, x, only(x, xs, "w:p")]] as const)
      for (const a of ps) {
        const [name, isX] = [names(p, a), p === x];
        const b = name === "" || name.includes("|") ? undefined : qs.find((o) => (isX ? ![...out.values()].includes(o) : !out.has(o)) && isAloneIn(q, o) && names(q, o) === name);
        if (b !== undefined && !(isX ? cy : cx).some((o) => names(q, o) === name)) out.set(isX ? a : b, isX ? b : a);
      }
    for (const [k, to] of cx.length === 0 || cy.length === 0 ? [] : sameControls(cx.map((el) => x.control(el)), cy.map((el) => y.control(el)))) out.set(cx[to] as number, cy[k] as number);
    const item = (s: Side) => (el: number, at: number): Item => ({
      at,
      kind: s.n.name[el] === "w:p" ? "text" : s.n.name[el] === "w:tr" ? "row" : s.n.name[el] === "w:tbl" ? "table" : "object",
      words: this.#words(s, el).replace(/^\u0002+$/u, "") || this.#words(s, el, true).replace(/^\u0002+$/u, "") || "\u0002",
      markup: quiet(s.source(el)),
      of: -1,
      id: attr(s.n, el, "w14", "paraId") ?? null,
      before: null,
      fields: namesIn(s.source(el)),
    });
    // A paragraph or a row that a pending change strikes whole is no line, and can be one in the other file.
    const some = (p: readonly number[], q: readonly number[], alike = false): void => {
      if (p.length === 0 || q.length === 0) return;
      const [a, b] = [p.map(item(x)), q.map(item(y))];
      for (const [i, j] of pairLines(a, b).of) if (!alike || a[i]?.words === b[j]?.words) out.set(p[i] as number, q[j] as number);
    };
    const [linesB, taken] = [this.#kin.lines.base, new Set(out.values())];
    const rest = xs.filter((a) => !out.has(a));
    const [plainX, lineX] = [rest.filter((a) => !linesB.has(a)), rest.filter((a) => linesB.has(a))];
    const free = ys.filter((b) => !taken.has(b));
    const [plainY, lineY] = [free.filter((b) => !linesY.has(b)), free.filter((b) => linesY.has(b))];
    some(plainX, plainY);
    const now = new Set(out.values());
    some(plainX.filter((a) => !out.has(a)), lineY, true);
    some(lineX, plainY.filter((b) => !now.has(b)), true);
    return this.#uncrossed(x, xs, y, ys, out);
  }
  /** Of blocks that read alike, as empty rows do, each is the one in its place: a struck one among them was not moved. */
  #uncrossed(x: Side, xs: readonly number[], y: Side, ys: readonly number[], of: Map<number, number>): Map<number, number> {
    const at = new Map(ys.map((el, k) => [el, k] as const));
    const order = xs.filter((a) => of.has(a));
    const place = (a: number): number => at.get(of.get(a) ?? -1) ?? 0;
    if (order.every((a, k) => k === 0 || place(order[k - 1] as number) < place(a))) return of;
    const reads = (s: Side, el: number): string => `${s.n.name[el] ?? ""} ${this.#words(s, el, true)}`;
    for (const some of Map.groupBy(order.filter((a) => reads(x, a) === reads(y, of.get(a) ?? -1)), (a) => reads(x, a)).values()) {
      const there = some.map((a) => of.get(a) as number).sort((p, q) => (at.get(p) ?? 0) - (at.get(q) ?? 0));
      some.forEach((a, k) => of.set(a, there[k] as number));
    }
    return of;
  }

  readonly #endsElsewhere = new Set<number>();
  /**
   * The change that waits at the end of the last line of `theirs` that `base` has, where new ones stand behind it: the
   * end put in is that line's, and the last one has the old end. Where `now` has lines of its own there, it is the last of those.
   */
  #lastEnd(T: readonly number[], fromT: ReadonlyMap<number, number>, N: readonly number[], toN: ReadonlyMap<number, number>): Prop[] {
    const [t, n] = [this.#t, this.#n];
    const at = T.findLastIndex((y) => fromT.has(y));
    const [y, z] = [T[at], N.at(-1)];
    if (y === undefined || z === undefined || at === T.length - 1 || !this.#ask.revised || t.n.name[y] !== "w:p" || n.n.name[z] !== "w:p" || toN.get(fromT.get(y) ?? -1) === z) return [];
    const end = (s: Side, el: number): Prop[] => pendingEnd(headOf(s.source(el)).pPr).filter((p) => p.name === "w:ins");
    const own = end(t, y);
    if (own.length === 0 || end(this.#b, fromT.get(y) ?? -1).length > 0 || end(t, T.at(-1) ?? -1).length > 0 || T.slice(at + 1).some((o) => this.#words(t, o) === this.#words(n, z))) return [];
    this.#endsElsewhere.add(y);
    return own;
  }
  /** Behind the last paragraph a new one takes the old end, and the end that is put in is the one before it: so refusing it leaves nothing. */
  #endsAnew(N: readonly number[], gone: ReadonlySet<number>, after: Map<number | null, string[]>, waits: readonly Prop[]): void {
    const { n } = this.#n;
    const z = N.at(-1);
    const news = z === undefined ? undefined : after.get(z);
    const last = news?.at(-1);
    if (z === undefined || news === undefined || last === undefined || gone.has(z) || n.name[z] !== "w:p" || !/^<w:p[\s>]/u.test(last)) return;
    const { open, pPr, rest } = headOf(last);
    const ends = pendingEnd(pPr);
    const put = ends.filter((p) => p.name === "w:ins" || p.name === "w:moveTo");
    const range = elementRange(n.t, z);
    const own = this.splices.find((s) => s.from === range.from && s.to === range.to);
    // The last line is one stretch with others, whose ends wait already.
    if (own === undefined && this.splices.some((s) => s.from <= range.from && range.to <= s.to && s.to > s.from)) return;
    const line = headOf(own?.text ?? this.#n.source(z));
    const marks = waits.length > 0 ? waits.map((p) => ({ ...p, xml: this.#carry.loose(p.xml, this.#t.story.part, this.#n.story.part) })) : put.map((p) => ({ name: "w:ins", xml: p.xml.replace(/^<w:moveTo\b/u, "<w:ins") }));
    // With the end of a section goes the section.
    if (marks.length === 0 || pendingEnd(line.pPr).length > 0 || line.pPr.includes("<w:sectPr")) return;
    const left = put.length > 0 ? markedWith(pPr, ends.filter((p) => !put.includes(p))) : pPr;
    // Whoever refuses the new line is left with the look that the old end had.
    news[news.length - 1] = `${open}${this.#ask.stamp === null ? left : recordedPara(line.pPr, left, this.#ask.stamp, () => this.#carry.next())}${rest}`;
    if (own !== undefined) this.splices.splice(this.splices.indexOf(own), 1);
    this.splices.push({ ...range, text: `${line.open}${markedWith(line.pPr, marks)}${line.rest}` });
  }

  /** Whether a pending change put a paragraph or a row in, or struck it, with all that is in it. */
  #waits(s: Side, el: number): boolean {
    const name = s.n.name[el];
    if (name !== "w:p" && name !== "w:tr") return false;
    const left = s.source(el).replace(/<w:(ins|del|moveFrom|moveTo)\b[^>]*[^/]>.*?<\/w:\1>/gsu, "").replace(/<w:pPr\b.*?<\/w:pPr>|<w:trPr\b.*?<\/w:trPr>|<[^>]*>/gsu, "");
    return left.trim() === "" && (name === "w:p" ? MARKED : MARKED_ROW).test(s.source(el));
  }

  /**
   * A line or a row that `theirs` moved with its changes tracked stands there twice, struck and put in: the struck one is
   * the one that was there, and the other is new.
   */
  #stayed(B: readonly number[], T: readonly number[], toT: Map<number, number>): void {
    const { n } = this.#t;
    if (!this.#ask.revised) return;
    const bare = (words: string): string => words.replace(/[\s\u0002]+/gu, "");
    /** Whether a pending change put all of a block in. */
    const isNew = (s: Side, el: number): boolean => s.source(el).search(PUT_IN) >= 0 && bare(s.source(el).replace(PUT_IN, "").replace(/<w:pPr\b.*?<\/w:pPr>|<w:trPr\b.*?<\/w:trPr>|<w:delText\b.*?<\/w:delText>|<[^>]*>/gsu, "")) === "" && bare(this.#words(s, el)) !== "";
    this.#cameBack(B, T, toT, isNew, bare);
    const paired = new Set(toT.values());
    const free = new Set(T.filter((y) => !paired.has(y) && bare(this.#words(this.#t, y)) === "" && bare(this.#words(this.#t, y, true)) !== ""));
    if (free.size === 0) return;
    let stayed = false;
    for (const x of B) {
      const y = toT.get(x);
      if (y === undefined || !isNew(this.#t, y) || isNew(this.#b, x)) continue;
      const words = this.#words(this.#b, x);
      const was = [...free].find((o) => n.name[o] === n.name[y] && this.#words(this.#t, o, true) === words);
      if (was === undefined) continue;
      free.delete(was);
      toT.set(x, was);
      stayed = true;
    }
    if (!stayed) return;
    // Short lines that it went past were read as the ones that had moved.
    const taken = new Set(toT.values());
    for (const x of B) {
      const y = toT.has(x) ? undefined : T.find((o) => !taken.has(o) && n.name[o] === this.#b.n.name[x] && !isNew(this.#t, o) && this.#words(this.#t, o) === this.#words(this.#b, x));
      if (y === undefined) continue;
      taken.add(y);
      toT.set(x, y);
    }
    this.#uncrossed(this.#b, B, this.#t, T, toT);
  }

  /** A line whose waiting move `theirs` rejected is the struck one that was there, if that one stands in its place. */
  #cameBack(B: readonly number[], T: readonly number[], toT: Map<number, number>, isNew: (s: Side, el: number) => boolean, bare: (words: string) => string): void {
    const b = this.#b;
    const [atB, atT] = [B, T].map((some) => new Map(some.map((el, k) => [el, k] as const))) as [Map<number, number>, Map<number, number>];
    const crossed = (x: number, y: number, but: number): number => [...toT].filter(([o, p]) => o !== but && ((atB.get(o) ?? 0) - (atB.get(x) ?? 0)) * ((atT.get(p) ?? 0) - (atT.get(y) ?? 0)) < 0).length;
    for (const x of B) {
      const y = toT.get(x);
      if (y === undefined || !isNew(b, x) || isNew(this.#t, y)) continue;
      const words = this.#words(this.#t, y);
      const was = B.find((o) => !toT.has(o) && b.n.name[o] === b.n.name[x] && bare(this.#words(b, o)) === "" && bare(words) !== "" && this.#words(b, o, true) === words);
      if (was === undefined || crossed(was, y, x) >= crossed(x, y, x)) continue;
      toT.delete(x);
      toT.set(was, y);
    }
  }

  /** One container in all three: its blocks made one, in steps of a line. `whole`: all that differs in it is asked for. */
  *container(cb: number, ct: number, cn: number, whole: boolean, pairs?: { readonly theirs: Map<number, number>; readonly now: Map<number, number> }): Steps<void> {
    const [b, t, n] = [this.#b, this.#t, this.#n];
    if (b.source(cb) === t.source(ct) && b.leads(cb) === t.leads(ct) && !this.#ask.remarked.has(ct)) return;
    const kids = (s: Side, c: number): number[] => children(s.n, c).filter((k) => BLOCKS.has(s.n.name[k] ?? ""));
    const [B, T, N] = [kids(b, cb), kids(t, ct), kids(n, cn)];
    const toT = pairs?.theirs ?? this.#paired(b, B, t, T, this.#kin.theirs, this.#kin.lines.theirs);
    const toN = pairs?.now ?? this.#paired(b, B, n, N, this.#kin.now, this.#kin.lines.now);
    this.#stayed(B, T, toT);
    const fromT = new Map([...toT].map(([x, y]) => [y, x] as const));
    // A line that both put in is no line of `base` that `now` wrote anew, however well it would stand in its place.
    const news = new Set(T.filter((y) => !fromT.has(y)).map((y) => this.#words(t, y)).filter((w) => w.trim() !== ""));
    if (news.size > 0) for (const [x, z] of toN) if (news.has(this.#words(n, z)) && this.#words(b, x) !== this.#words(n, z)) toN.delete(x);
    const fromN = new Map([...toN].map(([x, y]) => [y, x] as const));
    const lastEnd = this.#lastEnd(T, fromT, N, toN);
    const gone = new Set<number>();
    /** By their lines in `base`, those of `now` that stand though `theirs` took them out. */
    const standing = new Map<number, number>();
    const grouped = this.#groups({ B, T, N, toT, toN, fromT, fromN }, whole);
    for (const x of B) {
      const [y, z] = [toT.get(x), toN.get(x)];
      if (grouped.has(x)) continue;
      yield;
      if (y !== undefined && z !== undefined) yield* this.#node(x, y, z, whole);
      else if (y === undefined && z !== undefined && this.#told("base", x) && this.#asked(x, null, whole)) {
        const isEnd = this.#closings.some((c) => c.goes === "now" && c.now?.el === z && c.base?.el !== x);
        if (this.#same(b, x, n, z) && !this.#ask.newer.now.has(z) && !isEnd) gone.add(z);
        // Words that somebody wrote stand, whoever took their line out, and so does a comment.
        else {
          this.clashes.push({ base: x, theirs: null, now: z, stands: "now" });
          standing.set(x, z);
        }
      }
    }
    // What `theirs` has elsewhere among the blocks that kept their order.
    const place = (some: readonly number[]): Map<number, number> => new Map(some.map((x, k) => [x, k] as const));
    const [atB, atT, atN] = [place(B), place(T), place(N)];
    const order = (to: ReadonlyMap<number, number>, at: ReadonlyMap<number, number>): Set<number> => {
      const all = [...to].map(([x, y]) => [atB.get(x) ?? 0, at.get(y) ?? 0] as const).sort((p, q) => p[0] - q[0]);
      // As a compare weighs them, so that the line that moves here is the one it tells of.
      return new Set(heaviest(all, ([i]) => A_LINE + this.#words(b, B[i] as number).length).map(([i]) => B[i] as number));
    };
    const [stayT, stayN] = [order(toT, atT), order(toN, atN)];
    const both = this.#bothPutIn(T, fromT, N, fromN);
    const after = new Map<number | null, string[]>();
    const taken = new Set<number>();
    const around = this.#roundStanding(B, T, toT, fromT, standing);
    // A line goes right behind the one before it, or, where that is not here any more, right before the one behind it.
    let anchor: number | null = null;
    let beside = false;
    const named = new Map(N.flatMap((z) => (fromN.has(z) ? [] : [[this.#name(n, z), z] as const])));
    /** A line of `now` that has the name of one of `base`, and reads nothing like it: its place is that one's. */
    const instead = (x: number | undefined): number | undefined => (x === undefined || toN.has(x) || this.#name(b, x) === "" ? undefined : named.get(this.#name(b, x)));
    const stays = (y: number): number | undefined => {
      const x = fromT.get(y);
      return grouped.theirs.get(y) ?? (x !== undefined && stayT.has(x) && stayN.has(x) ? toN.get(x) : instead(x));
    };
    const placeOf = (y: number): number | null => {
      if (beside) return anchor;
      const next = T.slice((atT.get(y) ?? 0) + 1).find((o) => stays(o) !== undefined);
      const k = atN.get(around.get(y)?.before ?? (next === undefined ? -1 : (grouped.begins.get(next) ?? stays(next) ?? -1))) ?? -1;
      return k <= (anchor === null ? -1 : (atN.get(anchor) ?? -1)) ? anchor : (N[k - 1] ?? null);
    };
    for (const y of T) {
      yield;
      if (grouped.theirs.has(y)) {
        anchor = grouped.theirs.get(y) ?? anchor;
        beside = true;
        continue;
      }
      const x = fromT.get(y);
      const z = x === undefined ? undefined : toN.get(x);
      if (x !== undefined && z !== undefined && (stayT.has(x) || !stayN.has(x) || !this.#asked(x, y, whole))) {
        anchor = stayN.has(x) ? (grouped.parted.get(z)?.at(-1) ?? z) : anchor;
        beside = stayN.has(x);
        continue;
      }
      let xml: string | null = null;
      // Both put it in, or wrote it so: it is there.
      const reads = (s: Side, el: number): string => (s.n.name[el] === "w:tr" ? this.#words(s, el).replace(/[\s\u0002]+/gu, " ").trim() : this.#words(s, el));
      const words = reads(t, y);
      const twin = (): boolean => {
        const k = this.#sameColumn.get(y) ?? N.find((o) => !fromN.has(o) && !taken.has(o) && t.n.name[y] === n.n.name[o] && reads(n, o) === words && (words.trim() !== "" || this.#near(N, o, anchor)));
        if (k === undefined) return false;
        taken.add(k);
        anchor = k;
        beside = true;
        return true;
      };
      const last = around.get(y)?.after;
      if (last !== undefined && (atN.get(last) ?? -1) > (anchor === null ? -1 : (atN.get(anchor) ?? -1))) [anchor, beside] = [last, true];
      if (x !== undefined && z !== undefined) {
        // It stands there already, where what it passed is gone here or went the other way.
        const before = this.#past(N, anchor, fromN, taken);
        if (N[before === null ? 0 : N.indexOf(before) + 1] === z) {
          anchor = z;
          beside = true;
          continue;
        }
        const parts = grouped.parted.get(z) ?? [z];
        xml = parts.map((p) => this.#movedWhole(p) ?? this.#stamped(this.#ask.stamp === null ? this.#moved(p) : this.#ask.again(this.#moved(p)))).join("");
        for (const p of parts) gone.add(p);
      } else if (x !== undefined) {
        // `now` took out what `theirs` has still. What somebody said there since keeps the line, as words do.
        if (!this.#ask.newer.theirs.has(y) && (this.#same(b, x, t, y) || !this.#asked(x, y, whole))) {
          const there = instead(x);
          beside = there !== undefined;
          anchor = there ?? anchor;
          continue;
        }
        if (twin()) {
          // It stands elsewhere there: what `theirs` said on it goes along.
          if (anchor !== null && t.n.name[y] === "w:p" && this.#ask.newer.theirs.has(y)) this.#paragraph(x, y, anchor, true);
          continue;
        }
        this.clashes.push({ base: x, theirs: y, now: null, stands: "theirs" });
        this.#ask.back(y);
        xml = this.#brought(y, cn);
      } else if (this.#told("theirs", y) && this.#asked(null, y, whole)) {
        if (twin()) continue;
        const mine = both.get(y);
        if (mine !== undefined && !taken.has(mine) && this.#asked(null, y, whole)) {
          const m = mergedParagraph(null, t.version(y), n.version(mine), this.#carry, { ...this.#ask, only: null, box: (p, q, r) => this.#box(p, q, r, true) });
          if (m.clash) this.clashes.push({ base: null, theirs: y, now: mine, ...(m.stands === null ? {} : { stands: m.stands }) });
          if (m.xml !== null) this.splices.push({ ...elementRange(n.n.t, mine), text: m.xml });
          taken.add(mine);
          anchor = mine;
          beside = true;
          continue;
        }
        xml = this.#brought(y, cn);
      }
      if (xml === null) continue;
      anchor = placeOf(y);
      beside = true;
      // The end that waits is that of the last new line, where others of `now` come behind it.
      if (lastEnd.length > 0 && y === T.at(-1) && anchor !== N.at(-1)) {
        const { open, pPr, rest } = headOf(xml);
        xml = `${open}${markedWith(pPr, lastEnd.map((p) => ({ ...p, xml: this.#carry.loose(p.xml, t.story.part, n.story.part) })))}${rest}`;
      }
      after.set(anchor, [...(after.get(anchor) ?? []), xml]);
    }
    if (t.n.name[T.at(-1) ?? -1] === "w:p" || T.length === 0) this.#keepLast(cn, N, gone, after);
    if (gone.size + after.size > 0) this.renumbers = true;
    this.#endsAnew(N, gone, after, lastEnd);
    for (const z of gone) this.#out(z, fromN.get(z));
    for (const [z, xml] of after) {
      const at = z === null ? this.#start(cn, N) : elementRange(n.n.t, z).to;
      this.splices.push(typeof at === "number" ? { from: at, to: at, text: xml.join("") } : at(xml.join("")));
    }
  }

  /**
   * A paragraph that one side cut in two, or two that it made one, is made one with what the other did to its words as
   * one stretch of text, the end of a paragraph a sign in it. What is grouped so, by its blocks in `base`, and by those
   * in `theirs` the blocks of `now` that the group ends with (`theirs`) and begins with (`begins`); `parted`: by the block
   * of a line that `now` alone cut, all its parts.
   */
  #groups(all: Kids, whole: boolean): Set<number> & { readonly theirs: Map<number, number>; readonly begins: Map<number, number>; readonly parted: Map<number, readonly number[]> } {
    const [b, t, n] = [this.#b, this.#t, this.#n];
    const done = Object.assign(new Set<number>(), { theirs: new Map<number, number>(), begins: new Map<number, number>(), parted: new Map<number, readonly number[]>() });
    const isP = (s: Side, el: number | undefined): el is number => el !== undefined && s.n.name[el] === "w:p";
    const bare = (s: Side, el: number): string => this.#words(s, el).replace(/[\s\u0002]+/gu, "");
    const often = (text: string, words: string): number => text.split(words).length - 1;
    const wordsIn = (s: Side, el: number): string[] => this.#words(s, el).split(/[\s\u0002]+/u).filter((w) => w !== "");
    /** Whether `next` holds what `first` left of the paragraph `x` of `base`, with some words of it written otherwise. */
    const rest = (s: Side, first: number, next: number, x: number): boolean => {
      const [whole, head, tail] = [wordsIn(b, x), wordsIn(s, first), wordsIn(s, next)];
      if (head.length === 0 || head.length >= whole.length || head.some((w, k) => w !== whole[k])) return false;
      /** How many words of `next` some hold, and what share of the longer of the two that is. */
      const shares = (some: readonly string[]): readonly [number, number] => {
        const left = [...some];
        const common = tail.filter((w) => {
          const at = left.indexOf(w);
          return at >= 0 && left.splice(at, 1).length > 0;
        }).length;
        return [common, common / Math.max(some.length, tail.length)];
      };
      const [common, share] = shares(whole.slice(head.length));
      // A line that is there whole is no half of itself.
      if (common === 0 || share < shares(whole)[1]) return false;
      // However short what was left is, it can be all there, with a few words more.
      return (common > 1 && share > ONE_LINE) || (common === whole.length - head.length && tail.length <= common + MORE && head.length > 1);
    };
    /** Whether a paragraph has all the fields that another had: they tell it however few its words are. */
    const hasFields = (s: Side, el: number, of: Side, from: number): boolean => {
      const names = namesIn(of.source(from)).split("|");
      const there = names[0] === "" ? [] : namesIn(s.source(el)).split("|");
      return names[0] !== "" && names.every((name) => there.includes(name));
    };
    const placeIn = (kids: readonly number[]): Map<number, number> => new Map(kids.map((el, k) => [el, k] as const));
    const [atB, atT, atN] = [placeIn(all.B), placeIn(all.T), placeIn(all.N)];
    /** `first` with the paragraphs right after it that hold the end of what `of` reads, and are nothing in `base`. */
    const cut = (s: Side, kids: readonly number[], at: ReadonlyMap<number, number>, from: ReadonlyMap<number, number>, first: number, of: readonly string[], x: number): number[] => {
      // Where the second half has more of the line it is taken for it, and the first half is the new one right before.
      const head = kids[(at.get(first) ?? 0) - 1];
      if (isP(s, head) && !from.has(head) && rest(s, head, first, x)) return [head, first];
      const out = [first];
      // Those that read together as the whole did are its pieces, however short they are, and whichever of them is taken for it.
      for (let begin = at.get(first) ?? 0; !of.includes(bare(s, first)) && begin >= 0; begin--) {
        const some = kids.slice(begin, (at.get(first) ?? 0) + 1);
        if (some.some((el) => !isP(s, el) || (el !== first && from.has(el)))) break;
        let all = some.map((el) => bare(s, el)).join("");
        for (let k = (at.get(first) ?? 0) + 1; !of.includes(all) && of.some((text) => text.startsWith(all)); k++) {
          const next = kids[k];
          if (!isP(s, next) || from.has(next)) break;
          all += bare(s, next);
          some.push(next);
        }
        if (some.length > 1 && of.includes(all)) return some;
        if (!of.some((text) => text.includes(all))) break;
      }
      for (let k = (at.get(first) ?? -1) + 1; k < kids.length; k++) {
        const next = kids[k];
        if (!isP(s, next) || from.has(next)) break;
        const words = bare(s, next);
        if (k === (at.get(first) ?? -1) + 1 && rest(s, first, next, x)) return [first, next];
        if (hasFields(b, x, s, next)) {
          out.push(next);
          continue;
        }
        if (words.length < TELLS || !of.some((text) => text.includes(words)) || bare(s, first).includes(words)) break;
        out.push(next);
      }
      return out;
    };
    /** Whether the paragraph after `x` in `base` is gone from a side, and what `with_` reads there holds its words. */
    const joined = (x: number, by: 1 | -1, s: Side, to: ReadonlyMap<number, number>, other: Side, there: ReadonlyMap<number, number>): number | undefined => {
      const next = all.B[(atB.get(x) ?? -1) + by];
      const at = to.get(x);
      if (!isP(b, next) || to.has(next) || at === undefined) return undefined;
      const y = there.get(next);
      // Of two that stand in one the other way round, one was put in behind the other, and none was made one with it.
      const [above, below] = (by === 1 ? [x, next] : [next, x]).map((el) => bare(b, el)) as [string, string];
      if ([x, next].some((p) => this.#wouldLose(p, other, there)) && above !== "" && below !== "" && bare(s, at).includes(above) && bare(s, at).lastIndexOf(below) >= 0 && bare(s, at).lastIndexOf(below) < bare(s, at).indexOf(above)) return undefined;
      // However short the line is, the two can read together as the one does.
      const isBoth = by === 1 ? bare(s, at) === bare(b, x) + bare(b, next) : bare(s, at) === bare(b, next) + bare(b, x);
      const holds = (isBoth && bare(b, next) !== "") || hasFields(s, at, b, next) || [bare(b, next), ...(y === undefined ? [] : [bare(other, y)])].some((words) => words.length >= TELLS && often(bare(s, at), words) > often(bare(b, x), words));
      return holds ? next : undefined;
    };
    /** Paragraphs of all three that are one stretch of text. */
    const group = (gB: readonly number[], gT: readonly number[], gN: readonly number[], taken: readonly MergedLine[] | null = null): void => {
      const [x, y, z] = [gB[0], gT[0], gN[0]] as [number, number, number];
      const m = taken !== null ? { xml: "", lines: taken, clash: false, stands: null } : mergedParagraph(b.version(x, gB), t.version(y, gT, all.fromT), n.version(z, gN, all.fromN), this.#carry, { ...this.#ask, ...this.#handing(gT, gN), only: null, beside: (y) => this.#alikeBeside(y)?.to ?? null, box: (p, q, r) => this.#box(p, q, r, true) });
      const more = Array.from({ length: Math.max(gB.length, gT.length, gN.length) - 1 }, (_, k) => ({ base: gB[k + 1] ?? null, theirs: gT[k + 1] ?? null, now: gN[k + 1] ?? null }));
      if (m.clash) this.clashes.push({ base: x, theirs: y, now: z, more, ...(m.stands === null ? {} : { stands: m.stands }) });
      // Where no word and no look is another one, the end of a section can still stand in another line.
      const lines = m.lines ?? gN.map((el, k): MergedLine => ({ xml: withSection(n.source(el), null), theirs: gT.length === gN.length ? [gT[k] as number] : [], now: [el] }));
      if (m.xml !== null || [gB, gT, gN].some((some, k) => some.some((el) => sectionOf([b, t, n][k] as Side, el) >= 0))) {
        const { from, to } = { from: elementRange(n.n.t, z).from, to: elementRange(n.n.t, gN.at(-1) ?? z).to };
        const text = this.#withEnds([gB, gT, gN], lines);
        if (m.xml !== null || text !== n.n.t.source.slice(from, to)) {
          this.renumbers = true;
          const splice = { from, to, text };
          this.splices.push(splice);
          for (const el of gN) this.#leaves(el, (sect) => this.#instead(splice, this.#withEnds([gB, gT, gN], lines, [el, sect])));
        }
      }
      for (const p of gB) {
        done.add(p);
        this.together.add(p);
      }
      // What comes behind the stretch stands behind its last line, and what comes before it before its first.
      for (const p of gT) {
        done.theirs.set(p, gN.at(-1) ?? z);
        done.begins.set(p, z);
      }
    };
    if (this.#ask.only === null || whole)
      for (const { across, between } of this.#stretches(all)) {
        const whole = across === null ? null : this.#taken(across, all);
        if (across !== null && whole !== null) group(...across, whole);
        else
          for (const some of between) {
            const taken = this.#taken(some, all);
            // One line for another is no line parted: it comes as it stands, or the two are what they are.
            if (taken !== null || some[0].length + some[1].length > 2) group(...some, taken);
          }
      }
    // Both made two lines one, and each side has that by the name of another of the two.
    if (this.#ask.only === null || whole)
      all.B.forEach((x, k) => {
        const next = all.B[k + 1];
        if (!isP(b, x) || !isP(b, next) || done.has(x) || done.has(next)) return;
        const [y, z] = [all.toT.get(x) ?? all.toT.get(next), all.toN.get(x) ?? all.toN.get(next)];
        const isOther = (all.toT.has(x) && !all.toT.has(next) && !all.toN.has(x) && all.toN.has(next)) || (!all.toT.has(x) && all.toT.has(next) && all.toN.has(x) && !all.toN.has(next));
        const holds = (s: Side, el: number): boolean => [x, next].every((p) => bare(b, p) !== "" && bare(s, el).includes(bare(b, p)));
        if (isOther && isP(t, y) && isP(n, z) && holds(t, y) && holds(n, z)) group([x, next], [y], [z]);
      });
    for (const x of all.B) {
      const [y, z] = [all.toT.get(x), all.toN.get(x)];
      if (!isP(b, x) || !isP(t, y) || !isP(n, z) || done.has(x)) continue;
      if (this.#ask.only !== null && !whole) continue;
      const goesOn = (kids: readonly number[], at: ReadonlyMap<number, number>, from: ReadonlyMap<number, number>, el: number): boolean => {
        const k = at.get(el) ?? -1;
        return from.has(kids[k + 1] ?? -1) && (k === 0 || from.has(kids[k - 1] ?? -1));
      };
      const after = all.B[(atB.get(x) ?? -1) + 1] ?? -1;
      // What stands beside it is what stood there, on both sides: nothing was cut or made one here.
      const above = all.B[(atB.get(x) ?? 0) - 1];
      if ((above === undefined || (all.toT.has(above) && all.toN.has(above))) && all.toT.has(after) && all.toN.has(after) && goesOn(all.T, atT, all.fromT, y) && goesOn(all.N, atN, all.fromN, z)) continue;
      const reads = bare(b, x);
      const second = joined(x, 1, t, all.toT, n, all.toN) ?? joined(x, 1, n, all.toN, t, all.toT);
      // Of two that were made one, it can be the second whose name or words the one has.
      const before = second === undefined ? (joined(x, -1, t, all.toT, n, all.toN) ?? joined(x, -1, n, all.toN, t, all.toT)) : undefined;
      const isInTurn = (at: ReadonlyMap<number, number>, some: readonly number[]): boolean => some.every((p, k) => k === 0 || at.get(p) === (at.get(some[k - 1] as number) ?? -1) + 1);
      /**
       * The lines of a side that two of `base`, one behind the other, still are, each with the parts that it cut it in, whichever
       * of them has the line's name, where nothing else stands between.
       */
      const parts = (s: Side, kids: readonly number[], at: ReadonlyMap<number, number>, from: ReadonlyMap<number, number>, [el, own]: readonly [number, number], [next, below]: readonly [number, number], other: string): number[] => {
        const of = (line: number, x: number): number[] => (isP(s, line) ? cut(s, kids, at, from, line, [bare(b, x), other], x) : [line]);
        const [first, last] = [of(el, own), of(next, below)];
        const some = [...new Set([...first, ...last])];
        return isInTurn(at, some) ? some : [el, ...last.slice(last.indexOf(next))];
      };
      if (before !== undefined && !done.has(before)) {
        const [y1, z1] = [all.toT.get(before), all.toN.get(before)];
        const pT = y1 === undefined ? [y] : parts(t, all.T, atT, all.fromT, [y1, before], [y, x], bare(n, z));
        const pN = z1 === undefined ? [z] : parts(n, all.N, atN, all.fromN, [z1, before], [z, x], bare(t, y));
        if ((y1 === undefined) !== (z1 === undefined) && isInTurn(atN, pN) && !pT.some((p) => done.theirs.has(p))) {
          group([before, x], pT, pN);
          continue;
        }
      }
      const [y2, z2] = second === undefined ? [] : [all.toT.get(second), all.toN.get(second)];
      const gT = second !== undefined && y2 !== undefined ? parts(t, all.T, atT, all.fromT, [y, x], [y2, second], bare(n, z)) : cut(t, all.T, atT, all.fromT, y, [reads, bare(n, z)], x);
      const gN = second !== undefined && z2 !== undefined ? parts(n, all.N, atN, all.fromN, [z, x], [z2, second], bare(t, y)) : cut(n, all.N, atN, all.fromN, z, [reads, bare(t, y)], x);
      const gB = second === undefined ? [x] : [x, second];
      // What `theirs` puts in behind a line that `now` parted stands behind the last part, and all its parts move with it.
      if (gB.length === 1 && gN.length > 1) done.parted.set(z, gN);
      if (gB.length + gT.length + gN.length === 3 || (gT.length === gB.length && gT.every((p, k) => bare(t, p) === bare(b, gB[k] as number) && heldIn(t.source(p)) === heldIn(b.source(gB[k] as number))))) continue;
      if (gN.some((p, k) => k > 0 && atN.get(p) !== (atN.get(gN[k - 1] as number) ?? -1) + 1) || gT.some((p) => done.theirs.has(p))) continue;
      group(gB, gT, gN);
    }
    return done;
  }

  /** Whether a line of `base` that is written anew would lose something: what a side made of it, or its standing where changes are tracked. */
  #wouldLose(x: number, side: Side, to: ReadonlyMap<number, number>): boolean {
    const el = to.get(x);
    return this.#ask.stamp !== null || (el !== undefined && quiet(side.source(el)) !== quiet(this.#b.source(x)));
  }

  /**
   * The lines that `theirs` parted or made one where `now` has them as `base` does: those that have words of each other, or
   * between which a mark or the end of a section went. `across`: all that hang together so; it can be taken as it stands,
   * whatever `now` made of a line that `theirs` left as it was. `between`: what of it can be made one text, which goes over
   * no line whose words others were put elsewhere over, where that line would be written anew and lose what `now` made of it.
   */
  #stretches({ B, T, N, toT, toN }: Kids): { readonly across: Lines | null; readonly between: readonly Lines[] }[] {
    const [b, t, n] = [this.#b, this.#t, this.#n];
    const [atT, atN] = [T, N].map((some) => new Map(some.map((el, k) => [el, k] as const))) as [Map<number, number>, Map<number, number>];
    /** The blocks of both in one order, one that both have as one row; a block that stands elsewhere now parts the rows. */
    const rows: { readonly x: number | null; readonly y: number | null; readonly isMoved?: true }[] = [];
    const inOrder = B.filter((x) => toT.has(x));
    const isStraight = inOrder.every((x, k) => k === 0 || (atT.get(toT.get(inOrder[k - 1] as number) ?? -1) ?? 0) < (atT.get(toT.get(x) ?? -1) ?? 0));
    const stays = isStraight ? null : new Set(heaviest(inOrder.map((x, k) => [k, atT.get(toT.get(x) ?? -1) ?? 0] as const), ([k]) => A_LINE + this.#words(b, inOrder[k] as number).length).map(([k]) => inOrder[k] as number));
    const moved = new Set(stays === null ? [] : inOrder.filter((x) => !stays.has(x)).map((x) => toT.get(x) as number));
    let j = 0;
    const upTo = (end: number): void => {
      for (; j < end; j++) rows.push(moved.has(T[j] as number) ? { x: null, y: T[j] as number, isMoved: true } : { x: null, y: T[j] as number });
    };
    for (const x of B) {
      const y = toT.get(x);
      if (y === undefined || moved.has(y)) {
        rows.push(y === undefined ? { x, y: null } : { x, y: null, isMoved: true });
        continue;
      }
      upTo(atT.get(y) ?? j);
      rows.push({ x, y });
      j++;
    }
    upTo(T.length);
    const isP = (s: Side, el: number | null): boolean => el === null || s.n.name[el] === "w:p";
    const isLine = (k: number): boolean => ((row) => row !== undefined && row.isMoved !== true && isP(b, row.x) && isP(t, row.y))(rows[k]);
    const isTouched = (k: number): boolean => ((row) => row !== undefined && (row.x === null || row.y === null || this.#holds.base.has(row.x) || this.#holds.theirs.has(row.y)))(rows[k]);
    const out: { readonly across: Lines | null; readonly between: readonly Lines[] }[] = [];
    for (let k = 0; k < rows.length; k++) {
      if (!isLine(k) || !(isTouched(k) || isTouched(k + 1))) continue;
      const from = k;
      while (isLine(k + 1) && (isTouched(k) || isTouched(k + 1) || isTouched(k + 2))) k++;
      const some = rows.slice(from, k + 1);
      if (some.length === 1) continue;
      const with_ = <S extends "x" | "y">(side: S): { readonly el: number; readonly row: number }[] => some.flatMap((row, r) => (row[side] === null ? [] : [{ el: row[side] as number, row: r }]));
      const [xs, ys] = [with_("x"), with_("y")];
      /** Rows that are of one group, with all between them. */
      const links: (readonly [from: number, to: number])[] = [];
      /** Rows between which a bookmark went. */
      const marked = new Set<number>();
      const link = (p: number, q: number): void => void links.push([Math.min(p, q), Math.max(p, q)]);
      const own = new Map(xs.flatMap(({ row }, i) => ((m) => (m < 0 ? [] : [[i, m] as const]))(ys.findIndex((y) => y.row === row))));
      const { shared, passed } = kindred(b.n, xs.map(({ el }) => el), t.n, ys.map(({ el }) => el), own);
      xs.forEach((x, i) => ys.forEach((y, m) => void (x.row !== y.row && shared(i, m)?.isOf === true && link(x.row, y.row))));
      // A line with words of its own that came or went takes its comments along (remarks.ts), whatever stood beside it.
      const isAlone = (r: number): boolean => ((row) => row !== undefined && (row.x === null || row.y === null) && this.#words(row.x === null ? t : b, (row.x ?? row.y) as number, true).replace(/[\s\u0002]+/gu, "") !== "")(some[r]);
      const marks = new Map(xs.flatMap(({ el, row }, i) => b.marksIn(el).map((mark) => [mark, { row, i }] as const)));
      ys.forEach(({ el, row }, m) => {
        for (const mark of t.marksIn(el)) {
          const was = marks.get(mark);
          if (was !== undefined && (mark.startsWith("w:bookmark") || shared(was.i, m) !== null || !(isAlone(was.row) || isAlone(row)))) link(was.row, row);
          if (was !== undefined && was.row !== row && mark.startsWith("w:bookmark")) marked.add(was.row).add(row);
        }
      });
      const ends = [xs.filter(({ el }) => sectionOf(b, el) >= 0), ys.filter(({ el }) => sectionOf(t, el) >= 0)].map((all, side, both) => all.filter(({ row }) => both[1 - side]?.every((o) => o.row !== row)));
      ends[0]?.forEach(({ row }, i) => link(row, ends[1]?.[i]?.row ?? row));
      /** The rows from one to another as the links among them part these. */
      const parted = (from: number, to: number, by: typeof links): (readonly [first: number, last: number])[] => {
        const made: (readonly [number, number])[] = [];
        for (let r = from; r <= to; r++) {
          const first = r;
          while (r < to && by.some(([p, q]) => p <= r && r < q)) r++;
          made.push([first, r]);
        }
        return made;
      };
      /** `isAlike`: whether `now` has to read as `base` does also in a line that `theirs` left as it was; the first and the last always have to. */
      const linesOf = ([first, last]: readonly [number, number], isAlike: boolean): Lines | null => {
        const own = some.slice(first, last + 1);
        const [gB, gT] = [own.flatMap(({ x }) => x ?? []), own.flatMap(({ y }) => y ?? [])];
        const gN = gB.flatMap((x) => toN.get(x) ?? []);
        if (gB.length === 0 || gT.length === 0 || own.length === 1 || (gB.length + gT.length < 3 && !marked.has(last)) || gN.length !== gB.length) return null;
        const reads = (s: Side, el: number): string => this.#words(s, el, true);
        const mayDiffer = (i: number): boolean => !isAlike && i > 0 && i < gB.length - 1 && isAsItWas(gB[i] as number);
        if (gN.some((z, i) => (i > 0 && atN.get(z) !== (atN.get(gN[i - 1] as number) ?? -1) + 1) || !isP(n, z) || (reads(n, z) !== reads(b, gB[i] as number) && !mayDiffer(i)))) return null;
        return [gB, gT, gN];
      };
      const isAsItWas = (x: number): boolean => ((y) => y !== undefined && this.#words(b, x, true) === this.#words(t, y, true))(toT.get(x));
      const isPassed = new Set(xs.flatMap(({ el, row }, i) => (passed.has(i) && (isAsItWas(el) || this.#wouldLose(el, n, toN)) ? [row] : [])));
      const beside = links.filter(([p, q]) => ![...isPassed].some((r) => p <= r && r <= q));
      for (const rows of parted(0, some.length - 1, links)) out.push({ across: linesOf(rows, false), between: parted(...rows, beside).map((own) => linesOf(own, true)).filter((lines) => lines !== null) });
    }
    return out;
  }

  /** The lines of a stretch as `theirs` has them, where nothing in it but the lines that stay is anything but `theirs`' doing; null where they are to be made one. */
  #taken([gB, gT, gN]: Lines, { fromT, toN }: Kids): MergedLine[] | null {
    const [b, t, n] = [this.#b, this.#t, this.#n];
    if (this.#ask.stamp !== null || this.#ask.anew || this.#ask.revised) return null;
    /** By line that is as it was in `base`: the one of `now` that it is, which stays whatever was done to it there. */
    const stays = new Map(
      gT.flatMap((y) => {
        const x = fromT.get(y);
        const z = x === undefined ? undefined : toN.get(x);
        const isAsBefore = x !== undefined && z !== undefined && !this.#holds.base.has(x) && !this.#holds.theirs.has(y) && this.#words(b, x, true) === this.#words(t, y, true) && heldIn(b.source(x)) === heldIn(t.source(y)) && b.leads(x) === t.leads(y) && b.marksIn(x).join("|") === t.marksIn(y).join("|") && !this.#ask.remarked.has(y);
        return isAsBefore ? [[y, z] as const] : [];
      }),
    );
    const kept = new Set(stays.values());
    if (gN.some((z, k) => this.#ask.newer.now.has(z) || (!kept.has(z) && quiet(n.source(z)) !== quiet(b.source(gB[k] as number))))) return null;
    const come = takenLines(t, n, { theirs: gT, now: gN, stays, comments: this.#ask.both }, this.#carry, this.#ask.keeps);
    if (come === null) return null;
    return gT.map((y): MergedLine => {
      const z = toN.get(fromT.get(y) ?? -1);
      const taken = come.get(y);
      const own = taken === undefined ? undefined : this.#own(y, taken);
      // A program that keeps no names leaves a line that both have the one it had.
      const named = own === undefined || z === undefined || !gN.includes(z) || this.#name(t, y) !== "" || this.#name(n, z) === "" || t.n.t.source.includes(` w14:paraId="${this.#name(n, z)}"`) ? own : own.replace(/^<w:p\b/u, `<w:p w14:paraId="${this.#name(n, z)}"`);
      return { xml: withSection(named ?? n.source(stays.get(y) ?? -1), null), theirs: [y], now: z === undefined || !gN.includes(z) ? [] : [z] };
    });
  }

  /** The lines of a group with the ends of sections in them; `back`: one that a line of `now` keeps after all. */
  #withEnds([gB, gT, gN]: Lines, lines: readonly MergedLine[], back: readonly [line: number, sect: string] | null = null): string {
    const at = new Map<number, string>();
    /** Whether a side parted or joined no line here: each is the one it was, whatever it reads. */
    const isLeft = (some: readonly number[], to: ReadonlyMap<number, number>): boolean => some.length === gB.length && gB.every((x, k) => to.get(x) === some[k]);
    const lastOf = (side: "theirs" | "now", el: number | undefined): number => (el === undefined ? -1 : lines.findLastIndex((l) => l[side].includes(el)));
    for (const [side, some] of [["now", gN], ["theirs", gT]] as const)
      for (const el of some) {
        const isBack = side === "now" && back?.[0] === el;
        const xml = isBack ? back[1] : this.#endOf(side, el);
        if (xml === null) continue;
        const closing = this.#closings.find((c) => c[side]?.el === el);
        let k = lastOf(side, el);
        // An end that neither side has in another line can still be in either half of a parted one: it stands where the
        // side has it that parted or joined the lines, and where both did, in the later of the two.
        if (!isBack && closing?.stays === true) {
          const its = lastOf("theirs", closing.theirs?.el);
          if (its >= 0 && isLeft(gN, this.#kin.now)) k = its;
          else if (!isLeft(gT, this.#kin.theirs)) k = Math.max(k, its);
        }
        // With a line end that waits as put in, the section would go when that is rejected: it ends in the line's last half.
        if (this.#ask.stamp !== null) while (k >= 0 && k < lastOf("now", closing?.now?.el) && isPutIn(lines[k]?.xml ?? "")) k++;
        if (k !== lastOf("now", closing?.now?.el)) this.untracked.add("the pages of a section");
        if (k < 0) k = lines.length - 1;
        // Two ends in one line: the one before it ends the lines before it.
        while (at.has(k) && k > 0) k--;
        at.set(k, xml);
      }
    return lines.map((l, k) => ((xml) => (xml === undefined ? l.xml : withSection(l.xml, xml)))(at.get(k))).join("");
  }

  /** New paragraphs of both, after the same line of `base`, that read so much alike that one is the other further on. */
  #bothPutIn(T: readonly number[], fromT: ReadonlyMap<number, number>, N: readonly number[], fromN: ReadonlyMap<number, number>): Map<number, number> {
    const [t, n] = [this.#t, this.#n];
    const after = (all: readonly number[], from: ReadonlyMap<number, number>, s: Side): { readonly el: number; readonly past: number; readonly words: Set<string>; readonly controls: readonly string[] }[] => {
      let past = -1;
      return all.flatMap((el) => {
        const x = from.get(el);
        if (x !== undefined) past = x;
        if (x !== undefined || s.n.name[el] !== "w:p") return [];
        return [{ el, past, words: new Set(this.#words(s, el).match(/[\p{L}\p{N}]+/gu) ?? []), controls: [...s.source(el).matchAll(/<w:sdtPr\b.*?<\/w:sdtPr>/gsu)].flatMap(([pr]) => /<w:id\s+w:val="([^"]*)"/u.exec(pr)?.[1] ?? []) }];
      });
    };
    const [news, mine] = [after(T, fromT, t), after(N, fromN, n)];
    const out = new Map<number, number>();
    const used = new Set<number>();
    for (const a of news) {
      const b = mine.find((x) => x.past === a.past && !used.has(x.el) && x.controls.some((id) => a.controls.includes(id))) ?? mine.find((x) => x.past === a.past && !used.has(x.el) && x.words.size > 1 && a.words.size > 1 && [...a.words].filter((w) => x.words.has(w)).length > Math.max(a.words.size, x.words.size) * ONE_LINE);
      if (b === undefined) continue;
      used.add(b.el);
      out.set(a.el, b.el);
    }
    return out;
  }

  /**
   * By new line of `theirs` that stands where it took out several, of these that stand here all the same the last one that
   * it comes behind, and the first one that it comes before: by the name or the words it shares with them, or else as
   * one in the place of those that are gone, in their order from the last.
   */
  #roundStanding(B: readonly number[], T: readonly number[], toT: ReadonlyMap<number, number>, fromT: ReadonlyMap<number, number>, standing: ReadonlyMap<number, number>): Map<number, { readonly after: number | undefined; readonly before: number | undefined }> {
    const out = new Map<number, { readonly after: number | undefined; readonly before: number | undefined }>();
    if (standing.size === 0) return out;
    const words = (s: Side, el: number): Set<string> => new Set(this.#words(s, el).toLowerCase().match(/[\p{L}\p{N}]+/gu) ?? []);
    for (let i = 0; i < T.length; i++) {
      if (fromT.has(T[i] as number)) continue;
      let j = i;
      while (j < T.length && !fromT.has(T[j] as number)) j++;
      const [before, next] = [fromT.get(T[i - 1] ?? -1), fromT.get(T[j] ?? -1)];
      const news = T.slice(i, j);
      const went = B.slice(before === undefined ? 0 : B.indexOf(before) + 1, next === undefined ? B.length : B.indexOf(next)).filter((x) => !toT.has(x));
      i = j;
      if (!went.some((x) => standing.has(x)) || news.length * went.length > MOST) continue;
      const [ys, xs] = [news.map((y) => words(this.#t, y)), went.map((x) => words(this.#b, x))];
      const one = (y: number | undefined, x: number | undefined): boolean => y !== undefined && x !== undefined && this.#name(this.#t, y) !== "" && this.#name(this.#t, y) === this.#name(this.#b, x);
      const share = (p: ReadonlySet<string>, q: ReadonlySet<string>): number => [...p].filter((w) => q.has(w)).length / Math.max(p.size, q.size, 1);
      const like = ys.map((p, k) => xs.map((q, l) => (one(news[k], went[l]) ? 2 : share(p, q) < KIN ? 0 : share(p, q))));
      const none = like.every((row) => row.every((v) => v === 0));
      const gone = went.flatMap((x, l) => (standing.has(x) ? [] : [l]));
      let from = 0;
      news.forEach((y, k) => {
        const row = (like[k] ?? []).slice(from);
        const most = Math.max(0, ...row);
        const at = most > 0 ? from + row.indexOf(most) : none && gone.length > 0 ? (gone[Math.max(0, gone.length - news.length + k)] ?? 0) : none ? went.length - news.length + k : from - 1;
        const here = (x: number | undefined): number | undefined => (x === undefined ? undefined : standing.get(x));
        out.set(y, { after: here(went.slice(0, at + 1).findLast((x) => standing.has(x))), before: here(went.slice(at + 1).find((x) => standing.has(x))) });
        if (most > 0) from = at;
      });
    }
    return out;
  }

  /** What `now` itself put in after a block stands before what `theirs` puts in there. */
  #past(N: readonly number[], anchor: number | null, fromN: ReadonlyMap<number, number>, taken: ReadonlySet<number>): number | null {
    let k = anchor === null ? -1 : N.indexOf(anchor);
    while (k + 1 < N.length && !fromN.has(N[k + 1] as number) && !taken.has(N[k + 1] as number)) k++;
    return k < 0 ? null : (N[k] as number);
  }
  #near(N: readonly number[], k: number, anchor: number | null): boolean {
    return N.indexOf(k) === (anchor === null ? 0 : N.indexOf(anchor) + 1);
  }
  /** Where a container's blocks begin, after its properties. */
  #start(c: number, N: readonly number[]): number | ((xml: string) => XmlSplice) {
    const { t } = this.#n.n;
    if (N[0] !== undefined) return elementRange(t, N[0]).from;
    if (t.kind[c] === TOKEN.empty) {
      const { from, to } = elementRange(t, c);
      const tag = t.source.slice(from, to);
      const name = /^<([^\s/>]+)/u.exec(tag)?.[1] ?? "";
      return (xml) => ({ from, to, text: `${tag.replace(/\s*\/>$/u, ">")}${xml}</${name}>` });
    }
    const props = children(this.#n.n, c).filter((k) => /Pr$|^w:tblGrid$/u.test(this.#n.n.name[k] ?? "")).at(-1);
    return props === undefined ? (t.start[c + 1] ?? 0) : elementRange(t, props).to;
  }
  /** A cell, a note and a page head end in a paragraph: the last one stays, with nothing in it. */
  #keepLast(c: number, N: readonly number[], gone: Set<number>, after: ReadonlyMap<number | null, string[]>): void {
    if (!/^w:(?:tc|hdr|ftr|footnote|endnote|body|sdtContent)$/u.test(this.#n.n.name[c] ?? "")) return;
    const last = N.findLast((k) => !gone.has(k));
    const lastIn = [...after].filter(([k]) => k === null || last === undefined || N.indexOf(k) >= N.indexOf(last)).at(-1)?.[1].at(-1);
    const ends = lastIn === undefined ? last !== undefined && this.#n.n.name[last] === "w:p" : /(?:<\/w:p>|<w:p\b[^>]*\/>)$/u.test(lastIn);
    if (ends || N.length === 0) return;
    const p = N.findLast((k) => this.#n.n.name[k] === "w:p");
    if (p === undefined || !gone.delete(p)) return;
    const { from, to } = elementRange(this.#n.n.t, p);
    const pPr = child(this.#n.n, p, "w:pPr");
    this.splices.push({ from, to, text: `<w:p>${pPr < 0 ? "" : this.#n.source(pPr)}</w:p>` });
  }

  #stamped(xml: string): string {
    if (this.#ask.stamp === null) return xml;
    if (xml.includes("<w:sectPr")) this.untracked.add("the pages of a section");
    return written(xml, this.#ask.stamp, () => this.#carry.next());
  }
  /** Whether all of a paragraph, a row or a table is one that a pending change put in. */
  #isPutIn(z: number): boolean {
    const { n } = this.#n;
    if (n.name[z] === "w:tbl") return children(n, z).every((r) => n.name[r] !== "w:tr" || this.#isPutIn(r));
    if (n.name[z] === "w:tr") return child(n, child(n, z, "w:trPr"), "w:ins") >= 0;
    if (n.name[z] !== "w:p" || paraOf(n, z).mark?.kind !== "ins") return false;
    return !/<w:(?:t|delText|drawing|pict|object)\b/u.test(this.#n.source(z).replace(/<w:ins\b[^>]*[^/]>.*?<\/w:ins>/gsu, ""));
  }
  /** `x`: what it is in `base`: one that waits there whole, as new or struck, is not struck again: `theirs` decided it. */
  #out(z: number, x: number | undefined): void {
    const { from, to } = elementRange(this.#n.n.t, z);
    const stamp = x !== undefined && this.#waits(this.#b, x) && this.#waits(this.#n, z) ? null : this.#ask.stamp;
    this.#drop(from, to);
    const xml = this.#n.source(z);
    if (xml.includes("<w:sectPr")) this.untracked.add("the pages of a section");
    const move = this.#moves.get(z);
    if (stamp !== null && move !== undefined) return void this.splices.push({ from, to, text: movedHalf(xml, "From", move, stamp, () => this.#carry.next()) });
    // What a pending change put in and `theirs` has no more was rejected there, of which Word keeps no change.
    const isRejected = stamp !== null && this.#isPutIn(z);
    if (isRejected) this.untracked.add(DECIDED);
    if (stamp !== null && !isRejected && /^<w:(?:p|tbl|tr|tc|sdt)\b/u.test(xml)) this.splices.push({ from, to, text: struck(xml, stamp, () => this.#carry.next()) });
    else this.splices.push({ from, to, text: halves(xml) });
  }
  /** What was to change inside a stretch goes with it. */
  #drop(from: number, to: number): XmlSplice[] {
    const inside = this.splices.filter((s) => s.from >= from && s.to <= to && s.to > from && s.from < to);
    for (const s of inside) this.splices.splice(this.splices.indexOf(s), 1);
    return inside;
  }
  /** By a paragraph of `now` that a tracked move takes elsewhere, the move's name. */
  readonly #moves = new Map<number, string>();
  /** Its other half, where Word's own move can hold it and nothing changes in it; null for any other block. */
  #movedWhole(z: number): string | null {
    const { n } = this.#n;
    const { stamp } = this.#ask;
    const { from, to } = elementRange(n.t, z);
    const isTouched = this.splices.some((s) => s.from >= from && s.to <= to && s.to > from && s.from < to);
    if (stamp === null || n.name[z] !== "w:p" || isTouched || !movesMarked(n, z)) return null;
    const name = `move${String(this.#carry.next())}`;
    this.#moves.set(z, name);
    return movedHalf(this.#n.source(z), "To", name, stamp, () => this.#carry.next());
  }
  /** A block of `now` with all that changes in it, on its way to another place. */
  #moved(z: number): string {
    const { from, to } = elementRange(this.#n.n.t, z);
    const inside = this.#drop(from, to).map((s) => ({ ...s, from: s.from - from, to: s.to - from }));
    return spliceXml(this.#n.source(z), inside.sort((p, q) => p.from - q.from));
  }
  #brought(y: number, into: number): string {
    if (this.#t.n.name[y] === "w:p" && MOVED.test(this.#t.source(y))) return this.#stamped(this.#withMarks(y, this.#carry.element(this.#t.n, this.#t.story.part, y, this.#n.story.part)));
    for (const [name, h] of this.#handedOn()) if (h.to === y) this.#carry.hands(name, h.idThere, h.id);
    const own = this.#ask.whole(() => this.#likeNeighbour(y) ?? this.#own(y, this.#carry.element(this.#t.n, this.#t.story.part, y, this.#n.story.part)));
    const xml = this.#t.n.name[y] === "w:tr" ? this.#fit(own, into) : this.#ask.only === null && sectionOf(this.#t, y) >= 0 ? withSection(own, this.#endOf("theirs", y)) : own;
    return this.#stamped(xml);
  }

  /** A paragraph of `theirs`, as markup, without what its style gives it all the same. */
  #own(y: number, xml: string): string {
    const twice = this.#t.n.name[y] === "w:p" ? this.#t.twice(y) : new Set<string>();
    if (twice.size === 0) return xml;
    const { open, pPr, rest } = headOf(xml);
    return `${open}${wrapped("pPr", propsIn(pPr).filter((p) => !twice.has(p.name)), pPr)}${rest}`;
  }

  /** A paragraph on its way elsewhere with the marks of the move that stand beside it. */
  #withMarks(y: number, xml: string): string {
    const { before, after } = this.#t.loose([y]);
    const markup = (some: readonly number[]): string => some.map((el) => this.#carry.element(this.#t.n, this.#t.story.part, el, this.#n.story.part)).join("");
    const { open, pPr, rest } = headOf(xml);
    return before.length + after.length === 0 ? xml : `${open}${pPr}${markup(before)}${rest.replace(/<\/w:p>$/u, "")}${markup(after)}</w:p>`;
  }

  /**
   * A new paragraph that looks as one beside it does in `theirs` looks as that one does in `now`: what the program that
   * wrote `theirs` put into every paragraph stays there. Null where none beside it has its look, or it holds more than words.
   */
  #likeNeighbour(y: number): string | null {
    const [t, n] = [this.#t, this.#n];
    if (t.n.name[y] === "w:tr" && this.#ask.anew) return this.#likeRow(y);
    if (t.n.name[y] !== "w:p") return null;
    const beside = this.#alikeBeside(y);
    return beside === null ? null : paragraphLike(t.version(y), this.#b.version(beside.from), t.version(beside.like), n.version(beside.to), this.#carry, this.#ask);
  }
  /** A paragraph beside one of `theirs` that has its look there, with what it is in `base` and in `now`. */
  #alikeBeside(y: number): { readonly from: number; readonly like: number; readonly to: number } | null {
    const [t, n] = [this.#t, this.#n];
    const kids = children(t.n, t.n.t.parent[y] ?? -1).filter((k) => t.n.name[k] === "w:p");
    const at = kids.indexOf(y);
    const own = keyOf(t.version(y).own);
    for (let d = 1; d <= NEAR; d++)
      for (const k of [at - d, at + d]) {
        const like = kids[k];
        const [from, to] = like === undefined ? [] : this.#before(like);
        if (like === undefined || from === undefined || to === undefined || this.#b.n.name[from] !== "w:p" || n.n.name[to] !== "w:p" || keyOf(t.version(like).own) !== own) continue;
        return { from, like, to };
      }
    return null;
  }
  /**
   * A new row in a table that both have, written by a program that writes tables its own way: a row of `now` beside it,
   * each cell with the words of the new one's and what was set on that alone. Null where no row beside it has its cells.
   */
  #likeRow(y: number): string | null {
    const [b, t, n] = [this.#b, this.#t, this.#n];
    const cells = (s: Side, row: number): number[] => children(s.n, row).filter((k) => s.n.name[k] === "w:tc");
    const paras = (s: Side, cell: number): number[] => children(s.n, cell).filter((k) => s.n.name[k] !== "w:tcPr");
    const spans = (s: Side, row: number): string => cells(s, row).map((c) => `${s.look(c).get("columns covered") ?? ""}/${s.look(c).get("joined downwards") ?? ""}`).join();
    const rows = children(t.n, t.n.t.parent[y] ?? -1).filter((k) => t.n.name[k] === "w:tr");
    const at = rows.indexOf(y);
    for (const k of [at - 1, at + 1, at - 2, at + 2]) {
      const like = rows[k];
      const [from, to] = like === undefined ? [] : this.#before(like);
      if (like === undefined || from === undefined || to === undefined) continue;
      if (new Set([spans(t, y), spans(t, like), spans(b, from), spans(n, to)]).size > 1 || t.look(y).get("header row") !== t.look(like).get("header row")) continue;
      const [C, L, B, N] = [cells(t, y), cells(t, like), cells(b, from), cells(n, to)];
      if (C.some((c) => paras(t, c).some((p) => t.n.name[p] !== "w:p"))) return null;
      const made = C.map((c, i): string | null => {
        const [x, z] = [B[i] as number, N[i] as number];
        const [px, pz] = [paras(b, x).find((p) => b.n.name[p] === "w:p"), paras(n, z).find((p) => n.n.name[p] === "w:p")];
        if (px === undefined || pz === undefined) return null;
        const pr = (s: Side, cell: number): string => (child(s.n, cell, "w:tcPr") < 0 ? "" : s.source(child(s.n, cell, "w:tcPr")));
        const turns = turnsOf(b.look(x), t.look(c)).filter((turn) => !this.#ask.habit(turn));
        const own = patched("tcPr", { base: pr(b, x), theirs: pr(t, c), now: pr(n, z) }, elementsOf("tcPr", turns), "theirs").xml;
        const there = L[i] === undefined ? undefined : paras(t, L[i]).find((p) => t.n.name[p] === "w:p");
        const words = paras(t, c).map((p) => paragraphLike(t.version(p), b.version(px), t.version(there ?? p), n.version(pz), this.#carry, this.#ask) ?? this.#carry.element(t.n, t.story.part, p, n.story.part));
        return `<w:tc>${own}${words.join("")}</w:tc>`;
      });
      if (made.includes(null)) return null;
      const trPr = child(n.n, to, "w:trPr");
      return `<w:tr>${trPr < 0 ? "" : n.source(trPr)}${made.join("")}</w:tr>`;
    }
    return null;
  }
  /** What a block of `theirs` is in `base` and in `now`. */
  #before(y: number): [number, number | undefined] | [] {
    this.#fromTheirs ??= new Map([...this.#kin.theirs].map(([x, z]) => [z, x] as const));
    const x = this.#fromTheirs.get(y);
    return x === undefined ? [] : [x, this.#kin.now.get(x)];
  }
  #fromTheirs: Map<number, number> | null = null;

  /** Whether a pending change put in or struck a paragraph's end, or a row, in one of the two and not in the other, as Enter in an empty line. */
  #marked(x: number, y: number): boolean {
    const name = this.#b.n.name[x];
    if ((name !== "w:p" && name !== "w:tr") || !(this.#ask.revised && this.#asked(x, y, false))) return false;
    const mark = (s: Side, el: number): string => (name === "w:p" ? MARKED : MARKED_ROW).exec(s.source(el))?.[1] ?? "";
    return mark(this.#b, x) !== mark(this.#t, y);
  }
  /** Tables of `now` that take other widths of their columns, which each cell says too. */
  readonly #widened = new Set<number>();

  /** A note that one side took out with its mark, the other side having written in it. */
  lostNote(x: number, y: number | undefined, z: number | undefined): void {
    const [s, el, side] = y !== undefined ? ([this.#t, y, "theirs"] as const) : ([this.#n, z ?? -1, "now"] as const);
    if (el < 0 || (this.#ask.only !== null && side === "theirs") || this.#same(this.#b, x, s, el)) return;
    const paras = (of: Side, note: number): number[] => children(of.n, note).filter((k) => of.n.name[k] === "w:p");
    const [was, is] = [paras(this.#b, x), paras(s, el)];
    const met = (k: number): Met => ({ base: was[k] ?? null, theirs: side === "theirs" ? (is[k] ?? null) : null, now: side === "now" ? (is[k] ?? null) : null });
    const more = Array.from({ length: Math.max(was.length, is.length) - 1 }, (_, k) => met(k + 1));
    this.clashes.push({ ...met(0), more, stands: side === "theirs" ? "now" : "theirs" });
  }

  /** The cell that a control stands round; any other block itself. */
  #cellIn(s: Side, el: number): number {
    const cell = s.n.name[el] === "w:sdt" ? child(s.n, child(s.n, el, "w:sdtContent"), "w:tc") : -1;
    return cell < 0 ? el : cell;
  }

  /** One block that all three have. */
  *#node(x: number, y: number, z: number, outer: boolean): Steps<void> {
    const [b, t, n] = [this.#b, this.#t, this.#n];
    // A control that stands round a cell in one file alone, as an editor writes none there, is none of the cell's own.
    const inner = [[b, x], [t, y], [n, z]].map(([side, el]) => this.#cellIn(side as Side, el as number)) as [number, number, number];
    if (inner.some((c, k) => c !== [x, y, z][k]) && [[b, x], [t, y], [n, z]].some(([side, el]) => (side as Side).n.name[el as number] === "w:tc")) return yield* this.#node(...inner, outer);
    const name = n.n.name[z];
    const { lines } = this.#kin;
    if (name !== "w:tbl" && name !== "w:sdt" && !this.#ask.remarked.has(y) && !this.#marked(x, y) && !this.#widened.has(n.n.t.parent[z] ?? -1) && lines.base.has(x) && !this.#holds.base.has(x) && !this.#holds.theirs.has(y) && !struckOtherwise(b.source(x), t.source(y))) return;
    if (b.source(x) === t.source(y) && b.leads(x) === t.leads(y) && !this.#ask.remarked.has(y)) return;
    const whole = this.#asked(x, y, outer);
    if (new Set([b.n.name[x], t.n.name[y], name]).size > 1) return this.#reframed(x, y, z, whole);
    if (name === "w:p") return this.#paragraph(x, y, z, whole);
    if (name === "w:sdt") {
      return yield* this.#control(x, y, z, whole);
    }
    if (name === "w:gridCol" || name === "w:customXml") return void (whole && this.#replaced(x, y, z, { base: x, theirs: y, now: z }));
    const kind: Kind = name === "w:tbl" ? "tblPr" : name === "w:tr" ? "trPr" : "tcPr";
    this.#properties(kind, x, y, z, whole);
    if (name === "w:tbl") return yield* this.#table(x, y, z, whole);
    if (name === "w:tr") return yield* this.#row(x, y, z, whole);
    yield* this.container(x, y, z, whole);
  }

  /** A control round blocks: its words as those of any lines, or the value it holds whole. */
  *#control(x: number, y: number, z: number, whole: boolean): Steps<void> {
    const [b, t, n] = [this.#b, this.#t, this.#n];
    const content = (s: Side, el: number): number => child(s.n, el, "w:sdtContent");
    const pr = (s: Side, el: number): number => child(s.n, el, "w:sdtPr");
    const [cb, ct, cn] = [content(b, x), content(t, y), content(n, z)];
    const [p, q, r] = [b.control(x), t.control(y), n.control(z)];
    const met = { base: this.#paraIn(b, x), theirs: this.#paraIn(t, y), now: this.#paraIn(n, z) };
    const kids = (s: Side, c: number): number[] => children(s.n, c).filter((k) => BLOCKS.has(s.n.name[k] ?? ""));
    /** Both sides wrote all of its paragraphs anew, so that nothing of `base` is left to put one's words beside the other's. */
    const isAnew = (): boolean =>
      new Set([p.value, q.value, r.value]).size === 3 && this.#paired(b, kids(b, cb), t, kids(t, ct), this.#kin.theirs, this.#kin.lines.theirs).size === 0 && this.#paired(b, kids(b, cb), n, kids(n, cn), this.#kin.now, this.#kin.lines.now).size === 0;
    if (cb < 0 || ct < 0 || cn < 0 || (![p, q, r].some((c) => c.whole) && !isAnew())) {
      if (whole) this.#replaced(pr(b, x), pr(t, y), pr(n, z), met);
      if (cb >= 0 && ct >= 0 && cn >= 0) yield* this.container(cb, ct, cn, whole);
      return;
    }
    if (p.value === q.value || q.value === r.value) return p.value === q.value ? yield* this.container(cb, ct, cn, whole) : undefined;
    if (!whole && this.#ask.only?.revisions.size === 0) return;
    if (p.value !== r.value) {
      this.clashes.push(met);
      if (this.#ask.prefer === "now") return;
    }
    const at = elementRange(n.n.t, pr(n, z));
    const opened = openedAs(n.source(pr(n, z)), t.source(pr(t, y)));
    const splices = this.splices.length;
    if (p.value === r.value) yield* this.container(cb, ct, cn, whole);
    else {
      const paras = (s: Side, c: number): number[] => {
        const some = kids(s, c);
        return some.length === 1 && s.n.name[some[0] ?? -1] === "w:tc" ? paras(s, some[0] as number) : some;
      };
      const [[py, ...moreT], [pz, ...moreN]] = [paras(t, ct), paras(n, cn)];
      // All of what `now` gave it goes for what `theirs` did.
      const m = py === undefined || pz === undefined || moreT.length + moreN.length > 0 || t.n.name[py] !== "w:p" || n.n.name[pz] !== "w:p" ? null : mergedParagraph(n.version(pz), t.version(py), n.version(pz), this.#carry, { ...this.#ask, only: null, prefer: "theirs", box: (_, box) => this.#carry.element(t.n, t.story.part, box, n.story.part) });
      if (m === null) this.splices.push({ ...elementRange(n.n.t, cn), text: this.#carry.element(t.n, t.story.part, ct, n.story.part) });
      else if (m.xml !== null) this.splices.push({ ...elementRange(n.n.t, pz as number), text: m.xml });
      if (m === null) this.untracked.add("a link or a control");
    }
    if (!whole && this.splices.length === splices) return;
    if (q.tick) this.untracked.add("a tick");
    if (opened !== n.source(pr(n, z))) this.splices.push({ ...at, text: opened });
  }

  /** A text box that all three have, as markup: its paragraphs made one, in each form in which the file holds it. */
  #box(x: number, y: number, z: number, outer: boolean): string {
    const [b, t, n] = [this.#b, this.#t, this.#n];
    const { only } = this.#ask;
    const whole = only === null || (outer && !this.#kin.lines.base.has(this.#paraOf(x))) || within(only.boxes.base, b, x) || within(only.boxes.theirs, t, y);
    /** The texts of its shapes in the form that is read, and those in the forms beside it. */
    const texts = (s: Side, el: number): { readonly read: number[]; readonly beside: number[] } => {
      const out = { read: [] as number[], beside: [] as number[] };
      const walk = (at: number, isBeside: boolean): void => {
        if (s.n.name[at] === "w:txbxContent") return void out[isBeside ? "beside" : "read"].push(at);
        for (const k of children(s.n, at)) walk(k, isBeside || otherForm(s.n, k));
      };
      walk(el, false);
      return out;
    };
    const [B, T, N] = [texts(b, x), texts(t, y), texts(n, z)];
    const others = this.splices.splice(0);
    const each = (some: readonly number[], of: "read" | "beside"): void =>
      some.forEach((into, k) => {
        const [was, is] = [B, T].map((all) => (all[of].length === some.length ? all[of][k] : all.read[k % Math.max(1, all.read.length)]));
        if (was !== undefined && is !== undefined) atOnce(this.container(was, is, into, whole));
      });
    each(N.read, "read");
    // Each form says the same, and is told once.
    const told = this.clashes.length;
    each(N.beside, "beside");
    this.clashes.length = told;
    const { from } = elementRange(n.n.t, z);
    const inside = this.splices.splice(0).map((s) => ({ ...s, from: s.from - from, to: s.to - from }));
    this.splices.push(...others);
    return spliceXml(n.source(z), inside.sort((p, q) => p.from - q.from));
  }
  /** The paragraph of `base` that a text box stands in. */
  #paraOf(el: number): number {
    let at = el;
    while (at >= 0 && this.#b.n.name[at] !== "w:p") at = this.#b.n.t.parent[at] ?? -1;
    return at;
  }
  /** Whether a text box in a paragraph is asked for. */
  #within(x: number, y: number): boolean {
    const { only } = this.#ask;
    return only !== null && (within(only.boxes.base, this.#b, x) || within(only.boxes.theirs, this.#t, y));
  }

  /** A control that stands round its paragraph in one version and in it in another: the paragraphs, with it in both. */
  #reframed(x: number, y: number, z: number, whole: boolean): void {
    if (!whole) return;
    const at = (s: Side, el: number, side: string) => {
      const p = this.#paraIn(s, el);
      return { ...s.version(p), ...(p === el ? {} : { round: roundOf(s, el, side) }) };
    };
    const [b, t, n] = [this.#b, this.#t, this.#n];
    const m = mergedParagraph(at(b, x, "b"), at(t, y, "t"), at(n, z, "n"), this.#carry, { ...this.#ask, only: null, box: (p, q, r) => this.#box(p, q, r, true) });
    const p = this.#paraIn(n, z);
    if (m.clash) this.clashes.push({ base: this.#paraIn(b, x), theirs: this.#paraIn(t, y), now: p, ...(m.stands === null ? {} : { stands: m.stands }) });
    for (const what of m.untracked) this.untracked.add(what);
    if (m.xml !== null) this.splices.push({ ...elementRange(n.n.t, p), text: m.xml });
    const { from } = elementRange(n.n.t, z);
    if (m.round !== undefined) this.splices.push({ from, to: n.n.t.start[child(n.n, z, "w:sdtContent") + 1] ?? from, text: m.round });
  }

  /** The last line of its container that one side took out is there without words: what the other said to it stands with them. */
  #emptied(x: number, y: number, z: number): boolean {
    const [b, t, n] = [this.#b, this.#t, this.#n];
    const { newer } = this.#ask;
    // One whose words are struck, pending, has them still.
    const isEmpty = (s: Side, el: number): boolean => this.#words(s, el, true) === "\u0002";
    if (isEmpty(b, x) || isEmpty(t, y) === isEmpty(n, z)) return false;
    const stands = isEmpty(t, y) ? "now" : "theirs";
    if (!(stands === "now" ? newer.now.has(z) : newer.theirs.has(y))) return false;
    this.clashes.push({ base: x, theirs: y, now: z, stands });
    if (stands === "now") return true;
    this.#ask.back(y);
    this.splices.push({ ...elementRange(n.n.t, z), text: this.#brought(y, n.n.t.parent[z] ?? -1) });
    return true;
  }

  #handed: ReadonlyMap<string, Handed> | null = null;
  /** The bookmarks that `theirs` has round words in another line than `base`, and `now` as `base`: they go with their words. */
  #handedOn(): ReadonlyMap<string, Handed> {
    if (this.#handed !== null) return this.#handed;
    const out = new Map<string, Handed>();
    const isAll = this.#ask.only === null && this.#ask.stamp === null;
    const [inB, inT, inN] = (isAll ? [this.#b, this.#t, this.#n] : []).map(bookmarksWhole);
    for (const [name, { line: x, words }] of inB ?? []) {
      const [y, z, to, from] = [this.#kin.theirs.get(x), this.#kin.now.get(x), inT?.get(name), inN?.get(name)];
      if (to === undefined || from === undefined || z !== from.line || y === to.line || words !== from.words) continue;
      // A line that is taken out goes only where `now` has it as it was.
      if (y === undefined && (!this.#told("base", x) || !this.#same(this.#b, x, this.#n, z))) continue;
      out.set(name, { from: z, to: to.line, id: from.id, idThere: to.id });
    }
    return (this.#handed = out);
  }
  /** What some lines of `theirs`, which come in the place of these of `now`, get of bookmarks from others, and what goes from them. */
  #handing(theirs: readonly number[], now: readonly number[]): Required<Pick<Asking, "comes" | "goes">> {
    const all = [...this.#handedOn()];
    const isAmong = (h: Handed): readonly [boolean, boolean] => [theirs.includes(h.to), now.includes(h.from)];
    return {
      comes: new Map(all.flatMap(([name, h]) => ((is) => (is[0] && !is[1] ? [[name, h.id] as const] : []))(isAmong(h)))),
      goes: new Set(all.flatMap(([name, h]) => ((is) => (is[1] && !is[0] ? [name] : []))(isAmong(h)))),
    };
  }

  #paragraph(x: number, y: number, z: number, whole: boolean): void {
    const { only, ...ask } = this.#ask;
    if (!whole && (only === null || only.revisions.size === 0) && !this.#ask.remarked.has(y) && !this.#ending.has(y) && !this.#within(x, y)) return;
    const [b, t, n] = [this.#b, this.#t, this.#n];
    if (whole && this.#emptied(x, y, z)) return;
    const m = mergedParagraph(b.version(x), t.version(y), n.version(z), this.#carry, { ...ask, ...(whole ? this.#handing([y], [z]) : {}), endStays: this.#endsElsewhere.has(y), only: whole ? null : (only?.revisions ?? null), box: (p, q, r) => this.#box(p, q, r, whole) });
    const met = { base: x, theirs: y, now: z };
    if (m.clash) this.clashes.push({ ...met, ...(m.stands === null ? {} : { stands: m.stands }) });
    for (const what of m.untracked) this.untracked.add(what);
    const old = n.source(z);
    const xml = this.#sectioned(x, y, z, m.xml ?? old, whole);
    if (xml !== (m.xml ?? old)) this.untracked.add("the pages of a section");
    if (xml === old) return;
    // Its number and its style, and whether a pending change strikes it: a struck item counts no more.
    const numbered = (x: string): string => `${(/<w:(?:numPr>.*?<\/w:numPr>|pStyle\b[^>]*>)/gsu.exec(x) ?? []).join("")} ${MARKED.exec(x)?.[1] ?? ""}`;
    if (old.includes("<w:bookmarkStart") || numbered(old) !== numbered(xml)) this.renumbers = true;
    const splice = { ...elementRange(n.n.t, z), text: xml };
    this.splices.push(splice);
    this.#leaves(z, (sect) => this.#instead(splice, withSection(xml, sect)));
  }

  /** An element whose three versions differ whole or not at all. */
  #replaced(x: number, y: number, z: number, met: Met): void {
    const [b, t, n] = [this.#b, this.#t, this.#n];
    if (x < 0 || y < 0 || z < 0 || canonical(b.n, x) === canonical(t.n, y) || canonical(t.n, y) === canonical(n.n, z)) return;
    if (canonical(b.n, x) !== canonical(n.n, z)) {
      this.clashes.push(met);
      if (this.#ask.prefer === "now") return;
    }
    if (n.n.name[z] === "w:sdtPr") this.untracked.add("a link or a control");
    this.splices.push({ ...elementRange(n.n.t, z), text: this.#carry.element(t.n, t.story.part, y, n.story.part) });
  }

  #properties(kind: Kind, x: number, y: number, z: number, whole: boolean): void {
    const [b, t, n] = [this.#b, this.#t, this.#n];
    const turns = turnsOf(b.look(x), t.look(y)).filter((turn) => !this.#ask.habit(turn));
    const of = (s: Side, el: number): string => {
      const pr = child(s.n, el, `w:${kind}`);
      return pr < 0 ? "" : s.source(pr);
    };
    const now = of(n, z);
    const wide = kind === "tcPr" && this.#widened.has(n.n.t.parent[n.n.t.parent[z] ?? -1] ?? -1) && whole;
    const decided = decidedIn(of(b, x), of(t, y), whole ? null : (this.#ask.only?.revisions ?? null));
    if (decided.size === 0 && !wide && (!whole || turns.length === 0)) return;
    const mapped = (p: Prop): string => this.#carry.loose(p.xml, t.story.part, n.story.part);
    const p = patched(kind, { base: of(b, x), theirs: of(t, y), now }, new Set([...elementsOf(kind, turns), ...decided, ...(wide ? ["w:tcW"] : [])]), this.#ask.prefer, mapped);
    if (p.clash) this.clashes.push({ base: x, theirs: y, now: z });
    if (!p.changed) return;
    // What waits as a tracked change in `theirs` waits here too.
    const isDecided = [...decided].some((name) => !propsIn(of(t, y)).some((q) => q.name === name));
    if (isDecided || decided.size === 0) this.untracked.add(isDecided ? DECIDED : "the look of a table");
    const pr = child(n.n, z, `w:${kind}`);
    if (pr >= 0) this.splices.push({ ...elementRange(n.n.t, pr), text: p.xml });
    else {
      const at = n.n.t.start[z + 1] ?? 0;
      this.splices.push({ from: at, to: at, text: p.xml });
    }
  }

  /** The columns of a table by their cells, where every row of it has one cell for each. */
  #columns(s: Side, table: number): string[][] | null {
    const rows = children(s.n, table).filter((k) => s.n.name[k] === "w:tr");
    const grid = child(s.n, table, "w:tblGrid");
    const n = grid < 0 ? 0 : children(s.n, grid).filter((k) => s.n.name[k] === "w:gridCol").length;
    const out: string[][] = Array.from({ length: n }, () => []);
    for (const r of rows) {
      const cells = children(s.n, r).filter((k) => s.n.name[k] === "w:tc");
      if (cells.length !== n) return null;
      cells.forEach((c, k) => out[k]?.push(this.#words(s, c)));
    }
    return n === 0 ? null : out;
  }
  /** Which column of the table `x` of `base` is which of `other` on a side, by the rows that both have; null where it cannot be told. */
  #sameColumns(x: number, a: string[][] | null, s: Side, other: number, b: string[][] | null, of: ReadonlyMap<number, number>): Map<number, number> | null {
    if (a === null || b === null) return null;
    if (a.length === b.length) return new Map(a.map((_, k) => [k, k] as const));
    const rows = (side: Side, table: number): number[] => children(side.n, table).filter((k) => side.n.name[k] === "w:tr");
    const [before, after] = [rows(this.#b, x), rows(s, other)];
    const both = before.flatMap((r, i) => {
      const k = after.indexOf(of.get(r) ?? -1);
      return k < 0 ? [] : [[i, k] as const];
    });
    const item = (words: string, at: number): Item => ({ at, kind: "text", words, markup: "", of: -1, id: null, before: null });
    const read = (cells: readonly string[], which: 0 | 1): string => (both.length === 0 ? cells : both.map((pair) => cells[pair[which]] ?? "")).join("\u0002");
    return new Map(pairLines(a.map((c, k) => item(read(c, 0), k)), b.map((c, k) => item(read(c, 1), k))).of);
  }
  #byColumn = new Map<number, { readonly theirs: Map<number, number>; readonly now: Map<number, number> }>();

  *#table(x: number, y: number, z: number, whole: boolean): Steps<void> {
    const [b, t, n] = [this.#b, this.#t, this.#n];
    const [cb, ct, cn] = [this.#columns(b, x), this.#columns(t, y), this.#columns(n, z)];
    const [theirs, now] = [this.#sameColumns(x, cb, t, y, ct, this.#kin.theirs), this.#sameColumns(x, cb, n, z, cn, this.#kin.now)];
    const grid = (s: Side, el: number): number => child(s.n, el, "w:tblGrid");
    const twins = theirs === null || now === null ? new Map<number, number>() : this.#twins(x, theirs, now);
    // Widths that wait as a tracked change, for a column struck or put in, come as they are in `theirs`, and go as they went there.
    const [wb, wt, wn] = [grid(b, x), grid(t, y), grid(n, z)];
    const waits = (s: Side, g: number): boolean => s.source(g).includes("<w:tblGridChange");
    const asThere = whole && wb >= 0 && wt >= 0 && wn >= 0 && waits(t, wt) !== waits(b, wb) && canonical(b.n, wb) === canonical(n.n, wn);
    if (asThere) {
      this.splices.push({ ...elementRange(n.n.t, wn), text: this.#carry.element(t.n, t.story.part, wt, n.story.part) });
      this.#widened.add(z);
    }
    if (theirs !== null && now !== null) {
      this.#byColumn.set(x, { theirs, now });
      const [gb, gt, gn] = [grid(b, x), grid(t, y), grid(n, z)];
      const by = (from: number[], to: number[], columns: ReadonlyMap<number, number>): Map<number, number> =>
        new Map([...columns].flatMap(([i, j]) => (from[i] === undefined || to[j] === undefined ? [] : [[from[i], to[j]] as const])));
      const cols = (s: Side, g: number): number[] => (g < 0 ? [] : children(s.n, g).filter((k) => s.n.name[k] === "w:gridCol"));
      for (const [j, k] of twins) {
        const [col, mine] = [cols(t, gt)[j], cols(n, gn)[k]];
        if (col !== undefined && mine !== undefined) this.#sameColumn.set(col, mine);
      }
      const before = this.splices.length;
      // A column that is struck stands until that is decided.
      const struckOne = this.#ask.stamp !== null && cb !== null && theirs.size < cb.length;
      if (!asThere && gb >= 0 && gt >= 0 && gn >= 0 && whole && !struckOne && ct !== null && cb !== null && (ct.length !== cb.length || turnsOf(b.look(x), t.look(y)).some((turn) => turn.name === "column widths" && !this.#ask.habit(turn))))
        yield* this.container(gb, gt, gn, whole, { theirs: by(cols(b, gb), cols(t, gt), theirs), now: by(cols(b, gb), cols(n, gn), now) });
      if (this.splices.length > before) this.#widened.add(z);
      if (this.splices.length > before || (struckOne && !asThere)) this.untracked.add("the widths of a table's columns");
    }
    if (theirs !== null && now !== null && cb !== null && ct !== null && cn !== null) this.#fitted.set(z, fitting(theirs, now, twins, ct.length, cn.length));
    yield* this.container(x, y, z, whole);
    this.#ownRows(x, y, z);
  }
  /** A column's place in the grid of `theirs`, and its place in that of `now`, where both put the same one in. */
  readonly #sameColumn = new Map<number, number>();
  /** The columns that both put in at one place with the same words, in the rows that both have. */
  #twins(x: number, theirs: ReadonlyMap<number, number>, now: ReadonlyMap<number, number>): Map<number, number> {
    const [t, n] = [this.#t, this.#n];
    const cells = (s: Side, row: number): string[] => children(s.n, row).filter((k) => s.n.name[k] === "w:tc").map((c) => this.#words(s, c).trim());
    const rows = children(this.#b.n, x).flatMap((r) => {
      const [y, z] = [this.#kin.theirs.get(r), this.#kin.now.get(r)];
      return this.#b.n.name[r] !== "w:tr" || y === undefined || z === undefined ? [] : [[cells(t, y), cells(n, z)] as const];
    });
    const [ofT, ofN] = [new Set(theirs.values()), new Set(now.values())];
    const past = (side: ReadonlyMap<number, number>, at: number): number => Math.max(-1, ...[...side].filter(([, k]) => k < at).map(([b]) => b));
    const out = new Map<number, number>();
    for (let j = 0; j < (rows[0]?.[0].length ?? 0); j++) {
      if (ofT.has(j)) continue;
      const k = rows[0]?.[1].findIndex((_, i) => !ofN.has(i) && ![...out.values()].includes(i) && past(now, i) === past(theirs, j) && rows.some(([a]) => a[j] !== "") && rows.every(([a, b]) => a[j] === b[i]));
      if (k !== undefined && k >= 0) out.set(j, k);
    }
    return out;
  }
  /** By table of `now`, its columns when all is joined: which each is in `theirs` and in `now`, or in one of them alone. */
  readonly #fitted = new Map<number, readonly Column[]>();
  /** A row that `now` put in has a cell for each column that `theirs` put in, and none for one it took out. */
  #ownRows(x: number, y: number, z: number): void {
    const { n } = this.#n;
    const columns = this.#fitted.get(z);
    if (columns === undefined || columns.every((c) => c.now !== null)) return;
    const known = new Set(children(this.#b.n, x).flatMap((r) => this.#kin.now.get(r) ?? []));
    for (const row of children(n, z)) {
      if (n.name[row] !== "w:tr" || known.has(row)) continue;
      const cells = children(n, row).filter((k) => n.name[k] === "w:tc");
      if (cells.length === 0 || cells.length !== columns.filter((c) => c.now !== null).length) continue;
      cells.forEach((cell, k) => {
        const at = columns.findIndex((c) => c.now === k);
        let xml = "";
        for (let i = at + 1; columns[i]?.now === null; i++) xml += this.#ofColumn(emptied(this.#n.source(cell)), this.#t, y, columns[i]?.theirs ?? -1);
        const { to } = elementRange(n.t, cell);
        if (xml !== "") this.splices.push({ from: to, to, text: xml });
      });
    }
  }
  /** An empty cell for a column that a side put in: where the column waits there, the cell waits under the same name. */
  #ofColumn(xml: string, s: Side, table: number, column: number): string {
    const row = children(s.n, table).find((k) => s.n.name[k] === "w:tr") ?? -1;
    const cell = row < 0 ? undefined : children(s.n, row).filter((k) => s.n.name[k] === "w:tc")[column];
    const mark = cell === undefined ? undefined : /<w:cellIns\b[^>]*>/u.exec(s.source(cell))?.[0];
    const [author, date] = ["author", "date"].map((k) => new RegExp(`\\sw:${k}="([^"]*)"`, "u").exec(mark ?? "")?.[1]);
    return author === undefined ? (s === this.#t ? this.#stamped(xml) : xml) : written(xml, { author: decodeAttribute(author), date: date ?? "" }, () => this.#carry.next());
  }
  /** A row that `theirs` put in, with an empty cell for each column that `now` put in. */
  #fit(xml: string, table: number): string {
    const columns = this.#fitted.get(table);
    const open = /^<[^>]*>/u.exec(xml)?.[0] ?? "";
    const parts = elements(xml.slice(open.length, xml.length - "</w:tr>".length));
    const isCell = (p: string): boolean => /^<w:tc[\s>]/u.test(p);
    const cells = parts.filter(isCell);
    if (columns === undefined || cells.length !== columns.filter((c) => c.theirs !== null).length || columns.every((c) => c.theirs !== null)) return xml;
    const laid = columns.map((c, k) => (c.theirs === null ? this.#ofColumn(emptied(cells[columns.slice(0, k).findLast((d) => d.theirs !== null)?.theirs ?? 0] ?? ""), this.#n, table, c.now ?? -1) : (cells[columns.slice(0, k + 1).filter((d) => d.theirs !== null).length - 1] ?? "")));
    return `${open}${parts.filter((p) => !isCell(p)).join("")}${laid.join("")}</w:tr>`;
  }

  *#row(x: number, y: number, z: number, whole: boolean): Steps<void> {
    const [b, t, n] = [this.#b, this.#t, this.#n];
    const cells = (s: Side, el: number): number[] => children(s.n, el).filter((k) => s.n.name[k] === "w:tc" || s.n.name[k] === "w:sdt");
    const [B, T, N] = [cells(b, x), cells(t, y), cells(n, z)];
    // Cells joined or parted by `theirs`: the row comes as it is there, but where `now` changed it.
    const spans = (s: Side, some: readonly number[]): string => some.map((c) => s.look(this.#cellIn(s, c)).get("columns covered") ?? "1").join();
    const wide = (s: Side, some: readonly number[]): number => some.reduce((sum, c) => sum + Number(s.look(this.#cellIn(s, c)).get("columns covered") ?? 1), 0);
    if (B.length !== T.length && wide(b, B) === wide(t, T) && spans(b, B) !== spans(t, T)) {
      if (!whole) return;
      if (!this.#same(b, x, n, z) || spans(b, B) !== spans(n, N)) {
        this.clashes.push({ base: x, theirs: y, now: z });
        if (this.#ask.prefer === "now" || wide(b, B) !== wide(n, N)) return;
      }
      this.#drop(elementRange(n.n.t, z).from, elementRange(n.n.t, z).to);
      if (this.#ask.stamp !== null) this.untracked.add("cells joined or parted");
      this.splices.push({ ...elementRange(n.n.t, z), text: this.#carry.element(t.n, t.story.part, y, n.story.part) });
      return;
    }
    const columns = this.#byColumn.get(b.n.t.parent[x] ?? -1);
    const by = (to: readonly number[], columnsOf: ReadonlyMap<number, number> | undefined): Map<number, number> =>
      new Map(
        columnsOf === undefined
          ? B.length === to.length
            ? B.map((c, k) => [c, to[k] as number] as const)
            : [...this.#paired(b, B, to === T ? t : n, to, new Map(), new Set())]
          : [...columnsOf].flatMap(([i, j]) => (B[i] === undefined || to[j] === undefined ? [] : [[B[i], to[j]] as const])),
      );
    const [toT, toN] = [by(T, columns?.theirs), by(N, columns?.now)];
    // Words in a new cell of a row that the other side only struck: they stand there, and whoever decides that sees them.
    const goes = (s: Side, el: number): boolean => this.#waits(s, el) && this.#words(s, el).replace(/[\s\u0002]+/gu, "") === "" && !this.#waits(b, x);
    const news = (s: Side, some: readonly number[], of: ReadonlyMap<number, number>): boolean => some.some((c) => ![...of.values()].includes(c) && this.#words(s, c).replace(/[\s\u0002]+/gu, "") !== "");
    if (goes(n, z) && news(t, T, toT)) this.clashes.push({ base: x, theirs: y, now: z, stands: "theirs" });
    else if (goes(t, y) && news(n, N, toN)) this.clashes.push({ base: x, theirs: y, now: z, stands: "now" });
    yield* this.container(x, y, z, whole, { theirs: toT, now: toN });
  }

  /** The pages of a section, each value of its own, as markup; null where nothing changes. Its page heads stay. */
  section(x: number, y: number, z: number, pages: boolean): string | null {
    const [b, t, n] = [this.#b, this.#t, this.#n];
    const turns = pages ? turnsOf(b.pages(x), t.pages(y)).filter((turn) => !this.#ask.habit(turn)) : [];
    const names = new Set(turns.flatMap(({ name }) => PAGES[name.replace(/^~/u, "")] ?? (/ margin$/u.test(name) ? ["w:pgMar"] : [])));
    const el = (s: Side, sect: number, name: string): string => (child(s.n, sect, name) < 0 ? "" : canonical(s.n, child(s.n, sect, name)));
    const theirs = propsIn(t.source(y));
    const now = propsIn(n.source(z));
    let changed = false;
    // A page that somebody proposes, or that `theirs` decided, comes with whose it is or without that.
    if (pages) for (const name of decidedIn(b.source(x), t.source(y))) names.add(name);
    for (const name of names) {
      if (el(b, x, name) === el(t, y, name) || el(t, y, name) === el(n, z, name)) continue;
      if (el(b, x, name) !== el(n, z, name)) {
        this.clashes.push({ base: x, theirs: y, now: z });
        if (this.#ask.prefer === "now") continue;
      }
      changed = true;
      const at = now.findIndex((p) => p.name === name);
      if (at >= 0) now.splice(at, 1);
      const to = theirs.find((p) => p.name === name);
      if (to !== undefined) insert(now, to, SECTION);
    }
    if (this.#heads(x, y, z, now)) changed = true;
    if (!changed) return null;
    const open = /^<[^>]*>/u.exec(n.source(z))?.[0] ?? "<w:sectPr>";
    return `${open.replace(/\s*\/>$/u, ">")}${now.map((p) => p.xml).join("")}</w:sectPr>`;
  }

  /** The page heads and feet that a section shows, by their kind, each with its element and the part it is as `base` calls it. */
  #headsOf(s: Side, sect: number): Map<string, { readonly el: number; readonly part: string; readonly own: string }> {
    const { theirs, now } = this.#ask.heads;
    const as = (part: string): string => (s === this.#b ? part : s === this.#t ? (theirs.get(part) ?? `theirs ${part}`) : (now.get(part) ?? `now ${part}`));
    const rels = relationshipsOf(s.at.doc, s.story.part);
    return new Map(
      children(s.n, sect).flatMap((el) => {
        const name = s.n.name[el] ?? "";
        if (name !== "w:headerReference" && name !== "w:footerReference") return [];
        const own = rels.find((r) => r.id === attr(s.n, el, "r", "id"))?.part ?? "";
        return [[`${name} ${attr(s.n, el, "w", "type") ?? "default"}`, { el, part: as(own), own }] as const];
      }),
    );
  }
  /** The kinds of which `theirs` shows another head than `base`, or none, and that are asked for. */
  #headTurns(B: ReadonlyMap<string, { readonly part: string }>, T: ReadonlyMap<string, { readonly part: string }>): string[] {
    const { only } = this.#ask.heads;
    return [...new Set([...B.keys(), ...T.keys()])].filter((kind) => {
      const [was, is] = [B.get(kind)?.part, T.get(kind)?.part];
      return was !== is && (only === null || only.has(was ?? "") || only.has(is ?? ""));
    });
  }
  /** Puts the heads that `theirs` has a section show into the properties of `now`'s. */
  #heads(x: number, y: number, z: number, now: Prop[]): boolean {
    const [t, n] = [this.#t, this.#n];
    const [B, T, N] = [this.#headsOf(this.#b, x), this.#headsOf(t, y), this.#headsOf(n, z)];
    let changed = false;
    for (const kind of this.#headTurns(B, T)) {
      const [p, q, r] = [B.get(kind), T.get(kind), N.get(kind)];
      if (q?.part === r?.part) continue;
      if (p?.part !== r?.part) {
        const reads = (s: Side, part: string | undefined): string | null => {
          const n = part === undefined ? null : namedPart(s.at.doc, part as PartName);
          return n === null ? null : this.#text(n.t.source);
        };
        // Both put in one that says the same: it is there.
        if (q !== undefined && r !== undefined && reads(t, q.own) === reads(n, r.own)) continue;
        this.clashes.push({ base: x, theirs: y, now: z, head: { base: p?.own ?? null, theirs: q?.own ?? null, now: r?.own ?? null } });
        if (this.#ask.prefer === "now") continue;
      }
      changed = true;
      if (r !== undefined) now.splice(now.findIndex((o) => o.xml === n.source(r.el)), 1);
      if (q === undefined) continue;
      const own = [...this.#ask.heads.now].find(([, as]) => as === q.part)?.[0];
      const id = own === undefined ? undefined : relationshipsOf(n.at.doc, n.story.part).find((rel) => rel.part === own)?.id;
      const [name = "", type = ""] = kind.split(" ");
      const xml = id === undefined ? this.#carry.element(t.n, t.story.part, q.el, n.story.part) : `<${name} w:type="${type}" r:id="${id}"/>`;
      insert(now, { name, xml }, SECTION);
    }
    return changed;
  }

  /** A paragraph of `now`, as markup, with the section it ends as `theirs` has it: another's pages, a new end, or none. */
  #sectioned(x: number, y: number, z: number, xml: string, whole: boolean): string {
    const [b, t, n] = [this.#b, this.#t, this.#n];
    const [p, q, r] = [sectionOf(b, x), sectionOf(t, y), sectionOf(n, z)];
    if (p >= 0 && q >= 0 && r >= 0) {
      const now = this.section(p, q, r, whole);
      return now === null ? xml : xml.replace(n.source(r), () => now);
    }
    if (!whole || (p < 0 && q < 0)) return xml;
    const end = this.#endOf("theirs", y) ?? this.#endOf("now", z);
    return end === null && r < 0 ? xml : withSection(xml, end);
  }
}

/** The paragraph that ends a section, and the properties of that one. */
interface End {
  readonly el: number;
  readonly sect: number;
}
/** The end of one section in each file, null where it has none, and in whose line it stands. */
interface Closing {
  readonly base: End | null;
  readonly theirs: End | null;
  readonly now: End | null;
  readonly goes: "theirs" | "now";
  /** Neither side has it in another line than it was. */
  readonly stays: boolean;
}
const RUN_STRUCK = /<w:(del|moveFrom)\s[^>]*>.*?<\/w:\1>/gsu;
const RUN = /<w:r[\s>].*?<\/w:r>/gsu;
/**
 * Whether the words that wait struck in a line look otherwise in another version of it: no line shows them, so that no
 * change tells it. By run, its letters each with the look they have, however many runs a program writes them in.
 */
function struckOtherwise(was: string, is: string): boolean {
  if (!was.includes("<w:delText") || !is.includes("<w:delText")) return false;
  const looks = (xml: string): string =>
    [...xml.matchAll(RUN_STRUCK)].flatMap(([struck]) =>
      [...struck.matchAll(RUN)].flatMap(([run]) => {
        const look = (/<w:rPr>(.*?)<\/w:rPr>/su.exec(run)?.[1] ?? "").replace(/\s+w:rsid\w*="[^"]*"/gu, "").replace(/\s*\/>/gu, "/>");
        const words = [...run.matchAll(/<w:delText(?:\s[^>]*)?>([^<]*)</gu)].map((m) => m[1] ?? "").join("");
        return [...words].map((letter) => `${letter}${look}`);
      }),
    ).join("\u0000");
  return looks(was) !== looks(is);
}

/** The end of a section in a paragraph; -1 for none. */
const sectionOf = (s: Side, el: number): number => child(s.n, child(s.n, el, "w:pPr"), "w:sectPr");
/** A paragraph that ends this section; null: none. */
const withSection = (paragraph: string, sect: string | null): string => {
  if (sect === null && !paragraph.includes("<w:sectPr")) return paragraph;
  const { open, pPr, rest } = headOf(paragraph);
  return `${open}${sect === null ? wrapped("pPr", propsIn(pPr).filter((p) => p.name !== "w:sectPr"), pPr) : withProp("pPr", pPr, { name: "w:sectPr", xml: sect })}${rest}`;
};

/** Whether a paragraph is one control and nothing beside it. */
const isAloneIn = (s: Side, p: number): boolean => {
  const kids = children(s.n, p).filter((k) => !/^w:(?:pPr|bookmarkStart|bookmarkEnd|proofErr)$/u.test(s.n.name[k] ?? ""));
  return kids.length === 1 && s.n.name[kids[0] ?? -1] === "w:sdt";
};
/** A control round a paragraph as a wrapper of its words. */
const roundOf = (s: Side, sdt: number, side: string): Wrap => {
  const content = child(s.n, sdt, "w:sdtContent");
  const { from } = elementRange(s.n.t, sdt);
  return { name: "w:sdt", open: s.n.t.source.slice(from, s.n.t.start[content + 1] ?? from), close: "</w:sdtContent></w:sdt>", key: `${side}:${String(sdt)}`, rev: null };
};

/** Whether one of some elements of a version is `el` or stands in it. */
const within = (some: ReadonlySet<number>, s: Side, el: number): boolean => [...some].some((k) => k >= el && k <= (s.n.t.pair[el] ?? el));

/** A paragraph's start tag, its properties and what follows them. */
function headOf(xml: string): { readonly open: string; readonly pPr: string; readonly rest: string } {
  const open = (/^<[^>]*>/u.exec(xml)?.[0] ?? "").replace(/\s*\/>$/u, ">");
  const after = xml.endsWith("/>") && !xml.slice(1).includes("<") ? "</w:p>" : xml.slice(/^<[^>]*>/u.exec(xml)?.[0].length ?? 0);
  const [first = ""] = /^\s*<w:pPr\b/u.test(after) ? elements(after.replace(/<\/w:p>$/u, "")) : [];
  return { open, pPr: first, rest: after.slice(after.indexOf(first) + first.length) };
}
const PAGES: Readonly<Record<string, readonly string[]>> = {
  paper: ["w:pgSz"],
  columns: ["w:cols"],
  starts: ["w:type"],
  "page numbers": ["w:pgNumType"],
  "page numbers from": ["w:pgNumType"],
  "line numbers": ["w:lnNumType"],
  "page border": ["w:pgBorders"],
  "first page of its own": ["w:titlePg"],
  "header from the edge": ["w:pgMar"],
  "footer from the edge": ["w:pgMar"],
  gutter: ["w:pgMar"],
  "between columns": ["w:cols"],
  "text on the page": ["w:vAlign"],
};
const SECTION = "headerReference footerReference footnotePr endnotePr type pgSz pgMar paperSrc pgBorders lnNumType pgNumType cols formProt vAlign noEndnote titlePg textDirection bidi rtlGutter docGrid printerSettings sectPrChange".split(" ").map((x) => `w:${x}`);

/** The halves of ranges in a stretch whose other half is not in it: they stay where the stretch was. */
export const halves = (xml: string): string => unclosed(xml).map((x) => x.xml).join("");
function unclosed(xml: string): { readonly xml: string }[] {
  const all = [...xml.matchAll(RANGES)].map((m) => ({ kind: m[1] ?? "", half: m[2], id: m[3], xml: m[0] }));
  return all.filter((x) => !all.some((y) => y.kind === x.kind && y.id === x.id && y.half !== x.half));
}
