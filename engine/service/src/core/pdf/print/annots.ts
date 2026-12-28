// The annotations of a page whose lines went down for a new one: each link, highlight or note goes with the line it
// stands on; and a new contents entry has a link like that of the entry beside it, and a bookmark where that has one.
import type { ObjRef, Rect } from "@agentic-office/types";
import { arrayOf, dictOf, nameOf, numOf, pdfArray, pdfDict, pdfNum, pdfRef, pdfStr, refOf, withKey, type ObjectChange, type ObjectDoc, type PdfValue } from "../objects/index.ts";
import { at, boxOf, resolve, toDisplay, type PdfModel, type PageNode } from "../read/index.ts";
import { textBytes } from "../fill/text-bytes.ts";
import { userBox, userPoint } from "../notes/space.ts";
import { destOf, destPage } from "../read/destinations.ts";
import type { Page } from "../words/page.ts";
import { aimOf, titled, type Aim } from "./aim.ts";
import { Bookmarks, type Bookmark } from "./bookmarks.ts";
import type { Done } from "./done.ts";
import { entryOfLine, figure, type EntryWords, type NewLine } from "./lines.ts";
import type { Like } from "./pattern.ts";
import type { RowAt } from "./rows.ts";
import { movedRect } from "./shift.ts";

/** A page's annotation: as its /Annots lists it, and where it stands now. */
interface OnPage {
  readonly entry: PdfValue;
  readonly dict: ReadonlyMap<string, PdfValue>;
  readonly kind: string | null;
  readonly was: Rect;
  readonly rect: Rect;
}
/** A new entry's link, and the one beside it that it is like. */
export interface NewLink {
  readonly ref: ObjRef;
  readonly of: ObjRef | null;
}
interface Held extends NewLink {
  readonly value: PdfValue;
  readonly fill: (value: PdfValue) => void;
}
/** What a new entry was given as those beside it have it. */
export interface Goes {
  readonly link: boolean;
  readonly bookmark: boolean;
  /** The number its page has, where the line says another. */
  readonly page: number | null;
}

/** The keys that hold points of the page, pair by pair. */
const POINTS = ["QuadPoints", "L", "Vertices", "CL"];
/** What a link is drawn and flagged with. */
const LOOK = ["Type", "Subtype", "Border", "BS", "C", "H", "F"];

/** An annotation's dictionary with all it says of its place `by` further down the page. */
function lowered(doc: ObjectDoc, p: Page, a: OnPage, by: number): PdfValue {
  const [from, to] = [userPoint(p.page, 0, 0), userPoint(p.page, 0, by)];
  const off = [to[0] - from[0], to[1] - from[1]];
  const pairs = (v: PdfValue | null | undefined): PdfValue[] | null =>
    arrayOf(resolve(doc, v))?.map((n, k) => pdfNum(Math.round(1000 * ((numOf(resolve(doc, n)) ?? 0) + (off[k % 2] ?? 0))) / 1000)) ?? null;
  let now: PdfValue = pdfDict(a.dict);
  for (const key of ["Rect", ...POINTS]) {
    const moved = pairs(a.dict.get(key));
    if (moved !== null) now = withKey(now, key, pdfArray(moved));
  }
  const ink = arrayOf(resolve(doc, a.dict.get("InkList")));
  return ink === null ? now : withKey(now, "InkList", pdfArray(ink.map((v) => pdfArray(pairs(v) ?? []))));
}

/** Whether an annotation stands on a row. */
function covers(a: Rect, row: Rect): boolean {
  const y = (a.top + a.bottom) / 2;
  return y > row.top - 1 && y < row.bottom + 1 && a.x0 < row.x1 && a.x1 > row.x0;
}

const rowBox = (p: Page, like: Like): Rect | null => {
  const rects = like.row.cells.flat().flatMap((k) => p.page.lines[k]?.rect ?? []);
  if (rects.length === 0) return null;
  return { x0: Math.min(...rects.map((r) => r.x0)), x1: Math.max(...rects.map((r) => r.x1)), top: Math.min(...rects.map((r) => r.top)), bottom: Math.max(...rects.map((r) => r.bottom)) };
};
const bases = (p: Page, like: Like): number[] => like.row.cells.flat().flatMap((k) => p.page.lines[k]?.base ?? []);

/** Where a new entry's link stands: over as much of it as `at` covers of the entry `like`. */
function linkRect(p: Page, d: Done, like: Like, row: Rect, at: Rect): Rect {
  const [was, first, last] = [bases(p, like), d.rows[0]?.base ?? 0, d.rows.at(-1)?.base ?? 0];
  const [number, title] = [d.pieces.at(-1)?.rows[0], d.pieces.at(d.pieces.length > 2 && d.pieces[1]?.of === (like.how.kind === "entry" ? like.how.of : null) ? 1 : 0)];
  const right = Math.max(...(title?.rows.map((r) => r.x + r.width) ?? [at.x1]));
  const [heads, tails] = [at.x0 <= row.x0 + 3, at.x1 >= row.x1 - 3];
  return {
    x0: heads ? at.x0 : tails ? (number?.x ?? at.x0) : (title?.rows[0]?.x ?? at.x0),
    x1: tails ? at.x1 : right,
    top: at.top + first - Math.min(...was),
    bottom: at.bottom + last - Math.max(...was),
  };
}

/** The annotations and bookmarks that go with a file's new lines. */
export class Going {
  private readonly doc: ObjectDoc;
  private readonly model: PdfModel;
  private readonly nodes: readonly PageNode[];
  private readonly news: { readonly hold: () => { ref: ObjRef; fill: (value: PdfValue) => void } };
  private readonly marks: Bookmarks;
  private readonly changed: ObjectChange[] = [];
  private readonly held: Held[] = [];
  /** The bookmark of each new entry. */
  private readonly put = new Map<NewLine, Bookmark>();
  readonly links: Map<NewLine, readonly NewLink[]> = new Map();
  readonly with: Map<NewLine, Goes> = new Map();
  constructor(doc: ObjectDoc, model: PdfModel, nodes: readonly PageNode[], news: { readonly hold: () => { ref: ObjRef; fill: (value: PdfValue) => void } }) {
    [this.doc, this.model, this.nodes, this.news, this.marks] = [doc, model, nodes, news, new Bookmarks(doc, news)];
  }

  private onPage(p: Page): OnPage[] {
    return (arrayOf(at(this.doc, pdfDict(p.node.dict), "Annots")) ?? []).flatMap((entry) => {
      const dict = dictOf(resolve(this.doc, entry));
      const box = boxOf(this.doc, at(this.doc, entry, "Rect"));
      if (dict === null || box === null) return [];
      const was = toDisplay(p.node, box);
      return [{ entry, dict, kind: nameOf(at(this.doc, entry, "Subtype")), was, rect: movedRect(p.moves, was) }];
    });
  }

  /**
   * The page's /Annots as they are now, `p` with its lines moved and `lines` put in; null where they are as they were.
   * `now`: the numbers of the entries changed with them, by their titles; `out`: the lines that are taken out, whose
   * links go with them.
   */
  annotsOf(p: Page, lines: readonly Done[], now: ReadonlyMap<string, string>, out: readonly Rect[] = []): PdfValue | null {
    const was = this.onPage(p);
    const all = was.filter((a) => a.kind !== "Link" || !out.some((r) => covers(a.rect, r)));
    const kept = all.map((a) => {
      const by = a.rect.top - a.was.top;
      // A field stays, and what stands on it.
      if (by === 0 || a.kind === "Widget") return a.entry;
      const value = lowered(this.doc, p, a, by);
      const ref = refOf(a.entry);
      if (ref === null) return value;
      this.changed.push({ ref, value, why: "stamp" });
      return a.entry;
    });
    const made = lines.flatMap((d) => this.linksOf(p, d, all, now));
    this.held.push(...made);
    const inline = kept.some((v, k) => v !== all[k]?.entry);
    return made.length === 0 && !inline && all.length === was.length ? null : pdfArray([...kept, ...made.map((m) => pdfRef(m.ref))]);
  }

  private linksOf(p: Page, d: Done, all: readonly OnPage[], numbers: ReadonlyMap<string, string>): Held[] {
    const { like } = d;
    const [now, row] = [entryOfLine(d.line), like === null ? null : rowBox(p, like)];
    if (like?.entry == null || now === null || row === null) return [];
    const beside = all.filter((a) => a.kind === "Link" && covers(a.rect, row) && destOf(this.doc, a.dict) !== null);
    const dest = beside[0] === undefined ? null : destOf(this.doc, beside[0].dict);
    const was = { title: like.entry.title, number: numbers.get(titled(like.entry.title)) ?? like.entry.number };
    const mark = this.bookmark(d.line, like, was, now, dest);
    const aims: Aim[] = mark === null ? [] : [mark];
    const had = d.there !== null && all.some((a) => a.kind === "Link" && covers(a.rect, (d.there as RowAt).rect));
    const made = (had ? [] : beside).flatMap((a): Held[] => {
      const aim = aimOf(this.doc, this.model, this.nodes, destOf(this.doc, a.dict), was, now);
      if (aim === null) return [];
      aims.push(aim);
      const look = LOOK.flatMap((k) => (a.dict.get(k) === undefined ? [] : [[k, a.dict.get(k) as PdfValue] as const]));
      const says = a.dict.has("Contents") ? [["Contents", pdfStr(textBytes(now.title))] as const] : [];
      const rect = userBox(p.page, linkRect(p, d, like, row, a.rect)).map((n) => pdfNum(Math.round(100 * n) / 100));
      const value = pdfDict([...look, ["Rect", pdfArray(rect)], ["P", pdfRef(p.node.ref)], ["Dest", aim.dest], ...says]);
      return [{ ...this.news.hold(), of: refOf(a.entry), value }];
    });
    this.links.set(d.line, made);
    const page = aims.find((a) => a.number !== figure(now.number))?.number ?? null;
    this.with.set(d.line, { link: made.length > 0, bookmark: this.marks.isNew(this.put.get(d.line)), page });
    return made;
  }

  /** Where a new entry's bookmark goes, put in where the entry it is like has one; null where that has none. */
  private bookmark(l: NewLine, like: Like, was: EntryWords, now: EntryWords, dest: PdfValue | null): Aim | null {
    const beside = this.marks.of(was.title, destPage(dest));
    const aim = beside === null ? null : aimOf(this.doc, this.model, this.nodes, beside.dest, was, now);
    const page = aim === null ? undefined : this.nodes[aim.index]?.ref;
    if (beside === null || aim === null || page === undefined) return null;
    // One after another new one goes after that one's.
    let last = l.after;
    while (last !== null && !this.put.has(last)) last = last.after;
    const over = last === null ? undefined : this.put.get(last);
    const had = this.marks.of(now.title, page);
    this.put.set(l, had ?? this.marks.put(now.title, aim.dest, over ?? beside, over === undefined && !like.under));
    return aim;
  }

  /** The objects of the file these changes write again; `keyOf`: a link's number in the tags' parent tree, if any. */
  /** A line of a page is worded otherwise, or gone: the bookmarks that are named after it follow. */
  retitle(was: string, now: string, page: ObjRef): void {
    this.marks.retitle(was, now, page);
  }

  finish(keyOf: (link: ObjRef) => number | null): ObjectChange[] {
    for (const { ref, value, fill } of this.held) {
      const key = keyOf(ref);
      fill(key === null ? value : withKey(value, "StructParent", pdfNum(key)));
    }
    return [...this.changed, ...this.marks.finish()];
  }
}
