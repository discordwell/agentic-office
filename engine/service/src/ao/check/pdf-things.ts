// What a PDF holds, as the check compares two of them: the fields of its form and what they answer, notes, links,
// bookmarks, attached files, signatures and pictures. The tags a screen reader goes by are not among them: hardly anybody who gets
// the file would miss them.
import type { FieldModel, OutlineItem } from "@agentic-office/contracts";
import type { PageKey, Rect } from "@agentic-office/types";
import { bagOf, similarity } from "../../core/compare/align.ts";
import { arrayOf, dictOf, numOf, type ObjectDoc, type PdfValue } from "../../core/pdf/objects/index.ts";
import { destOf, destPage, explicitDest } from "../../core/pdf/pages/outline.ts";
import { annotsOf } from "../../core/pdf/pages/page.ts";
import { at, boxOf, pageTree, resolve, textString, toDisplay, type PageModel, type PdfModel, type TextLine } from "../../core/pdf/read/index.ts";
import type { LinkShown } from "./links-apart.ts";
import { paired, type Alike, type Pairs } from "./pairs.ts";
import { type Holding, type Thing, type ThingKind } from "./things.ts";

export interface PdfRead {
  readonly doc: ObjectDoc;
  readonly model: PdfModel;
}

export const wordsOn = (p: PageModel): string => p.lines.map((l) => l.text).join(" ").replace(/\s+/gu, " ").trim();

/** What a reader sees of a line: none of a line in no ink, and not the words under a box or a picture. */
export const shownOf = (l: TextLine): string => (l.invisible ? "" : l.covered.toSorted((a, b) => b.from - a.from).reduce((t, c) => `${t.slice(0, c.from)} ${t.slice(c.to)}`, l.text));

/** The share of words in common from which on a page in another place is an old one, changed a little. */
const LIKE = 0.8;

/** Such pages, where no other page of either file comes near: of a run of forms or bills each is much like the next. */
function movedChanged(was: PdfModel, now: PdfModel): Alike<PageModel> {
  return (olds, news) => {
    if (olds.length === 0 || news.length === 0) return [];
    const bags = new Map([...was.pages, ...now.pages].map((p) => [p, bagOf(wordsOn(p))] as const));
    const apart = (o: PageModel, n: PageModel): number => 1 - similarity(bags.get(o) ?? bagOf(""), bags.get(n) ?? bagOf(""));
    return olds.flatMap((o) => news.flatMap((n): [PageModel, PageModel][] => {
      const by = apart(o, n);
      if (by > 1 - LIKE) return [];
      const alone = was.pages.every((x) => x === o || apart(x, n) > 2 * by) && now.pages.every((x) => x === n || apart(o, x) > 2 * by);
      return alone ? [[o, n]] : [];
    }));
  };
}

/** What a comparison of two files comes to, worked out once for them. */
export function onceFor<F extends object, T>(of: (was: F, now: F) => T): (was: F, now: F) => T {
  const known = new WeakMap<F, WeakMap<F, { readonly it: T }>>();
  return (was, now) => {
    const by = known.get(was) ?? new WeakMap<F, { readonly it: T }>();
    known.set(was, by);
    const had = by.get(now) ?? { it: of(was, now) };
    by.set(now, had);
    return had.it;
  };
}

/** Which page of the new file each of the old one is. */
export const pagesNow: (was: PdfModel, now: PdfModel) => Pairs<PageModel> = onceFor((was: PdfModel, now: PdfModel): Pairs<PageModel> => paired(was.pages, now.pages, wordsOn, movedChanged(was, now)));

export const pageName = (m: PdfModel, p: PageModel): string => `page ${m.pages.indexOf(p) + 1}`;

/** What a field answers, as a person reads it; "" for none. */
export function answerOf(f: FieldModel): string {
  if (f.value.v === "text") return f.value.text.trim();
  if (f.value.v === "chosen") return f.value.exports.join(", ");
  return f.value.v === "state" && f.value.on ? "ticked" : "";
}

/** A field by the words printed beside it, else by its name. */
export const fieldName = (f: FieldModel): string => f.label.text ?? f.tooltip ?? f.fullName;

/** The same, but by its own name for a field whose label another has too, as the rows of a table may. */
export function fieldNames(fields: readonly FieldModel[]): (f: FieldModel) => string {
  const times = Map.groupBy(fields, fieldName);
  return (f) => ((times.get(fieldName(f))?.length ?? 0) > 1 ? (f.tooltip ?? f.fullName) : fieldName(f));
}

/** The old file's field that one of `now` is: by its name, else by where its boxes stand, as a program that copies the pages into a new file may name them anew. */
export function fieldBefore(was: PdfRead | null, now: PdfRead): (f: FieldModel) => FieldModel | undefined {
  const placeIn = ({ pages }: PdfModel) => (f: FieldModel): string =>
    [f.kind, ...f.widgets.map(({ page, rect: r }) => [pages.findIndex((p) => p.key === page), ...[r.x0, r.top, r.x1, r.bottom].map(Math.round)].join(" "))].join("|");
  const olds = was?.model.form?.fields ?? [];
  const named = new Map(olds.map((f) => [f.fullName, f] as const));
  const placed = new Map(was === null ? [] : olds.map((f) => [placeIn(was.model)(f), f] as const));
  const place = placeIn(now.model);
  return (f) => named.get(f.fullName) ?? (f.widgets.length === 0 ? undefined : placed.get(place(f)));
}

export interface Link {
  readonly on: PageModel;
  /** The page of the file it leads to; null for one that leads out of it. */
  readonly to: PageModel | null;
  /** The address it leads to, else the words it stands on. */
  readonly words: string;
  /** The words it stands on. */
  readonly shows: () => string;
  /** Where it lies on its page as it is shown; null where the file does not say. */
  readonly box: Rect | null;
  /** Whether a viewer draws a frame round it. */
  readonly framed: boolean;
}

/** A link's frame is one point wide and black where the file says nothing of it; one of no width or no colour is not drawn. */
function framed(doc: ObjectDoc, link: PdfValue | null): boolean {
  const width = numOf(at(doc, at(doc, link, "BS"), "W")) ?? numOf(arrayOf(at(doc, link, "Border"))?.[2] ?? null) ?? 1;
  return width > 0 && arrayOf(at(doc, link, "C"))?.length !== 0;
}

/** The links of a file that lead somewhere: one to a page the file has no more is none. */
export function linksOf({ doc, model }: PdfRead): Link[] {
  const pageOf = new Map(model.pages.map((p) => [p.ref, p] as const));
  return pageTree(doc).flatMap((node) => {
    const on = pageOf.get(node.ref);
    return annotsOf(doc, node).flatMap((entry): Link[] => {
      const d = dictOf(resolve(doc, entry));
      if (d === null || on === undefined) return [];
      const rect = boxOf(doc, at(doc, resolve(doc, entry), "Rect"));
      const box = rect === null ? null : toDisplay(node, rect);
      const look = { on, box, framed: framed(doc, resolve(doc, entry)), shows: () => (box === null ? "" : wordsIn(on, box)) };
      const uri = at(doc, at(doc, resolve(doc, entry), "A"), "URI");
      if (uri?.t === "str") return [{ ...look, to: null, words: textString(uri.v) }];
      const page = destPage(destOf(doc, d));
      const to = page === null ? undefined : pageOf.get(page);
      return to === undefined ? [] : [{ ...look, to, words: look.shows() }];
    });
  });
}

/** The links that lead out of the file, with the words they stand on. */
export const pdfLinks = (read: PdfRead): LinkShown[] =>
  linksOf(read).flatMap((l) => (l.to === null ? [{ at: `page ${read.model.pages.indexOf(l.on) + 1}`, words: l.shows(), to: l.words }] : []));

/** The words of a page whose letters' middles lie in a rectangle, without the dots that lead to a contents entry's page. */
const wordsIn = (p: PageModel, rect: Rect): string => p.lines.map((l) => under(l, rect)).filter((t) => t !== "").join(" ").replace(/\s*(?:\.\s?){4,}.*$/u, "");

interface Letter {
  readonly ch: string;
  /** Its middle, along the line. */
  readonly x: number;
  /** Whether something the page draws later hides it. */
  readonly covered: boolean;
}
/** A line's letters. */
export function lettersOf(l: TextLine): Letter[] {
  const all = l.spans.flatMap((s) => [...s.text].map((ch, i) => ({ ch, x: ((s.xs[2 * i] ?? 0) + (s.xs[2 * i + 1] ?? 0)) / 2 })));
  return all.map((c, i) => ({ ...c, covered: l.covered.some((o) => i >= o.from && i < o.to) }));
}

/** The words of a line whose letters' middles lie in a rectangle; `seen`: but those the page itself hides. */
export function under(l: TextLine, rect: Rect, seen = false): string {
  const middle = (l.rect.top + l.rect.bottom) / 2;
  if (l.dir !== 0 || l.aslant === true || l.invisible || middle < rect.top || middle > rect.bottom) return "";
  return lettersOf(l)
    .filter((c) => c.x > rect.x0 && c.x < rect.x1 && !(seen && c.covered))
    .map((c) => c.ch)
    .join("")
    .trim();
}

interface Mark {
  readonly title: string;
  /** The page it opens, by its place or by a name the file gives a place; null where it opens none of the file's. */
  readonly page: PageKey | null;
  /** That page, or the one the bookmark over it opens where it opens none itself. */
  readonly part: PageKey | null;
}
export function marksOf({ doc, model }: PdfRead): Mark[] {
  const keys = new Map(model.pages.map((p) => [p.ref, p.key] as const));
  const opens = ({ target }: OutlineItem): PageKey | null => {
    if ("page" in target) return target.page;
    const page = "named" in target ? destPage(explicitDest(doc, { t: "name", v: target.named })) : null;
    return page === null ? null : (keys.get(page) ?? null);
  };
  const flat = (items: readonly OutlineItem[], over: PageKey | null): Mark[] =>
    items.flatMap((i) => {
      const page = opens(i);
      return [{ title: i.title.trim(), page, part: page ?? over }, ...flat(i.children, page ?? over)];
    });
  return flat(model.outline, null);
}

/** `home`: what the old file calls the page, for the new file's holding. */
export function pdfHolding(read: PdfRead, home: (p: PageModel) => string): Holding {
  const { model } = read;
  const thing = (kind: ThingKind, on: string, same: string, words: string, beside: readonly string[] = []): Thing => ({ kind, home: on, same, words, place: "", beside });
  const homes = new Set(model.pages.map(home));
  const homeOf = new Map(model.pages.map((p) => [p.key, home(p)] as const));
  const fields = (model.form?.fields ?? []).filter((f) => f.kind !== "signature");
  const pagesOf = (f: FieldModel): string[] => f.widgets.flatMap((w) => homeOf.get(w.page) ?? []);
  return {
    things: [
      ...fields.map((f) => thing("form field", "the form", f.fullName, fieldName(f), pagesOf(f))),
      ...model.notes.filter((n) => !n.hidden && n.replyTo === null).map((n) => {
        const on = homeOf.get(n.page) ?? "the file";
        const answers = model.notes.filter((a) => a.replyTo === n.anchor && !a.group).map((a) => a.text ?? "");
        return { ...thing("note", on, n.text ?? n.on?.quoted ?? "", n.text ?? n.on?.quoted ?? "", [on]), answers };
      }),
      // A link or a bookmark goes with the page it opens.
      ...linksOf(read).map(({ on, to, words }) => thing("link", home(on), to === null ? words : `to ${home(to)}`, words, [home(on), ...(to === null ? [] : [home(to)])])),
      ...model.pages.flatMap((p) => p.images.map((i) => thing("picture", home(p), `${i.px.w} × ${i.px.h}`, "", [home(p)]))),
      ...marksOf(read).map((t) => thing("bookmark", "the file", t.title, t.title, t.part === null || !homeOf.has(t.part) ? [] : [homeOf.get(t.part) ?? ""])),
      ...model.attachments.map((a) => thing("attachment", "the file", a.name, a.name)),
      ...model.signatures.filter((s) => s.kind !== "usage_rights").map((s) => thing("signature", "the file", s.field ?? "", s.signer ?? "")),
    ],
    stands: (beside) => homes.has(beside),
  };
}
