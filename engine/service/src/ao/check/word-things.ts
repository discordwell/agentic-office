// What a Word file holds beside its words, as the check compares two of them: each table, drawing, note, comment,
// tracked change, field, link, form field, header and footer, with the paragraph it stands in or between.
import {
  attr,
  child,
  linkCodeTarget,
  mainDocumentPart,
  namedPart,
  outermost,
  packageParts,
  protectionOf,
  related,
  relationshipsOf,
  revisionsOf,
  sectionProps,
  setupOf,
  tracksRevisions,
  type Named,
  type Story,
} from "../../core/index.ts";
import { textContent } from "../../core/xml/index.ts";
import type { LinkShown } from "./links-apart.ts";
import { bookmarkOf, fieldsIn, unendedIn, type Field } from "./word-fields.ts";
import { drawnIn } from "./word-drawn.ts";
import type { TextPara, ParaPairs, WordRead } from "./word-read.ts";
import { bookmarks } from "./word-refs.ts";
import { cutSentences, sentenceAt } from "./word-sentences.ts";
import { allWords } from "./word-tokens.ts";
import { cut, type Holding, type Thing, type ThingKind } from "./things.ts";

type Found = Pick<Thing, "kind" | "same" | "words" | "says"> & { readonly at: number };

const TEXT = "the text";
const spaced = (t: string): string => t.replace(/\s+/gu, " ").trim();
const homeOf = (s: Story): string =>
  s.scope === "body" ? TEXT : /^hdr/u.test(s.scope) ? "the header" : /^ftr/u.test(s.scope) ? "the footer" : "the notes";

const PAGES = new Set(["PAGE", "NUMPAGES", "SECTIONPAGES"]);
const REFERENCES = new Set(["REF", "PAGEREF", "NOTEREF"]);
const FORMS = new Set(["FORMTEXT", "FORMCHECKBOX", "FORMDROPDOWN"]);
const MERGE = new Set(["MERGEFIELD", "IF", "NEXT", "NEXTIF", "SKIPIF", "ADDRESSBLOCK", "GREETINGLINE"]);
const DATES = new Set(["DATE", "TIME", "SAVEDATE", "CREATEDATE", "PRINTDATE"]);

function fieldThing(f: Field): Found | null {
  // A link in a contents list is one however it is written: LibreOffice makes some of the list's w:hyperlink fields.
  if ((f.within !== "" && f.name !== "HYPERLINK") || f.instr === "") return null;
  const found = (kind: ThingKind, same: string, words: string): Found => ({ at: f.at, kind, same, words });
  if (f.name === "TOC") return found("contents", "", "");
  if (REFERENCES.has(f.name)) return found("reference", bookmarkOf(f) ?? "", f.shows);
  if (PAGES.has(f.name)) return found("page number", f.name, "");
  if (FORMS.has(f.name)) return found("form field", f.shows, f.shows);
  if (DATES.has(f.name)) return found("date field", f.name, f.shows);
  if (f.name === "SEQ") return found("caption number", f.instr.split(" ")[1] ?? "", f.shows);
  if (MERGE.has(f.name)) return found("merge field", f.instr.split(" ")[1] ?? "", f.shows);
  if (f.name === "HYPERLINK") {
    // One to a place of the document, \l and its bookmark, is none of these, as no w:hyperlink with an anchor alone is.
    const to = linkCodeTarget(f.instr);
    return to === null || to.startsWith("#") ? null : found("link", to, f.shows);
  }
  return found("field", f.instr, `${f.name}${f.shows === "" ? "" : ` ${f.shows}`}`);
}

function linksIn(n: Named, s: Story): Found[] {
  return outermost(n, n.t.root, "w:hyperlink").flatMap((at): Found[] => {
    const to = s.rels.get(attr(n, at, "r", "id") ?? "");
    const words = spaced(textContent(n.t, at));
    // One round nothing is what an editor leaves of a link: there is nothing to press.
    const bare = words === "" && ["w:drawing", "w:pict", "w:object"].every((name) => outermost(n, at, name).length === 0);
    // Word and LibreOffice keep an address's part after its # apart from the rest.
    const place = attr(n, at, "w", "anchor") ?? "";
    return to === undefined || bare ? [] : [{ at, kind: "link", same: place === "" ? to : `${to}#${place}`, words }];
  });
}

/** The links that a page shows, with their words. */
export const wordLinks = (read: WordRead): LinkShown[] =>
  read.view.wdoc.stories.filter(shown).flatMap((s) =>
    [...linksIn(s.named, s), ...fieldsIn(s.named).flatMap((f) => fieldThing(f) ?? [])].flatMap((f) => (f.kind === "link" ? [{ at: homeOf(s), words: f.words, to: f.same }] : [])),
  );

/** The paragraphs from token `from` to token `to`, by their words. */
const heldBy = (read: WordRead, from: number, to: number): TextPara[] =>
  read.paras.filter((p) => p.para.at > from && p.para.at < to && p.words !== "");

function tablesIn(read: WordRead, n: Named): Found[] {
  return outermost(n, n.t.root, "w:tbl").map((at): Found => {
    const held = heldBy(read, at, n.t.pair[at] ?? at);
    const first = outermost(n, at, "w:tr")[0];
    const top = first === undefined ? [] : heldBy(read, first, n.t.pair[first] ?? first);
    return { at, kind: "table", same: top.map((p) => p.words).join(" | "), words: held.map((p) => p.words).join(" ") };
  });
}

function controlsIn(read: WordRead, n: Named): Found[] {
  return outermost(n, n.t.root, "w:sdt").flatMap((at): Found[] => {
    const inside = (name: string): string => {
      const [el] = outermost(n, at, name);
      return el === undefined ? "" : (attr(n, el, "w", "val") ?? "");
    };
    if (/table of contents|cover page|bibliographies/iu.test(inside("w:docPartGallery"))) return [];
    const name = inside("w:alias") || inside("w:tag");
    const said = spaced(textContent(n.t, at));
    return [{ at, kind: "form field", same: name, words: name || cut(said), ...(name === "" ? {} : { says: said }) }];
  });
}

function sectionsIn(n: Named): Found[] {
  return sectionProps(n).flatMap((at): Found[] => {
    const setup = setupOf(n, at);
    return [
      ...(setup.width > setup.height ? [{ at, kind: "landscape section" as const, same: "", words: "" }] : []),
      ...(setup.columns > 1 ? [{ at, kind: "text columns" as const, same: "", words: "" }] : []),
    ];
  });
}

const mark = (p: TextPara): string => String(p.index);
const headingOver = (read: WordRead, at: number): TextPara | undefined => read.paras.findLast((p) => p.heading !== null && p.para.at < at);
const sectionMark = (heading: TextPara): string => `section ${heading.index}`;

/** The sections of the old file that went as a whole: the heading, and at least half of the words under it. What reads the same under each heading stands on under another. */
function cutSections(was: WordRead, { cut: gone }: ParaPairs): string[] {
  const sections = Map.groupBy(was.paras.filter((p) => p.words !== ""), (p) => headingOver(was, p.para.at));
  return [...sections].flatMap(([heading, under]) => (heading !== undefined && gone.has(heading) && under.filter((p) => gone.has(p)).length * 2 >= under.length ? [sectionMark(heading)] : []));
}

/** Where a token of the text stands: the paragraph with words that holds it, else those before and after it, and its section. */
function placeOf(read: WordRead, n: Named, f: Found): Pick<Thing, "place" | "beside"> {
  const heading = headingOver(read, f.at);
  const { place, beside } = betweenOf(read, n, f);
  return { place, beside: [...beside, ...(heading === undefined ? [] : [sectionMark(heading)])] };
}

/** The paragraph of the text that holds a token. */
function holderOf(read: WordRead, n: Named, at: number): TextPara | undefined {
  let up = at;
  while (up >= 0 && !(n.name[up] === "w:p" && read.at.has(up))) up = n.t.parent[up] ?? -1;
  return read.at.get(up);
}

function betweenOf(read: WordRead, n: Named, f: Found): Pick<Thing, "place" | "beside"> {
  const own = f.kind === "table" ? undefined : holderOf(read, n, f.at);
  if (own !== undefined && own.words !== "") {
    const after = f.kind === "footnote" || f.kind === "endnote" || f.kind === "comment";
    return { place: `in "${cut(own.said)}"`, beside: [mark(own), ...sentenceAt(own, n, f.at, !after)] };
  }
  const [from, to] = [f.at, n.t.pair[f.at] ?? f.at];
  const spoken = read.paras.filter((p) => p.words !== "");
  const before = spoken.findLast((p) => p.para.at < from);
  const after = spoken.find((p) => p.para.at > to);
  const place = before === undefined ? "at the start" : `after "${cut(before.said)}"`;
  return { place, beside: [before, after].flatMap((p) => (p === undefined ? [] : [mark(p)])) };
}

function storyThings(read: WordRead, s: Story): Thing[] {
  const n = s.named;
  const home = homeOf(s);
  const body = s.scope === "body";
  const marks = body ? bookmarks(read, n) : null;
  /** The paragraph a live reference leads to, which takes the reference with it. */
  const leadsTo = (f: Found): string[] => {
    const to = f.kind === "reference" ? marks?.get(f.same) : null;
    return to == null || to.words === "" ? [] : [mark(to)];
  };
  const found: Found[] = [
    ...drawnIn(read.doc, s.part, n),
    ...[...fieldsIn(n), ...unendedIn(n)].flatMap((f) => fieldThing(f) ?? []),
    ...linksIn(n, s),
    ...(body ? [...tablesIn(read, n), ...controlsIn(read, n), ...sectionsIn(n)] : []),
  ];
  return found.map(({ at: _, ...t }, k): Thing => {
    const f = found[k];
    // What stands in a header is gone with it, and the header says so.
    if (!body || f === undefined) return { ...t, home, place: "", beside: body ? [] : [home] };
    const { place, beside } = placeOf(read, n, f);
    // A caption is known by its words: its number is another's once one before it is put in or taken out.
    const same = t.kind === "caption number" ? `${t.same} ${holderOf(read, n, f.at)?.words ?? ""}` : t.same;
    return { ...t, same, home, place, beside: [...beside, ...leadsTo(f)] };
  });
}

/** Footnotes and endnotes, where the text refers to them, with their own words. */
function notesIn(read: WordRead, body: Story): Thing[] {
  const n = body.named;
  return (["footnote", "endnote"] as const).flatMap((kind) => {
    const notes = read.view.wdoc.stories.find((s) => s.scope === (kind === "footnote" ? "fn" : "en"))?.named;
    const words = new Map(
      (notes === undefined ? [] : outermost(notes, notes.t.root, `w:${kind}`)).map((at) => [attr(notes as Named, at, "w", "id"), spaced(textContent((notes as Named).t, at))] as const),
    );
    return outermost(n, n.t.root, `w:${kind}Reference`).map((at): Thing => {
      const said = words.get(attr(n, at, "w", "id")) ?? "";
      return { kind, home: TEXT, same: said, words: said, ...placeOf(read, n, { at, kind, same: "", words: "" }) };
    });
  });
}

function commentsIn(read: WordRead, body: Story): Thing[] {
  const n = body.named;
  const threaded = packageParts(read.doc).some((p) => /\/commentsExtended/iu.test(p.name));
  return outermost(n, n.t.root, "w:commentReference").flatMap((at): Thing[] => {
    const c = read.view.wdoc.comments.get(attr(n, at, "w", "id") ?? "");
    if (c === undefined) return [];
    const words = c.blocks.map((b) => b.pieces.map((p) => (p.k === "text" ? p.text : " ")).join("")).join(" ").trim();
    const where = placeOf(read, n, { at, kind: "comment", same: "", words: "" });
    return [{ kind: "comment", home: TEXT, same: `${c.author} ${words}`, words, ...where, ...(threaded ? { resolved: c.resolved } : {}) }];
  });
}

/**
 * Tracked changes, each beside the heading over it: one goes with its whole section, and by no other cut. Those that
 * share a number and are not one are each their own: LibreOffice numbers every change of a paragraph's look 0.
 */
const changesIn = (read: WordRead, body: Story | undefined): Thing[] =>
  revisionsOf(read.doc)
    .entries.flatMap((e): readonly Pick<(typeof e.elements)[number], "kind" | "author" | "text" | "part" | "el">[] =>
      e.shape === null || e.kind === "move" ? [{ ...e, el: e.elements[0]?.el ?? 0 }] : e.elements.filter((f) => !f.again),
    )
    .map(({ kind, author, text, part, el }): Thing => {
      const heading = part === body?.part ? headingOver(read, el) : undefined;
      return {
        ...{ kind: "tracked change", home: TEXT, same: `${kind} ${author} ${text}`, words: text },
        ...{ place: author === "" ? "" : `by ${author}`, beside: heading === undefined ? [] : [sectionMark(heading)] },
      };
    });

/** Headers and footers that a page shows, by their words; one with no words is told by what it holds. */
function marginsIn(read: WordRead): Thing[] {
  return read.view.wdoc.stories.flatMap((s): Thing[] => {
    const kind = /^hdr/u.test(s.scope) ? "header" : /^ftr/u.test(s.scope) ? "footer" : null;
    if (kind === null || (s.shows ?? []).length === 0) return [];
    const paras = outermost(s.named, s.named.t.root, "w:p");
    const same = spaced(paras.map((p) => textOf(s.named, p)).join(" "));
    return same === "" ? [] : [{ kind, home: "the file", same, words: allWords(s.named, s.named.t.root), place: "", beside: [] }];
  });
}
/** Headers and footers that a page shows with no words of their own, a page's number or a picture alone. */
const wordless = (read: WordRead, kind: "hdr" | "ftr"): number =>
  read.view.wdoc.stories.filter(
    (s) => s.scope.startsWith(kind) && (s.shows ?? []).length > 0 && ["w:instrText", "w:fldSimple", "w:drawing", "w:pict"].some((n) => outermost(s.named, s.named.t.root, n).length > 0) && outermost(s.named, s.named.t.root, "w:p").every((p) => spaced(textOf(s.named, p)) === ""),
  ).length;
/** One of them that the old file had none of stands in the place of one with words. */
const newMargins = (was: WordRead, now: WordRead): Thing[] =>
  (["header", "footer"] as const).flatMap((kind) => {
    const scope = kind === "header" ? "hdr" : "ftr";
    return Array.from({ length: Math.max(0, wordless(now, scope) - wordless(was, scope)) }, (): Thing => ({ kind, home: "the file", same: "", words: "", place: "", beside: [] }));
  });
/** Words new in the text stand in for a header or a footer of the same words, a letter's sender moved over its address,
 *  and for no other: they are at home in the text, and take the place of none. */
const asMargin = ({ words }: TextPara): Thing[] =>
  (["header", "footer"] as const).map((kind) => ({ kind, home: TEXT, same: words, words, place: "", beside: [] }));
const textOf = (n: Named, p: number): string => outermost(n, p, "w:t").map((t) => textContent(n.t, t)).join("");

function settingsIn(read: WordRead, body: Story | undefined): Thing[] {
  const main = mainDocumentPart(read.doc);
  const settings = namedPart(read.doc, related(relationshipsOf(read.doc, main), "settings"));
  const guard = protectionOf(read.doc);
  const one = (kind: ThingKind, same: string): Thing => ({ kind, home: "the file", same, words: "", place: "", beside: [] });
  const n = body?.named;
  const inSections = (name: string): boolean => n !== undefined && sectionProps(n).some((s) => child(n, s, name) >= 0);
  return [
    ...(inSections("w:pgBorders") ? [one("page border", "")] : []),
    ...(inSections("w:lnNumType") ? [one("line numbers", "")] : []),
    ...(guard === null ? [] : [one("protection", guard.kind)]),
    ...(tracksRevisions(settings) ? [one("change tracking", "")] : []),
  ];
}

/** What a page shows of the file: a header no section names is none. */
const shown = (s: Story): boolean => s.scope !== "cmt" && (s.shows === undefined || s.shows.length > 0);

const isMerge = (t: Thing): boolean => t.kind === "merge field";

/** The old file's things that count as lost: a letter of whose merge fields none shows its own name still, as a footer's may
 *  stand there and show the reader's number, was filled in, and one that is sent keeps the day it was written on. */
export function withoutFilled(was: Holding, now: Holding): Holding {
  const open = new Set(was.things.filter(isMerge).map((t) => t.words));
  const isFilled = open.size > 0 && !now.things.some((t) => isMerge(t) && open.has(t.words));
  return isFilled ? { ...was, things: was.things.filter((t) => !isMerge(t) && t.kind !== "date field") } : was;
}

/** `old`: the old file, and which of its paragraphs and sentences stand no more, for the new file's holding; null for the old file's own. */
export function wordHolding(read: WordRead, old: { readonly was: WordRead; readonly pairs: ParaPairs } | null): Holding {
  const stories = read.view.wdoc.stories.filter(shown);
  const body = stories.find((s) => s.scope === "body");
  const cutAt = new Set(old === null ? [] : [...[...old.pairs.cut].map(mark), ...cutSections(old.was, old.pairs), ...cutSentences(old.pairs)]);
  const homes = new Set(stories.map(homeOf));
  return {
    things: [
      ...stories.flatMap((s) => storyThings(read, s)),
      ...(body === undefined ? [] : [...notesIn(read, body), ...commentsIn(read, body)]),
      ...changesIn(read, body),
      ...marginsIn(read),
      ...settingsIn(read, body),
    ],
    also: old === null ? [] : [...newMargins(old.was, read), ...old.pairs.fresh.flatMap(asMargin)],
    stands: (beside) => (beside.startsWith("the ") ? homes.has(beside) : !cutAt.has(beside)),
  };
}
