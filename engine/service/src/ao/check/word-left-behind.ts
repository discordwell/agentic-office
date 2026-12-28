// What a change took out of a Word file's text and left in the file. A script that deletes a paragraph leaves the picture,
// the chart with its figures, the footnote or the comment that hung on it: Word shows none of them, and whoever gets the
// file can read them. Certain, since the old file showed the same thing and nothing in the new one leads to it. A picture
// that another took the place of is not named. One that is missed where it stood, its surroundings all there, is said
// here once, and not among what is gone.
import type { OpenDocument } from "@agentic-office/contracts";
import type { PartName } from "@agentic-office/types";
import { attr, mainDocumentPart, namedPart, outermost, packageParts, partKey, relationshipsOf, usedParts, type CommentInfo, type Named, type PackagePart } from "../../core/index.ts";
import { readChart } from "../../core/charts/index.ts";
import { textContent } from "../../core/xml/index.ts";
import { mediaSign } from "./media.ts";
import { alike, cut, listed, some, thingsSaid, type Finding, type Holding, type Thing } from "./things.ts";
import type { WordRead } from "./word-read.ts";

const spaced = (t: string): string => t.replace(/\s+/gu, " ").trim();
const quoted = (t: string): string => `"${cut(t)}"`;

/** One line of what is left, each kind of thing with what takes it out; `missed`: of it, what may have been lost by a slip. */
function said(key: string, what: string, one: boolean, take: string, missed: readonly Thing[]): Finding {
  const [is, it] = one ? ["is", "it"] : ["are", "them"];
  return {
    ...{ key: `left behind ${key}`, at: "the file", rank: missed.length > 0 ? 1 : 2 },
    fix: missed.length > 0 ? `Put ${it} back where ${one ? "it" : "they"} stood, or take ${it} ${take}` : `Take ${it} ${take}`,
    seen: `${what} ${is} on no page now, and still in the file: Word does not show ${it}, but anybody who gets the file can read ${it} with a simple program`,
  };
}

// The parts of the package.

type Held = "picture" | "chart" | "object" | "margin";
function heldIn({ name, contentType }: PackagePart): Held | null {
  const type = contentType ?? "";
  if (/^image\//iu.test(type)) return "picture";
  if (/drawingml\.chart\+xml$/iu.test(type)) return "chart";
  if (/wordprocessingml\.(?:header|footer)\+xml$/iu.test(type)) return "margin";
  return /\/embeddings\//iu.test(name) ? "object" : null;
}

interface Left {
  readonly part: PartName;
  readonly held: Held;
  /** What leads to it still, though nothing names it; null where nothing does. */
  readonly by: { readonly source: PartName; readonly id: string } | null;
}

/** The parts nothing in the file shows; what one of them alone leads to, as a chart to its workbook, goes with it. */
function unused(doc: OpenDocument): Left[] {
  const used = usedParts(doc);
  const parts = packageParts(doc).filter((p) => !used.has(partKey(p.name)));
  const under = new Set(parts.flatMap((p) => relationshipsOf(doc, p.name).flatMap((r) => (r.part === null ? [] : [partKey(r.part)]))));
  const ways = new Map(
    packageParts(doc)
      .filter((p) => used.has(partKey(p.name)))
      .flatMap(({ name }) => relationshipsOf(doc, name).flatMap((r) => (r.part === null || used.has(partKey(r.part)) ? [] : [[partKey(r.part), { source: name, id: r.id }] as const]))),
  );
  return parts.flatMap((p): Left[] => {
    const held = heldIn(p);
    return held === null || under.has(partKey(p.name)) ? [] : [{ part: p.name, held, by: ways.get(partKey(p.name)) ?? null }];
  });
}

/** The words of a header's, a footer's or a chart's part; "" for none. */
function wordsOf(doc: OpenDocument, part: PartName): string {
  const n = namedPart(doc, part);
  return n === null ? "" : spaced(outermost(n, n.t.root, "w:p").map((p) => outermost(n, p, "w:t").map((t) => textContent(n.t, t)).join("")).join(" "));
}

/** 'the chart "Days lost" of "Wendrell Uppark", "Ansel Crewe" and 3 more'. */
function chartSaid(doc: OpenDocument, part: PartName): string {
  const n = namedPart(doc, part);
  const read = n === null ? null : readChart(n.t);
  const title = spaced(read?.title?.text ?? "");
  const words = [...new Set((read?.series ?? []).flatMap((s) => s.categories.points).flatMap((p) => (typeof p === "string" && p.trim() !== "" ? [p] : [])))];
  return `the chart${title === "" ? "" : ` ${quoted(title)}`}${words.length === 0 ? "" : ` of ${some(words.map(quoted))}`}`;
}

const signOf = (doc: OpenDocument, part: PartName, held: Held | null): string => (held === "margin" ? `words ${wordsOf(doc, part)}` : mediaSign(doc, part));

/** A line, and what of the things that are gone it says. */
interface Told {
  readonly finding: Finding;
  readonly missed: readonly Thing[];
}

/** How many pictures, charts and objects the file shows. */
const drawn = ({ things }: Holding): number => things.filter((t) => t.kind === "picture" || t.kind === "chart" || t.kind === "object").length;

const python = (left: readonly Left[], main: PartName): string => {
  const list = (ids: readonly string[]): string => ids.map((id) => `"${id}"`).join(", ");
  const calls = [...Map.groupBy(left.flatMap((l) => (l.by === null ? [] : [l.by])), (b) => b.source)].map(([source, by]) => {
    const ids = by.map((b) => b.id);
    const of = source === main ? "doc.part" : "p";
    const drop = ids.length === 1 ? `${of}.drop_rel(${list(ids)})` : `for r in (${list(ids)}): ${of}.drop_rel(r)`;
    return source === main ? `\`${drop}\`` : `\`p = next(p for p in doc.part.package.iter_parts() if p.partname == "${source}")\`, \`${drop}\``;
  });
  // What nothing leads to is not read by that library, and so not written either.
  return `python-docx: ${calls.length === 0 ? "open the file and save it" : `${calls.join(", ")}, then save`}`;
};

/** The words of a header or footer, less the fields that a letter's data fill. */
const spoken = (words: string): string[] => words.replaceAll(/«[^»]*»/gu, " ").match(/[\p{L}\p{N}]+/gu) ?? [];

function partsLeft(was: WordRead, now: WordRead, had: Holding, has: Holding, lost: readonly Thing[], heads: ReadonlySet<string>): Told[] {
  const left = unused(now.doc);
  if (left.length === 0) return [];
  const signs = (doc: OpenDocument): Set<string> => {
    const used = usedParts(doc);
    return new Set(packageParts(doc).flatMap((p) => (used.has(partKey(p.name)) && heldIn(p) !== null ? [signOf(doc, p.name, heldIn(p))] : [])));
  };
  const [before, still] = [signs(was.doc), signs(now.doc)];
  const fewer = drawn(has) < drawn(had);
  const used = usedParts(now.doc);
  const margins = packageParts(now.doc).filter((p) => used.has(partKey(p.name)) && heldIn(p) === "margin").map((p) => new Set(spoken(wordsOf(now.doc, p.name))));
  /** All it says stands in a header or footer that is shown, as where each letter has a copy of its own with its data filled in. */
  const isShown = (words: string): boolean => margins.some((m) => spoken(words).every((w) => m.has(w)));
  const shown = left.filter(({ part, held }) => {
    const sign = signOf(now.doc, part, held);
    return sign !== "words " && before.has(sign) && !still.has(sign) && (held === "margin" ? !heads.has(wordsOf(now.doc, part)) && !isShown(wordsOf(now.doc, part)) : fewer);
  });
  if (shown.length === 0) return [];
  const of = (held: Held): Left[] => shown.filter((l) => l.held === held);
  const signed = new Set(of("picture").map(({ part }) => mediaSign(now.doc, part)));
  const pictures = had.things.filter((t, i, all) => t.kind === "picture" && signed.has(t.same) && all.findIndex((x) => x.kind === "picture" && x.same === t.same) === i);
  const phrases = [
    ...(of("picture").length === 0 ? [] : [pictures.length === of("picture").length ? thingsSaid("picture", pictures) : of("picture").length === 1 ? "a picture" : `${of("picture").length} pictures`]),
    ...of("chart").map(({ part }) => chartSaid(now.doc, part)),
    ...(of("object").length === 0 ? [] : [of("object").length === 1 ? "an embedded file" : `${of("object").length} embedded files`]),
    ...of("margin").map(({ part }) => `the words ${quoted(wordsOf(now.doc, part))} of a page's ${/footer/iu.test(part) ? "foot" : "head"}`),
  ];
  const one = shown.length === 1 && of("margin").length === 0;
  const gone = new Set(of("margin").map(({ part }) => wordsOf(now.doc, part)));
  const missed = lost.filter((t) => (t.kind === "picture" && signed.has(t.same)) || (t.kind === "chart" && of("chart").length > 0) || (t.kind !== "text box" && gone.has(spaced(t.words))));
  return [{ missed, finding: said("parts", listed(phrases), one, `out of the file too (${python(shown, mainDocumentPart(now.doc))})`, missed) }];
}

// The comments, the footnotes and the endnotes, each part a list that the text refers into.

interface Note {
  readonly id: string;
  readonly words: string;
  readonly shown: boolean;
  /** Its words in the old file, where they are others now. */
  readonly before?: string;
}

/** The ids that a mark of this name in any part of the text gives. */
const marked = ({ view }: WordRead, name: string): Set<string> =>
  new Set(view.wdoc.stories.filter((s) => s.scope !== "cmt").flatMap((s) => outermost(s.named, s.named.t.root, name).map((at) => attr(s.named, at, "w", "id") ?? "")));

const commentWords = (c: CommentInfo): string => spaced(c.blocks.map((b) => b.pieces.map((p) => (p.k === "text" ? p.text : " ")).join("")).join(" "));

function commentsOf(read: WordRead): Note[] {
  const { comments } = read.view.wdoc;
  const ids = marked(read, "w:commentReference");
  // An answer is shown with what it answers.
  const isShown = (c: CommentInfo | undefined, deep = 0): boolean => c !== undefined && deep < 50 && (ids.has(c.id) || (c.replyTo !== null && isShown(comments.get(c.replyTo), deep + 1)));
  return [...comments.values()].map((c) => ({ id: c.id, words: commentWords(c), shown: isShown(c) }));
}

function notesOf(read: WordRead, kind: "footnote" | "endnote"): Note[] {
  const n: Named | undefined = read.view.wdoc.stories.find((s) => s.scope === (kind === "footnote" ? "fn" : "en"))?.named;
  if (n === undefined) return [];
  const ids = marked(read, `w:${kind}Reference`);
  return outermost(n, n.t.root, `w:${kind}`).flatMap((at): Note[] => {
    const id = attr(n, at, "w", "id") ?? "";
    // The lines drawn over the notes stand in the same list.
    return attr(n, at, "w", "type") === undefined ? [{ id, words: spaced(textContent(n.t, at)), shown: ids.has(id) }] : [];
  });
}

/** The notes no mark leads to, that the old file showed and the new one shows nowhere, be their words the same or worked over. */
function notesLeft(was: readonly Note[], now: readonly Note[]): Note[] {
  const [had, has] = [was.filter((n) => n.shown), now.filter((n) => n.shown)];
  return now.flatMap((n): Note[] => {
    if (n.shown || n.words === "" || has.some((h) => h.words === n.words)) return [];
    if (had.some((h) => h.words === n.words)) return [n];
    const old = had.find((h) => h.id === n.id && alike(h, n));
    return old === undefined || has.some((h) => alike(h, old) || alike(h, n)) ? [] : [{ ...n, before: old.words }];
  });
}

/** Fewer letters than this, "Ibid.", stand in a text by the way. */
const WORDED = 12;
/** Whether a footnote's words stand in the text now and did not before: somebody wrote them there, under a table or into their sentence. */
export function movedIntoText(was: WordRead, now: WordRead): (note: { readonly words: string }) => boolean {
  const [had, has] = [was, now].map((read) => read.paras.map((p) => spaced(p.words)));
  return ({ words }) => {
    const said = spaced(words);
    const holds = (paras: readonly string[] = []): boolean => paras.some((p) => p.includes(said));
    return said.length >= WORDED && holds(has) && !holds(had);
  };
}

type Kind = "comment" | "footnote" | "endnote";

/** The line of the notes of one kind; `take`: the call that takes these out. */
function notesSaid(kind: Kind, left: readonly Note[], lost: readonly Thing[], take: (left: readonly Note[]) => string): Told[] {
  if (left.length === 0) return [];
  const one = left.length === 1;
  const thingOf = (n: Note): Thing | undefined => lost.find((t) => t.kind === kind && spaced(t.words) === (n.before ?? n.words));
  const named = left.map((n) => [quoted(n.words), thingOf(n)?.place ?? ""].join(" ").trim());
  const missed = left.flatMap((n) => thingOf(n) ?? []);
  const what = one ? `the ${kind} ${named[0] ?? ""}` : `${left.length} ${kind}s (${some(named)})`;
  return [{ missed, finding: said(`${kind}s`, what, one, `out of the file's ${kind}s too (python-docx: ${take(left)}, then save)`, missed) }];
}

const outOfComments = (left: readonly Note[]): string =>
  left.length === 1
    ? `\`c = doc.comments.get(${left[0]?.id ?? ""})._comment_elm\`, \`c.getparent().remove(c)\``
    : `\`for i in (${left.map((n) => n.id).join(", ")}): c = doc.comments.get(i)._comment_elm; c.getparent().remove(c)\``;

const outOfNotes = (kind: Kind) => (left: readonly Note[]): string =>
  `\`p = next(r.target_part for r in doc.part.rels.values() if r.reltype.endswith("/${kind}s"))\`, \`x = parse_xml(p.blob)\`, \`for n in [n for n in x if n.get(qn("w:id")) in (${left.map((n) => `"${n.id}"`).join(", ")}${left.length === 1 ? "," : ""})]: x.remove(n)\`, \`p._blob = etree.tostring(x)\``;

/** `had` and `has`: what each of the two files holds; `lost`: what is gone where all round it stands; `heads`: the words of headers and footers whose section is told of. */
export function leftInWord(was: WordRead, now: WordRead, had: Holding, has: Holding, lost: readonly Thing[], heads: ReadonlySet<string>): { readonly findings: Finding[]; readonly told: ReadonlySet<Thing> } {
  const isMoved = movedIntoText(was, now);
  const all = [
    ...partsLeft(was, now, had, has, lost, heads),
    ...notesSaid("comment", notesLeft(commentsOf(was), commentsOf(now)), lost, outOfComments),
    ...(["footnote", "endnote"] as const).flatMap((kind) => notesSaid(kind, notesLeft(notesOf(was, kind), notesOf(now, kind)).filter((n) => !isMoved(n)), lost, outOfNotes(kind))),
  ];
  return { findings: all.map((t) => t.finding), told: new Set(all.flatMap((t) => t.missed)) };
}
