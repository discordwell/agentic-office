// Cell notes written (ECMA-376 Part 1): each note a <comment> of the sheet's comments part, its author in <authors>,
// and a VML shape Excel draws it with (its x:Row and x:Column from 0, hidden until hovered), all through the one
// package writer. A sheet with no notes gets both parts, their relationships and <legacyDrawing>. VML is read and
// spliced as text, as core/refs does: it need not be well formed. A shape put into a part another program wrote names
// its own namespaces, as that part may declare them under other prefixes or on each shape alone. A note's text replaces
// the old one in the old one's runs' looks; a deleted note's comment and shape go. An answer goes under what stands, on
// lines of its own below its writer's name in bold, as Excel writes a name over a note, and the note's box grows to it.
import { columnLetters, type PartName } from "@agentic-office/types";
import { xstring } from "../calc/cells.ts";
import { relType, type PartPlan } from "../deck-write/parts.ts";
import { nextPartName, XML_DECLARATION } from "../opc/edits.ts";
import { packageParts, partBytes, relationshipsOf } from "../opc/index.ts";
import { childNamed, childrenNamed, listSplices, removal } from "../refs/sheet-xml.ts";
import { boxField, noteShapes, type NoteShape } from "../refs/parts/note-shapes.ts";
import type { Note, NoteHead, SheetModel } from "../sml/index.ts";
import { relOfType } from "../sml/book-parts.ts";
import { nameOf } from "../sml/notes.ts";
import { decodeXstring } from "../sml/strings.ts";
import { attributesOf, elementRange, escapeText, TOKEN, type XmlSplice } from "../xml/index.ts";
import { textContent } from "../xml/access.ts";
import type { XmlTokens } from "../xml/tokenize.ts";
import { furtherDown, heightOf, noteBox } from "./note-box.ts";
import { cellPrefix, relElement } from "./rows.ts";

const SML = "http://schemas.openxmlformats.org/spreadsheetml/2006/main";
const COMMENTS_TYPE = "application/vnd.openxmlformats-officedocument.spreadsheetml.comments+xml";
const VML_TYPE = "application/vnd.openxmlformats-officedocument.vmlDrawing";
/** CT_Worksheet's children after <legacyDrawing>. */
const AFTER_LEGACY = [
  "legacyDrawingHF",
  "drawingHF",
  "picture",
  "oleObjects",
  "controls",
  "webPublishItems",
  "tableParts",
  "extLst",
];
const VML_NAMES =
  'xmlns:v="urn:schemas-microsoft-com:vml" xmlns:o="urn:schemas-microsoft-com:office:office" xmlns:x="urn:schemas-microsoft-com:office:excel"';
/** The kind of shape a note is, which each note's shape names by this id. */
const NOTE_TYPE = "_x0000_t202";
const shapeType = (names: string): string =>
  `<v:shapetype${names} id="${NOTE_TYPE}" coordsize="21600,21600" o:spt="202" path="m,l,21600r21600,l21600,xe"><v:stroke joinstyle="miter"/><v:path gradientshapeok="t" o:connecttype="rect"/></v:shapetype>`;

export interface NoteWrite {
  readonly row: number;
  readonly col: number;
  /** null deletes the cell's note. */
  readonly text: string | null;
  /** Who a new note is by; a note rewritten keeps its author, unless `as` says otherwise. */
  readonly author: string;
  /**
   * What the text is to the note that stands: other words for what its author wrote, under which the answers stay, an
   * answer to it by `author`, or a note by `author` in its place.
   */
  readonly as?: "words" | "answer" | "instead";
  /** The names in the text of a new note that stand over what each wrote. */
  readonly heads?: readonly NoteHead[];
}

/** A note's text as a write leaves it. */
export function noteAfter({ text, author, as }: Pick<NoteWrite, "text" | "author" | "as">, was: Pick<Note, "text" | "heads"> | undefined): string {
  const words = text ?? "";
  if (was === undefined || as === undefined || as === "instead") return words;
  if (as === "answer") return `${was.text.replace(/\n+$/u, "")}\n${overAnswer(author)}:\n${words}`;
  const [own, answers] = ownWords(was);
  return `${was.text.slice(0, own)}${words}${answers === undefined ? "" : `\n${was.text.slice(answers)}`}`;
}

/** A name as it stands over an answer, on one line. */
const overAnswer = (author: string): string => nameOf(author).trim();

/** Where in a note its author's own words begin, and where the first answer under them does. */
function ownWords({ heads = [] }: Pick<Note, "heads">): readonly [number, number | undefined] {
  const [first, next] = heads;
  return first?.at === 0 ? [first.from, next?.at] : [0, first?.at];
}

const refOf = (n: NoteWrite): string => `${columnLetters(n.col)}${n.row}`;

/** A run of a comment's text: its <rPr> as the part holds it, "" when it has none, and its words. */
interface Run {
  readonly rPr: string;
  readonly text: string;
}

/** The runs of a comment's <text>; none where it holds its words bare. */
function runsOf(t: XmlTokens, comment: number): Run[] {
  const text = childNamed(t, comment, "text");
  if (text === undefined) return [];
  return childrenNamed(t, text, "r").map((r) => {
    const pr = childNamed(t, r, "rPr");
    const words = childNamed(t, r, "t");
    const range = pr === undefined ? null : elementRange(t, pr);
    return {
      rPr: pr === undefined || range === null || t.kind[pr] === TOKEN.empty ? "" : t.source.slice(range.from, range.to),
      text: words === undefined ? "" : decodeXstring(textContent(t, words)),
    };
  });
}

/**
 * A comment's words in the looks of the runs it held: the first run's look on the words they start with where those
 * are the first run's, as the bold name Excel writes over a note is, and the last run's on the rest, so a rewritten
 * note keeps its font. With no runs, the words bare, as Excel draws a note's own font.
 */
function bodyXml(p: string, text: string, runs: readonly Run[]): string {
  const bare = (s: string): string => `<${p}t xml:space="preserve">${xstring(s)}</${p}t>`;
  const [first, last] = [runs[0], runs.at(-1)];
  if (first === undefined || last === undefined || text === "") return bare(text);
  const run = (rPr: string, s: string): string => `<${p}r>${rPr}${bare(s)}</${p}r>`;
  const head = runs.length > 1 && first.text !== "" && text.startsWith(first.text) ? first.text : "";
  const rest = text.slice(head.length);
  return `${head === "" ? "" : run(first.rPr, head)}${rest === "" ? "" : run(last.rPr, rest)}`;
}

const commentXml = (p: string, n: NoteWrite, author: number | string, body: string): string =>
  `<${p}comment ref="${refOf(n)}" authorId="${author}"><${p}text>${body}</${p}text></${p}comment>`;

/** Excel's look of a note's words. */
const USUAL = (p: string): string => `<${p}rPr><${p}sz val="9"/><${p}color indexed="81"/><${p}rFont val="Tahoma"/><${p}family val="2"/></${p}rPr>`;
const isBoldAt = /<(?:[\w.-]+:)?b(?:\s[^>]*)?(?:\/>|>\s*<\/(?:[\w.-]+:)?b>)/u;
/** A look without bold, and with it. */
const notBold = (rPr: string): string => rPr.replace(isBoldAt, "");
const inBold = (p: string, rPr: string): string => notBold(rPr).replace(/^<[^>]*>/u, (open) => `${open}<${p}b/>`);

/** A stretch of runs, each cut where the stretch begins or ends in it. */
function between(runs: readonly Run[], from: number, to: number): Run[] {
  let at = 0;
  return runs.flatMap((r) => {
    const start = at;
    at += r.text.length;
    const text = r.text.slice(Math.max(0, from - start), Math.max(0, to - start));
    return text === "" ? [] : [{ rPr: r.rPr, text }];
  });
}

const runsXml = (p: string, runs: readonly Run[]): string =>
  runs.map((r) => `<${p}r>${r.rPr}<${p}t xml:space="preserve">${xstring(r.text)}</${p}t></${p}r>`).join("");

/** The words of a new note, the names in them over what each wrote in bold. */
function newBody(p: string, { text, heads = [] }: NoteWrite): string {
  const words = text ?? "";
  if (heads.length === 0) return bodyXml(p, words, []);
  const ends = heads.flatMap((h) => [h.at, h.at + h.author.length + 1]);
  const cuts = [0, ...ends, words.length];
  return runsXml(p, cuts.slice(1).flatMap((to, k) => { const text = words.slice(cuts[k], to); return text === "" ? [] : [{ rPr: k % 2 === 1 ? inBold(p, USUAL(p)) : USUAL(p), text }]; }));
}

/** The body of a comment as a write leaves it: what it does not say anew stands in its own looks. */
function bodyAfter(p: string, w: NoteWrite, was: readonly Run[], bare: string, note: Pick<Note, "text" | "heads"> | undefined): string {
  if (note === undefined || w.as === undefined || w.as === "instead") return bodyXml(p, w.text ?? "", w.as === "instead" ? [] : was);
  const runs = was.length > 0 ? was : [{ rPr: "", text: bare }];
  const plain = notBold(runs.at(-1)?.rPr || USUAL(p));
  if (w.as === "answer") {
    const stands = between(runs, 0, note.text.replace(/\n+$/u, "").length);
    return runsXml(p, [...stands, { rPr: inBold(p, plain), text: `\n${overAnswer(w.author)}:` }, { rPr: plain, text: `\n${w.text ?? ""}` }]);
  }
  const [own, answers] = ownWords(note);
  if (own === 0 && answers === undefined) return bodyXml(p, w.text ?? "", was);
  const look = between(runs, own, answers ?? Infinity).find((r) => r.text.trim() !== "")?.rPr ?? plain;
  const words = { rPr: look, text: `${w.text ?? ""}${answers === undefined ? "" : "\n"}` };
  return runsXml(p, [...between(runs, 0, own), words, ...(answers === undefined ? [] : between(runs, answers, Infinity))]);
}

/** A note's shape; `names` declares its namespaces where the part around it may not. */
function shapeXml(id: number, n: NoteWrite, sheet: SheetModel, names: string): string {
  const [r0, c0] = [n.row - 1, n.col - 1];
  const box = noteBox(sheet, n.row, n.col, n.text ?? "");
  return (
    `<v:shape${names} id="_x0000_s${id}" type="#${NOTE_TYPE}" style="position:absolute;margin-left:59.25pt;margin-top:1.5pt;width:${box.widthPt}pt;height:${box.heightPt}pt;z-index:${id};visibility:hidden" fillcolor="#ffffe1" o:insetmode="auto">` +
    `<v:fill color2="#ffffe1"/><v:shadow on="t" color="black" obscured="t"/><v:path o:connecttype="none"/><v:textbox style="mso-direction-alt:auto"><div style="text-align:left"></div></v:textbox>` +
    `<x:ClientData ObjectType="Note"><x:MoveWithCells/><x:SizeWithCells/><x:Anchor>${box.anchor.join(", ")}</x:Anchor><x:AutoFill>False</x:AutoFill><x:Row>${r0}</x:Row><x:Column>${c0}</x:Column></x:ClientData></v:shape>`
  );
}

const vmlText = (data: number, shapes: string): string =>
  `<xml ${VML_NAMES}>` +
  `<o:shapelayout v:ext="edit"><o:idmap v:ext="edit" data="${data}"/></o:shapelayout>` +
  `${shapeType("")}${shapes}</xml>`;

const textOfPart = (plan: PartPlan, part: PartName): string => {
  const b = partBytes(plan.doc, part);
  return b?.ok === true ? new TextDecoder("utf-8").decode(b.bytes) : "";
};

/** The next free VML block: one above every idmap a VML part of the package names. */
function nextBlock(plan: PartPlan): number {
  let top = 0;
  for (const p of packageParts(plan.doc))
    if (p.name.toLowerCase().endsWith(".vml"))
      for (const m of textOfPart(plan, p.name).matchAll(/idmap\b[^>]*\bdata="([\d,]+)"/gu))
        for (const d of (m[1] ?? "").split(",")) top = Math.max(top, Number(d) || 0);
  return top + 1;
}

/** The shapes of the notes `writes` add, numbered from above `first`. */
function shapesOf(writes: readonly NoteWrite[], first: number, sheet: SheetModel, names: string): string {
  let id = first;
  return writes
    .filter((w) => w.text !== null)
    .map((w) => shapeXml(++id, w, sheet, names))
    .join("");
}

const PIXELS: Readonly<Record<string, number>> = { px: 1, pt: 4 / 3, in: 96 };
/** A side of a shape as its style gives it, in pixels. */
function sideOf(body: string, side: "width" | "height"): { readonly px: number; readonly unit: string } | null {
  const m = new RegExp(`(?<![\\w-])${side}\\s*:\\s*([\\d.]+)(px|pt|in)`, "u").exec(body);
  return m === null ? null : { px: Number(m[1]) * (PIXELS[m[2] ?? ""] ?? 1), unit: m[2] ?? "pt" };
}

/** A note's shape made as tall as its words need where they need more than it has; it stays where it is, and as wide. */
function grown(shape: NoteShape, sheet: SheetModel, text: string): string {
  const [width, height] = [sideOf(shape.body, "width"), sideOf(shape.body, "height")];
  const more = width === null || height === null ? 0 : heightOf(text, width.px) - height.px;
  if (height === null || more <= 0) return shape.body;
  const tall = Math.round((height.px + more) / (PIXELS[height.unit] ?? 1));
  const body = shape.body.replace(/(?<![\w-])height\s*:\s*[\d.]+(?=px|pt|in)/u, `height:${tall}`);
  const anchor = boxField({ from: 0, to: body.length, body }, "Anchor");
  const at = (anchor?.value ?? "").split(",").map((n) => Number(n.trim()));
  if (anchor === null || at.length !== 8 || !at.every(Number.isInteger)) return body;
  return `${body.slice(0, anchor.from)}${[...at.slice(0, 6), ...furtherDown(sheet, at[6] ?? 0, at[7] ?? 0, more)].join(", ")}${body.slice(anchor.to)}`;
}

/** The part's text with each write's shape added, or taken off; a changed note keeps its shape, which an answer or other words of its writer's may make larger. */
function vmlAfter(
  text: string,
  writes: readonly NoteWrite[],
  had: ReadonlySet<string>,
  sheet: SheetModel,
): string {
  const cellOf = (s: NoteShape): string =>
    [boxField(s, "Row"), boxField(s, "Column")].map((f) => (f === null ? "" : Number(f.value) + 1)).join();
  const gone = new Set(writes.filter((w) => w.text === null).map((w) => `${w.row},${w.col}`));
  const said = new Map(writes.filter((w) => w.text !== null && w.as !== undefined).map((w) => [`${w.row},${w.col}`, w]));
  const now = (s: NoteShape): string => {
    const w = said.get(cellOf(s));
    if (gone.has(cellOf(s))) return "";
    return w === undefined ? s.body : grown(s, sheet, noteAfter(w, noteIn(sheet, w)));
  };
  const out = noteShapes(text).reduceRight((left, s) => left.slice(0, s.from) + now(s) + left.slice(s.to), text);
  const top = Math.max(1024, ...[...out.matchAll(/_x0000_s(\d+)/gu)].map((m) => Number(m[1])));
  const names = ` ${VML_NAMES}`;
  const fresh = shapesOf(writes.filter((w) => !had.has(`${w.row},${w.col}`)), top, sheet, names);
  if (fresh === "") return out;
  const added = `${out.includes(`"${NOTE_TYPE}"`) ? "" : shapeType(names)}${fresh}`;
  const end = /<\/xml\s*>\s*$/u.exec(out)?.index;
  if (end !== undefined) return `${out.slice(0, end)}${added}${out.slice(end)}`;
  return out.replace(/\s*\/>\s*$/u, () => `>${added}</xml>`);
}

/** The note that stands on a write's cell, no thread. */
const noteIn = (sheet: SheetModel, w: NoteWrite): Note | undefined => sheet.notes.find((n) => !n.threaded && n.at.row === w.row && n.at.col === w.col);

/** The author a comment names, which a replaced comment keeps. */
const authorIdOf = (t: XmlTokens, el: number): string | undefined =>
  attributesOf(t, el).find((a) => a.name === "authorId")?.raw;

/** Each author as an <author>, for <authors>. */
const authorsXml = (p: string, names: readonly string[]): string =>
  names.map((name) => `<${p}author>${escapeText(name)}</${p}author>`).join("");

/** An author's place among `names`, added at their end where it is new. */
function authorId(names: string[], author: string): number {
  const k = names.indexOf(author);
  return k >= 0 ? k : names.push(author) - 1;
}

/**
 * The comments part's edits: each write's comment replaced, removed or appended. A replaced comment keeps its
 * author, unless another's stands in its place; an appended one takes its write's, added once to <authors>, as is whoever
 * answers.
 */
function commentsSplices(
  plan: PartPlan,
  part: PartName,
  writes: readonly NoteWrite[],
  sheet: SheetModel,
): void {
  const t: XmlTokens = plan.tokens(part);
  const p = cellPrefix(t);
  const authors = childNamed(t, t.root, "authors");
  const had = authors === undefined ? [] : childrenNamed(t, authors, "author");
  const names = had.map((a) => textContent(t, a));
  const list = childNamed(t, t.root, "commentList");
  const comments = list === undefined ? [] : childrenNamed(t, list, "comment");
  // A comment may name an author that the list lacks, who is nobody by name and no new one.
  const most = Math.max(-1, ...comments.map((c) => Number(authorIdOf(t, c) ?? -1)).filter(Number.isInteger));
  if (writes.some((w) => w.text !== null)) while (names.length <= most) names.push("");
  const fresh: string[] = [];
  for (const w of writes) {
    const el = comments.find(
      (c) => attributesOf(t, c).find((a) => a.name === "ref")?.raw === refOf(w),
    );
    if (el === undefined) {
      if (w.text !== null) fresh.push(commentXml(p, w, authorId(names, w.author), newBody(p, w)));
      continue;
    }
    if (w.text === null) {
      plan.splice(part, removal(t, el));
      continue;
    }
    const words = childNamed(t, el, "text");
    const body = bodyAfter(p, w, runsOf(t, el), words === undefined ? "" : decodeXstring(textContent(t, words)), noteIn(sheet, w));
    // Whoever answers is on the list too, by which their name is known in the note's words.
    if (w.as === "answer") authorId(names, overAnswer(w.author));
    if (w.as === "instead" || words === undefined || authorIdOf(t, el) === undefined) plan.splice(part, { ...elementRange(t, el), text: commentXml(p, w, authorId(names, w.author), body) });
    else plan.splice(part, { ...elementRange(t, words), text: `<${p}text>${body}</${p}text>` });
  }
  const added: (readonly [string, string, readonly string[]])[] = [
    ["authors", authorsXml(p, names.slice(had.length)), ["commentList", "extLst"]],
    ["commentList", fresh.join(""), ["extLst"]],
  ];
  for (const [name, items, after] of added)
    if (items !== "") for (const s of listSplices(t, name, items, after)) plan.splice(part, s);
}

/** A new comments part and VML part for a sheet that has neither, with their relationships and <legacyDrawing>. */
function freshParts(
  plan: PartPlan,
  sheet: SheetModel & { readonly part: PartName },
  writes: readonly NoteWrite[],
  used: string[],
): void {
  const comments = nextPartName(plan.doc, "/xl/", "comments", "xml", used);
  used.push(comments);
  const names: string[] = [];
  const list = writes
    .filter((w) => w.text !== null)
    .map((w) => commentXml("", w, authorId(names, w.author), newBody("", w)))
    .join("");
  plan.add(
    comments,
    `${XML_DECLARATION}<comments xmlns="${SML}"><authors>${authorsXml("", names)}</authors><commentList>${list}</commentList></comments>`,
    COMMENTS_TYPE,
  );
  plan.relate(sheet.part, relType("comments"), { part: comments });
  const vml = relOfType(relationshipsOf(plan.doc, sheet.part), "vmlDrawing")?.part;
  if (vml != null) {
    const text = vmlAfter(textOfPart(plan, vml), writes, new Set(), sheet);
    plan.copy(vml, new TextEncoder().encode(text), null);
    return;
  }
  const name = nextPartName(plan.doc, "/xl/drawings/", "vmlDrawing", "vml", used);
  used.push(name);
  const block = nextBlock(plan);
  plan.add(name, vmlText(block, shapesOf(writes, block * 1024, sheet, "")), VML_TYPE);
  const rid = plan.relate(sheet.part, relType("vmlDrawing"), { part: name });
  const t = plan.tokens(sheet.part);
  const next = AFTER_LEGACY.map((n) => childNamed(t, t.root, n)).find((el) => el !== undefined);
  const at =
    next === undefined ? (t.start[t.pair[t.root] ?? t.root] ?? 0) : elementRange(t, next).from;
  plan.splice(sheet.part, {
    from: at,
    to: at,
    text: relElement(t, "legacyDrawing", rid),
  });
}

/** The sheet's notes as `writes` say; `had` holds the cells that held a note, "row,col". */
export function writeNotes(
  plan: PartPlan,
  sheet: SheetModel,
  writes: readonly NoteWrite[],
  had: ReadonlySet<string>,
  used: string[],
): void {
  if (sheet.part === null) throw new RangeError(`sheet ${sheet.name} has no part`);
  const rels = relationshipsOf(plan.doc, sheet.part);
  const comments = relOfType(rels, "comments")?.part;
  if (comments == null) {
    freshParts(plan, { ...sheet, part: sheet.part }, writes, used);
    return;
  }
  commentsSplices(plan, comments, writes, sheet);
  const vml = relOfType(rels, "vmlDrawing")?.part;
  if (vml != null) {
    const text = vmlAfter(textOfPart(plan, vml), writes, had, sheet);
    plan.copy(vml, new TextEncoder().encode(text), null);
  }
}
