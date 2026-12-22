// Cell notes written (ECMA-376 Part 1): each note a <comment> of the sheet's comments part, its author in <authors>,
// and a VML shape Excel draws it with (its x:Row and x:Column from 0, hidden until hovered), all through the one
// package writer. A sheet with no notes gets both parts, their relationships and <legacyDrawing>. VML is read and
// spliced as text, as core/refs does: it need not be well formed. A shape put into a part another program wrote names
// its own namespaces, as that part may declare them under other prefixes or on each shape alone. A note's text replaces the old one in the old one's
// runs' looks; a deleted note's comment and shape go.
import { columnLetters, type PartName } from "@agentic-office/types";
import { xstring } from "../calc/cells.ts";
import { relType, type PartPlan } from "../deck-write/parts.ts";
import { nextPartName, XML_DECLARATION } from "../opc/edits.ts";
import { packageParts, partBytes, relationshipsOf } from "../opc/index.ts";
import { childNamed, childrenNamed, removal } from "../refs/sheet-xml.ts";
import type { SheetModel } from "../sml/index.ts";
import { relOfType } from "../sml/book-parts.ts";
import { attributesOf, elementRange, escapeText, type XmlSplice } from "../xml/index.ts";
import { textContent } from "../xml/access.ts";
import type { XmlTokens } from "../xml/tokenize.ts";
import { noteBox } from "./note-box.ts";
import { cellPrefix } from "./rows.ts";

const SML = "http://schemas.openxmlformats.org/spreadsheetml/2006/main";
const R = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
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
const SHAPE = /<(?:[\w.-]+:)?shape\b[\s\S]*?<\/(?:[\w.-]+:)?shape>/gu;

export interface NoteWrite {
  readonly row: number;
  readonly col: number;
  /** null deletes the cell's note. */
  readonly text: string | null;
  /** Who a new note is by; a note rewritten keeps its author. */
  readonly author: string;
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
      rPr: range === null ? "" : t.source.slice(range.from, range.to),
      text: words === undefined ? "" : textContent(t, words),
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

const commentXml = (
  p: string,
  n: NoteWrite,
  author: number | string,
  runs: readonly Run[] = [],
): string =>
  `<${p}comment ref="${refOf(n)}" authorId="${author}"><${p}text>${bodyXml(p, n.text ?? "", runs)}</${p}text></${p}comment>`;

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

/** The part's text with each write's shape added, or taken off; a changed note keeps its shape. */
function vmlAfter(
  text: string,
  writes: readonly NoteWrite[],
  had: ReadonlySet<string>,
  sheet: SheetModel,
): string {
  const at = (s: string) => {
    const row = /<(?:[\w.-]+:)?Row>(\d+)</u.exec(s)?.[1];
    const col = /<(?:[\w.-]+:)?Column>(\d+)</u.exec(s)?.[1];
    return row === undefined || col === undefined ? "" : `${Number(row) + 1},${Number(col) + 1}`;
  };
  const gone = new Set(writes.filter((w) => w.text === null).map((w) => `${w.row},${w.col}`));
  const out = text.replace(SHAPE, (s) => (/ObjectType="Note"/u.test(s) && gone.has(at(s)) ? "" : s));
  const top = Math.max(1024, ...[...out.matchAll(/_x0000_s(\d+)/gu)].map((m) => Number(m[1])));
  const names = ` ${VML_NAMES}`;
  const fresh = shapesOf(writes.filter((w) => !had.has(`${w.row},${w.col}`)), top, sheet, names);
  if (fresh === "") return out;
  const added = `${out.includes(`"${NOTE_TYPE}"`) ? "" : shapeType(names)}${fresh}`;
  const end = /<\/xml\s*>\s*$/u.exec(out)?.index;
  if (end !== undefined) return `${out.slice(0, end)}${added}${out.slice(end)}`;
  return out.replace(/\s*\/>\s*$/u, () => `>${added}</xml>`);
}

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
 * author; an appended one takes its write's, added once to <authors>.
 */
function commentsSplices(
  plan: PartPlan,
  part: PartName,
  writes: readonly NoteWrite[],
): void {
  const t: XmlTokens = plan.tokens(part);
  const p = cellPrefix(t);
  const authors = childNamed(t, t.root, "authors");
  const had = authors === undefined ? [] : childrenNamed(t, authors, "author");
  const names = had.map((a) => textContent(t, a));
  const list = childNamed(t, t.root, "commentList");
  const comments = list === undefined ? [] : childrenNamed(t, list, "comment");
  const fresh: string[] = [];
  for (const w of writes) {
    const el = comments.find(
      (c) => attributesOf(t, c).find((a) => a.name === "ref")?.raw === refOf(w),
    );
    if (el !== undefined)
      plan.splice(
        part,
        w.text === null
          ? removal(t, el)
          : {
              ...elementRange(t, el),
              text: commentXml(p, w, authorIdOf(t, el) ?? authorId(names, w.author), runsOf(t, el)),
            },
      );
    else if (w.text !== null) fresh.push(commentXml(p, w, authorId(names, w.author)));
  }
  if (names.length > had.length && authors !== undefined) {
    const end = t.start[t.pair[authors] ?? authors] ?? 0;
    plan.splice(part, { from: end, to: end, text: authorsXml(p, names.slice(had.length)) });
  }
  if (fresh.length === 0) return;
  const at =
    list === undefined
      ? (t.start[t.pair[t.root] ?? t.root] ?? 0)
      : (t.start[t.pair[list] ?? list] ?? 0);
  const text =
    list === undefined ? `<${p}commentList>${fresh.join("")}</${p}commentList>` : fresh.join("");
  plan.splice(part, { from: at, to: at, text });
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
    .map((w) => commentXml("", w, authorId(names, w.author)))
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
    text: `<${cellPrefix(t)}legacyDrawing xmlns:r="${R}" r:id="${rid}"/>`,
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
  commentsSplices(plan, comments, writes);
  const vml = relOfType(rels, "vmlDrawing")?.part;
  if (vml != null) {
    const text = vmlAfter(textOfPart(plan, vml), writes, had, sheet);
    plan.copy(vml, new TextEncoder().encode(text), null);
  }
}
