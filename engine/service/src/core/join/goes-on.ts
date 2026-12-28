// A file on its way into a joined one, less what it had only as a file of its own: its title line, its heads and feet,
// its own count of pages, the new page it starts on. What is asked for of these goes before the file is joined, so that
// nothing of it, as the part of a head, comes along unseen.
import type { OpenDocument } from "@agentic-office/contracts";
import { markupAt } from "../constructs/xml.ts";
import { mainDocumentPart, relationshipsOf, replaceParts, type PartEdit } from "../opc/index.ts";
import { removes } from "../revisions/read/shape.ts";
import { styledProps } from "../styles/index.ts";
import { namedPart, readDocument, sectionProps, type Named, type Piece, type WBlock, type WDoc, type WPara } from "../wml/index.ts";
import { attr, child, children } from "../wml/names.ts";
import { dropAttribute } from "../deck-refs/xml-edits.ts";
import { attributesOf, elementRange, localName, spliceXml, TOKEN, type XmlSplice } from "../xml/index.ts";
import type { JoinFile } from "./file.ts";
import { SECT_ORDER } from "./sections.ts";
import { placed } from "./source.ts";
import { goneAt } from "./theme.ts";

/** What of the file before it a file goes on with, in the place of its own. */
export interface GoesOn {
  /** The page it ends on. */
  readonly page: boolean;
  readonly heads: boolean;
  readonly numbers: boolean;
}

const HEAD = /^w:(?:header|footer)Reference$/u;

function sectionCuts(n: Named, on: GoesOn): XmlSplice[] {
  return sectionProps(n).flatMap((sect, k): XmlSplice[] => {
    const out: XmlSplice[] = [];
    const kids = children(n, sect);
    if (on.heads) out.push(...kids.filter((c) => HEAD.test(n.name[c] ?? "") || n.name[c] === "w:titlePg").map((c) => goneAt(n, c)));
    const numbers = child(n, sect, "w:pgNumType");
    const start = numbers < 0 || !on.numbers ? undefined : attributesOf(n.t, numbers).find((a) => localName(a.name) === "start");
    const gone = start === undefined ? null : dropAttribute(n.t, numbers, start.name);
    if (gone !== null) out.push(gone);
    if (!on.page || k > 0) return out;
    const type = child(n, sect, "w:type");
    const xml = markupAt(n, sect).tag("type", [["w:val", "continuous"]], true);
    return [...out, ...(type >= 0 ? [{ ...elementRange(n.t, type), text: xml }] : placed(n, sect, kids, [{ name: "w:type", xml }], SECT_ORDER))];
  });
}

/** The words of a line as it reads: none that a pending change takes out, and a space where a line breaks. */
function shownIn(p: WPara): string {
  const of = (x: Piece): string => {
    if (x.k === "text") return removes(x.revs) ? "" : x.text;
    if (x.k === "break" || x.k === "tab") return " ";
    return x.k === "link" || x.k === "control" ? x.children.map(of).join("") : x.k === "field" ? x.result.map(of).join("") : "";
  };
  return p.pieces.map(of).join("").replace(/\s+/gu, " ");
}
const paragraphs = (blocks: readonly WBlock[]): WPara[] => blocks.flatMap((b) => (b.k === "p" ? [b] : b.k === "sdt" ? paragraphs(b.blocks) : []));
/** The most letters of a line that is a title by its look alone. */
const TITLE = 150;

/**
 * The title line a file begins with: one in the style Title, the only heading of the first level, or a short line set
 * larger than the text, in the middle or bold; null for a file that begins otherwise, with a table or a picture too.
 */
export function titleLine(wdoc: WDoc): { readonly at: number; readonly text: string } | null {
  const body = wdoc.stories.find((s) => s.scope === "body")?.blocks ?? [];
  const [top] = body.filter((b) => b.k !== "p" || b.pieces.length > 0);
  const [p] = paragraphs(top === undefined ? [] : [top]);
  const text = p === undefined ? "" : shownIn(p).trim();
  if (p === undefined || text === "" || p.numPr !== null) return null;
  const { sheet } = wdoc;
  const nameOf = (x: WPara): string => sheet.byId.get(x.styleId ?? sheet.defaultParagraph ?? "")?.name?.toLowerCase() ?? "";
  const first = nameOf(p);
  const own = { at: p.at, text };
  if (first === "title") return own;
  if (first === "heading 1") return paragraphs(body).filter((x) => nameOf(x) === "heading 1").length === 1 ? own : null;
  if (/^heading \d$/u.test(first) || text.length > TITLE || /[.;:]$/u.test(text)) return null;
  const sizeOf = (sz: string | undefined): number => Number(sz ?? 20);
  const usual = sizeOf(styledProps(sheet, sheet.defaultParagraph, null).sz);
  const letters = p.pieces.flatMap((x) => (x.k === "text" ? [x.props] : []));
  return letters.length > 0 && letters.every((x) => sizeOf(x.sz) > usual) && (p.para.align === "center" || letters.every((x) => x.b === true)) ? own : null;
}

/** What a title line goes without a trace of: its words, and what stands for them. A picture in it is a letterhead's, say, and stays. */
const WORDS = new Set(["w:rPr", "w:t", "w:tab", "w:br", "w:cr", "w:noBreakHyphen", "w:softHyphen", "w:lastRenderedPageBreak", "w:footnoteReference", "w:endnoteReference", "w:commentReference", "w:fldChar", "w:instrText", "w:delText", "w:delInstrText"]);
const NOTES = new Set(["w:footnoteReference", "w:endnoteReference"]);

/** The names of the bookmarks that begin and end in the paragraph, upper case, and those of its notes: "w:footnote 3". */
interface TitleHeld {
  readonly splices: readonly XmlSplice[];
  readonly bookmarks: ReadonlySet<string>;
  readonly notes: ReadonlySet<string>;
}

/** The line gone: the whole paragraph, or its words alone where it ends a section or holds more than words. */
function withoutLine(n: Named, at: number): TitleHeld {
  const pPr = child(n, at, "w:pPr");
  const inside = Array.from({ length: (n.t.pair[at] ?? at) - at }, (_, k) => at + k + 1);
  const runs = inside.filter((i) => n.name[i] === "w:r" && n.t.kind[i] !== TOKEN.end);
  const other = runs.filter((r) => children(n, r).some((c) => !WORDS.has(n.name[c] ?? "")));
  const idOf = (i: number): string => attr(n, i, "w", "id") ?? "";
  const [starts, ends] = ["w:bookmarkStart", "w:bookmarkEnd"].map((name) => inside.filter((i) => n.name[i] === name)) as [number[], number[]];
  const whole = starts.filter((s) => ends.some((e) => idOf(e) === idOf(s)));
  const bookmarks = new Set(whole.map((s) => (attr(n, s, "w", "name") ?? "").toUpperCase()));
  const notes = new Set(inside.filter((i) => NOTES.has(n.name[i] ?? "")).map((i) => `${(n.name[i] ?? "").replace("Reference", "")} ${idOf(i)}`));
  const stays = child(n, pPr, "w:sectPr") >= 0 || other.length > 0;
  if (stays) return { splices: runs.filter((r) => !other.includes(r) && !other.some((o) => o < r && r < (n.t.pair[o] ?? o))).map((r) => goneAt(n, r)), bookmarks, notes };
  // A bookmark that goes on past the line, or ends in it, keeps its mark.
  const kept = [...starts, ...ends].filter((i) => !whole.some((s) => idOf(s) === idOf(i))).toSorted((a, b) => a - b).map((i) => n.t.source.slice(elementRange(n.t, i).from, elementRange(n.t, i).to));
  return { splices: [{ ...elementRange(n.t, at), text: kept.join("") }], bookmarks, notes };
}

/** The notes that only the title line called for. */
function withoutNotes(doc: OpenDocument, notes: ReadonlySet<string>): PartEdit[] {
  if (notes.size === 0) return [];
  return relationshipsOf(doc, mainDocumentPart(doc)).flatMap((r): PartEdit[] => {
    const n = /\/(?:foot|end)notes$/u.test(r.type) ? namedPart(doc, r.part) : null;
    const gone = n === null ? [] : children(n, n.t.root).filter((c) => notes.has(`${n.name[c]} ${attr(n, c, "w", "id") ?? ""}`));
    return n === null || r.part === null || gone.length === 0 ? [] : [{ part: r.part, text: spliceXml(n.t.source, gone.map((c) => goneAt(n, c))) }];
  });
}

/** The file as it goes in, with its title line where that stays behind, and the bookmarks that went with it. */
export function lessOwn({ name, doc, on, untitled = false }: JoinFile): { readonly doc: OpenDocument; readonly title: string | null; readonly gone: ReadonlySet<string> } {
  const part = mainDocumentPart(doc);
  const n = namedPart(doc, part);
  const line = untitled ? titleLine(readDocument(doc)) : null;
  const without = n === null || line === null ? null : withoutLine(n, line.at);
  const splices = n === null ? [] : [...(on === undefined ? [] : sectionCuts(n, on)), ...(without?.splices ?? [])];
  if (n === null || splices.length === 0) return { doc, title: null, gone: new Set() };
  const r = replaceParts(doc, [{ part, text: spliceXml(n.t.source, splices) }, ...withoutNotes(doc, without?.notes ?? new Set())]);
  if (!r.ok) throw new Error(`${name} does not read without what it had of its own: ${r.refusal.detail}`);
  return { doc: r.doc, title: line?.text ?? null, gone: without?.bookmarks ?? new Set() };
}
