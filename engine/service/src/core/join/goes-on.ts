// A file on its way into a joined one, less what it had only as a file of its own: its title line, its heads and feet,
// its own count of pages, the new page it starts on. What is asked for of these goes before the file is joined, so that
// nothing of it, as the part of a head, comes along unseen.
import type { OpenDocument } from "@agentic-office/contracts";
import { markupAt } from "../constructs/xml.ts";
import { mainDocumentPart, replaceParts } from "../opc/index.ts";
import { styledProps } from "../styles/index.ts";
import { namedPart, readDocument, sectionProps, type Named, type WBlock, type WDoc, type WPara } from "../wml/index.ts";
import { child, children } from "../wml/names.ts";
import { dropAttribute } from "../deck-refs/xml-edits.ts";
import { attributesOf, elementRange, localName, spliceXml, type XmlSplice } from "../xml/index.ts";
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

const shownIn = (p: WPara): string => p.pieces.flatMap((x) => (x.k === "text" ? [x.text] : x.k === "link" ? x.children.flatMap((c) => (c.k === "text" ? [c.text] : [])) : [])).join("");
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

/** The paragraph gone, but for the section it ends. */
function withoutLine(n: Named, at: number): XmlSplice[] {
  const pPr = child(n, at, "w:pPr");
  if (child(n, pPr, "w:sectPr") < 0) return [goneAt(n, at)];
  return children(n, at).filter((c) => c !== pPr).map((c) => goneAt(n, c));
}

/** The file as it goes in, with its title line where that stays behind. */
export function lessOwn({ name, doc, on, untitled = false }: JoinFile): { readonly doc: OpenDocument; readonly title: string | null } {
  const part = mainDocumentPart(doc);
  const n = namedPart(doc, part);
  const line = untitled ? titleLine(readDocument(doc)) : null;
  const splices = n === null ? [] : [...(on === undefined ? [] : sectionCuts(n, on)), ...(line === null ? [] : withoutLine(n, line.at))];
  if (n === null || splices.length === 0) return { doc, title: null };
  const r = replaceParts(doc, [{ part, text: spliceXml(n.t.source, splices) }]);
  if (!r.ok) throw new Error(`${name} does not read without what it had of its own: ${r.refusal.detail}`);
  return { doc: r.doc, title: line?.text ?? null };
}
