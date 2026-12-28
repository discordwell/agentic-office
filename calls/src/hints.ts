// What a reader of a Word file, a workbook or a deck comes to see only by pointing at something, clicking it or having it
// read out: what a link says under the mouse, the alternative text of a table or a box and the title beside one, and what
// a cell asks for. Each with its place in the file, by which `read` puts it on a line and `check` names it.
import type { OpenDocument } from "@agentic-office/contracts";
import { decodeAttribute, decodeText, packageParts, relationshipsOf } from "@agentic-office/service/core";
import type { PartName } from "@agentic-office/types";
import type { Hint } from "./types.ts";

export interface HintAt extends Hint {
  readonly part: PartName;
  /** Where in the part's text the thing it is of begins. */
  readonly at: number;
}

/** An element with the attributes that hold such words, each with what they are. */
interface Holder {
  readonly of: RegExp;
  readonly has: readonly (readonly [attribute: string, what: Hint["what"]])[];
  /** Only in an element of this kind, the last one that begins before it. */
  readonly in?: RegExp;
}
const LINKS: Holder = { of: /<a:hlink(?:Click|Hover|MouseOver)\b[^>]*>/gu, has: [["tooltip", "link"]] };
const HOLDERS: readonly (readonly [part: RegExp, holders: readonly Holder[]])[] = [
  [
    /^\/word\//u,
    [
      LINKS,
      { of: /<w:hyperlink\b[^>]*>/gu, has: [["w:tooltip", "link"]] },
      { of: /<w:tblCaption\b[^>]*>/gu, has: [["w:val", "alt_title"]] },
      { of: /<w:tblDescription\b[^>]*>/gu, has: [["w:val", "alt"]] },
      { of: /<wp:docPr\b[^>]*>/gu, has: [["title", "alt_title"]] },
    ],
  ],
  [/^\/ppt\/(?:slides|notesSlides|slideLayouts|slideMasters)\//u, [LINKS, { of: /<p:cNvPr\b[^>]*>/gu, has: [["title", "alt_title"]] }]],
  [/^\/xl\/drawings\//u, [LINKS, { of: /<xdr:cNvPr\b[^>]*>/gu, has: [["title", "alt_title"]] }, { of: /<xdr:cNvPr\b[^>]*>/gu, has: [["descr", "alt"]], in: /<xdr:nv(?:Sp|CxnSp|GrpSp)Pr>\s*$/u }]],
  [
    /^\/xl\/(?:work|chart)sheets\//u,
    [
      { of: /<(?:\w+:)?hyperlink\b[^>]*>/gu, has: [["tooltip", "link"]] },
      { of: /<(?:\w+:)?dataValidation\b[^>]*>/gu, has: [["promptTitle", "cell"], ["prompt", "cell"], ["errorTitle", "cell"], ["error", "cell"]] },
    ],
  ],
];
/** What a link that Word keeps as a field says: HYPERLINK "https://…" \o "…". */
const BY_FIELD = /<w:instrText\b[^>]*>[^<]*?\\o\s+(?:"|&quot;)([^"<]*?)(?:"|&quot;)/gu;

const FOUND = new WeakMap<OpenDocument, readonly HintAt[]>();

export function hintsIn(doc: OpenDocument): readonly HintAt[] {
  const had = FOUND.get(doc);
  if (had !== undefined) return had;
  const out = packageParts(doc).flatMap(({ name, xml }): HintAt[] => {
    const holders = xml === null || name.endsWith(".rels") ? [] : HOLDERS.filter(([part]) => part.test(name)).flatMap(([, all]) => all);
    const text = holders.length === 0 ? "" : (xml?.text ?? "");
    const own = holders.flatMap(({ of, has, in: within }) =>
      !has.some(([attribute]) => text.includes(` ${attribute}="`)) ? [] : [...text.matchAll(of)].flatMap((m) =>
        within !== undefined && !within.test(text.slice(Math.max(0, m.index - 40), m.index)) ? [] : has.flatMap(([attribute, what]) => {
          const words = decodeAttribute(new RegExp(`\\s${attribute}="([^"]*)"`, "u").exec(m[0])?.[1] ?? "").trim();
          return words === "" ? [] : [{ what, text: words, part: name, at: m.index }];
        }),
      ),
    );
    const fields = name.startsWith("/word/") && text.includes("\\o ") ? [...text.matchAll(BY_FIELD)].flatMap((m) => ((m[1] ?? "").trim() === "" || !m[0].includes("HYPERLINK") ? [] : [{ what: "link" as const, text: decodeText(m[1] ?? "").trim(), part: name, at: m.index }])) : [];
    return [...own, ...fields].sort((a, b) => a.at - b.at);
  });
  FOUND.set(doc, out);
  return out;
}

/** The lines with what each of them has of these. `lineOf`: the line that one stands on; none for one on no line that is given. */
export function withHints<L extends { readonly line: string }>(lines: readonly L[], hints: readonly HintAt[], lineOf: (h: HintAt) => string | null): L[] {
  if (hints.length === 0) return [...lines];
  const on = Map.groupBy(hints, lineOf);
  return lines.map((l) => {
    const own = on.get(l.line);
    return own === undefined ? l : { ...l, hints: own.map(({ what, text }) => ({ what, text })) };
  });
}

/** The box of a deck's slide that a place of its part is in, by the shape's number there; null for none. */
export function shapeAt(doc: OpenDocument, { part, at }: HintAt): number | null {
  const text = packageParts(doc).find((p) => p.name === part)?.xml?.text ?? "";
  const from = text.lastIndexOf("<p:cNvPr ", at);
  const id = from < 0 ? undefined : /\bid="(\d+)"/u.exec(text.slice(from, text.indexOf(">", from)))?.[1];
  return id === undefined ? null : Number(id);
}

/** The sheet's part that a drawing of a workbook is on; the part itself for any other. */
export function sheetPartOf(doc: OpenDocument, part: PartName): PartName {
  return packageParts(doc).find(({ name }) => /^\/xl\/(?:work|chart)sheets\/[^/]*\.xml$/u.test(name) && relationshipsOf(doc, name).some((r) => r.part === part))?.name ?? part;
}
/** The cells that a link or a rule of a sheet is on, as the file names them: "B7", "H5:H10 J5". */
export const cellsAt = (doc: OpenDocument, { part, at }: HintAt): string | null => {
  const text = packageParts(doc).find((p) => p.name === part)?.xml?.text ?? "";
  const own = text.slice(at, at + 4000);
  return /^[^>]*?\s(?:sq)?ref="([^"]*)"/u.exec(own)?.[1] ?? /^[^>]*>.*?<(?:\w+:)?sqref>([^<]*)</su.exec(own)?.[1] ?? null;
};
