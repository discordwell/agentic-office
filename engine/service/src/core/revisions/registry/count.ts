// A Word file's tracked changes as a reviewer counts them, by kind and by author: one count for the folder's guide,
// a save's receipt and ao look, so that a reply can quote any of them.
import type { OpenDocument, RevisionEntry } from "@agentic-office/contracts";
import { packageParts, partBytes } from "../../opc/index.ts";
import { child, children, type Named, readDocument } from "../../wml/index.ts";
import { decodeAttribute } from "../../xml/index.ts";
import { formatChanges } from "./formats.ts";
import { revisionsIn } from "./registry.ts";

/** The parts whose paragraphs hold tracked changes a reviewer goes through: the body, notes, headers and footers. */
const STORY = /wordprocessingml\.(?:document\.main|footnotes|endnotes|header|footer)\+xml$/u;
const PARA = /<w:p(?:\s[^>]*[^/])?>[\s\S]*?<\/w:p>/gu;
/**
 * A revision's start or end, a whole run, a whole math run, or an equation's start; a revision that marks a
 * paragraph's or a row's mark closes itself, and runs do not nest.
 */
const MARK =
  /<w:(ins|del)\b([^>]*?)(\/?)>|<\/w:(?:ins|del)>|<w:r(?:\s[^>]*)?>[\s\S]*?<\/w:r>|<m:r(?:\s[^>]*)?>[\s\S]*?<\/m:r>|<m:(?:oMathPara|oMath)\b[^>]*>/gu;
/**
 * What a reviewer reads as changed: a run's or a math run's words, a picture, an embedded object, a symbol, or an
 * equation whole. A comment's or a note's reference holds none of these, and is no change a reviewer reads.
 */
const SHOWS = /^<m:oMath|<(?:w:(?:t|delText|drawing|pict|object|sym)|m:t)\b/u;

const keyOf = (head: string, attrs: string): string =>
  `${head} ${attrs}`.replace(/\s*w:id="[^"]*"/u, "");

type Kind = "ins" | "del" | "move" | "format";

/** The changes counted so far, by kind and by author ("" where a change names none). */
export interface ChangeCount {
  readonly kinds: Readonly<Record<Kind, number>>;
  readonly authors: ReadonlyMap<string, number>;
}
interface Tally {
  readonly kinds: Record<Kind, number>;
  readonly authors: Map<string, number>;
}

function tally(t: Tally, kind: Kind, author: string): void {
  t.kinds[kind] += 1;
  t.authors.set(author, (t.authors.get(author) ?? 0) + 1);
}

/**
 * Counted as a reviewer reads them: in each paragraph, the runs of words, objects and equations one after another
 * under revisions of one kind, author and date are one change, and the next one under another starts the next.
 */
function wordsIn(xml: string, t: Tally): void {
  for (const p of xml.match(PARA) ?? []) {
    const open: { kind: string; attrs: string; key: string }[] = [];
    let last: string | null = null;
    for (const m of p.matchAll(MARK)) {
      if (m[1] !== undefined && m[3] === "/") continue;
      if (m[1] !== undefined) {
        open.push({ kind: m[1], attrs: m[2] ?? "", key: keyOf(m[1], m[2] ?? "") });
        continue;
      }
      if (m[0].startsWith("</")) {
        open.pop();
        continue;
      }
      if (!SHOWS.test(m[0])) continue;
      const top = open.at(-1);
      if (top !== undefined && top.key !== last) {
        const author = decodeAttribute(/\bw:author="([^"]*)"/u.exec(top.attrs)?.[1] ?? "");
        tally(t, top.kind === "ins" ? "ins" : "del", author);
      }
      last = top?.key ?? null;
    }
  }
}

const BREAKS: Partial<Record<RevisionEntry["kind"], "ins" | "del">> = {
  para_mark_insertion: "ins",
  para_mark_deletion: "del",
};

/** Whether a paragraph mark's revision is of a section break alone: its paragraph ends a section and holds no more. */
function ofBreak(n: Named, mark: number): boolean {
  const pPr = n.t.parent[n.t.parent[mark] ?? -1] ?? -1;
  const para = n.t.parent[pPr] ?? -1;
  return child(n, pPr, "w:sectPr") >= 0 && children(n, para).length === 1;
}

/**
 * The document's tracked changes: its words' as wordsIn reads them, a section break's, which holds none, a move once
 * with both its places, as Word's pane shows one and as the registry keeps it, and its formats' as formatChanges
 * groups them.
 */
export function changeCount(doc: OpenDocument): ChangeCount {
  const t: Tally = { kinds: { ins: 0, del: 0, move: 0, format: 0 }, authors: new Map() };
  for (const part of packageParts(doc)) {
    if (!STORY.test(part.contentType ?? "")) continue;
    const read = partBytes(doc, part.name);
    if (read?.ok === true) wordsIn(new TextDecoder().decode(read.bytes), t);
  }
  const wdoc = readDocument(doc);
  const { entries, named } = revisionsIn(wdoc);
  for (const e of entries) {
    if (e.story === "cmt") continue;
    if (e.kind === "move") tally(t, "move", e.author);
    const n = named.get(e.part);
    const kind = BREAKS[e.kind];
    const mark = e.elements[0]?.el ?? -1;
    if (kind !== undefined && n !== undefined && ofBreak(n, mark)) tally(t, kind, e.author);
  }
  for (const f of formatChanges(wdoc)) if (f.story !== "cmt") tally(t, "format", f.author);
  return t;
}
