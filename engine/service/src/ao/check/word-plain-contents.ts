// A list of contents typed as plain words, the headings under "Contents" with no page beside them, in a file whose
// pages are numbered: a reader finds nothing by it, and it stays as typed when a heading changes. A list whose lines
// are links leads to its parts without a page, and an agenda is no list of contents: the title over it tells.
import type { OpenDocument } from "@agentic-office/contracts";
import type { Piece } from "../../core/index.ts";
import { headingText, spread } from "./word-contents.ts";
import { fieldsIn, unendedIn } from "./word-fields.ts";
import { wordRead, type TextPara, type WordRead } from "./word-read.ts";

const TITLE =
  /^(?:\d+[.)]?\s*)?(?:(?:table of )?contents|innhold(?:sfortegnelse)?|indhold(?:sfortegnelse)?|innehåll(?:sförteckning)?|inhalt(?:sverzeichnis|sübersicht)?|inhoud(?:sopgave)?|table des matières|sommaire|índice|indice|contenidos?|tabla de contenidos?|sommario|sumário|sisällys(?:luettelo)?|spis treści|obsah|содержание|оглавление)\s*:?$/iu;
/** Fewer lines than this are a short list of a short file. */
const SEVERAL = 3;

const linked = (pieces: readonly Piece[]): boolean => pieces.some((x) => x.k === "link");

/** The lines under the title `at`, up to an empty one or the next heading, where each but one at most is a heading's words. */
function linesUnder(r: WordRead, at: number): TextPara[] {
  const after = r.paras.slice(at + 1);
  const end = after.findIndex((p) => p.said === "" || p.heading !== null || p.cell);
  const lines = end < 0 ? after : after.slice(0, end);
  const headings = new Set(after.slice(lines.length).flatMap((p) => (p.heading === null ? [] : [headingText(p.said)])));
  const named = lines.filter((p) => headings.has(headingText(p.said)));
  return named.length >= SEVERAL && named.length >= lines.length - 1 && !lines.some((p) => linked(p.para.pieces)) ? named : [];
}

/** How many entries a list of contents typed as plain words has; null for none. */
export function plainContents(doc: OpenDocument): number | null {
  const r = wordRead(doc);
  const { stories } = r.view.wdoc;
  const fields = stories.flatMap((s) => [...fieldsIn(s.named), ...unendedIn(s.named)].map((f) => ({ name: f.name, scope: s.scope })));
  if (fields.some((f) => f.name === "TOC") || !fields.some((f) => f.name === "PAGE" && /^(?:hdr|ftr)/u.test(f.scope))) return null;
  const title = r.paras.findIndex((p) => TITLE.test(p.said));
  const lines = title < 0 ? [] : linesUnder(r, title);
  return lines.length > 0 && spread(r, lines) ? lines.length : null;
}
