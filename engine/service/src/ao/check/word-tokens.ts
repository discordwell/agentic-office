// The paragraphs of a Word file's story and the words they show, read from the markup, a text box's among them once.
import type { OpenDocument } from "@agentic-office/contracts";
import { viewOf, type Named } from "../../core/index.ts";
import { textContent, TOKEN } from "../../core/xml/index.ts";

export const spaced = (t: string): string => t.replace(/[\s\u00a0\u202f]+/gu, " ").trim();

/** The words shown inside token `at`, a tab a space, those of a paragraph inside it left out; or, by "w:delText", those
 *  that a pending change takes out there. */
export function wordsAt(n: Named, at: number, held: "w:t" | "w:delText" = "w:t"): string {
  let out = "";
  for (let i = at + 1; i < (n.t.pair[at] ?? at); i++) {
    if (n.t.kind[i] !== TOKEN.start && n.t.kind[i] !== TOKEN.empty) continue;
    if (n.name[i] === "w:p") i = n.t.pair[i] ?? i;
    else if (n.name[i] === held) out += textContent(n.t, i);
    else if (n.name[i] === "w:tab" || n.name[i] === "w:br") out += " ";
  }
  return spaced(out);
}

/** The nearest token of this name that holds token `at`, or -1. */
export function over(n: Named, at: number, name: string): number {
  let up = n.t.parent[at] ?? -1;
  while (up >= 0 && n.name[up] !== name) up = n.t.parent[up] ?? -1;
  return up;
}

/** Whether token `at` stands in the copy of a drawing kept for older programs, which shows its words again. */
export const copied = (n: Named, at: number): boolean => over(n, at, "mc:AlternateContent") >= 0 && over(n, at, "mc:Choice") < 0;

/** The tokens of this name inside `within`, in their order, those of a copy left out. */
export function tokensOf(n: Named, name: string, within: number = n.t.root): number[] {
  const out: number[] = [];
  for (let i = within + 1; i < (n.t.pair[within] ?? n.t.count); i++) if (n.t.kind[i] === TOKEN.start && n.name[i] === name && !copied(n, i)) out.push(i);
  return out;
}

/** The words inside token `at`, those of its paragraphs with a space between. */
export const allWords = (n: Named, at: number): string => spaced([wordsAt(n, at), ...tokensOf(n, "w:p", at).map((p) => wordsAt(n, p))].join(" "));

/** The words of each table of the text, row by row and cell by cell. */
export function tableRows(doc: OpenDocument): string[][][] {
  const body = viewOf(doc).wdoc.stories.find((s) => s.scope === "body");
  return body === undefined ? [] : body.blocks.flatMap((b) => (b.k === "tbl" ? [b.rows.map((r) => r.cells.map((c) => allWords(body.named, c.at)))] : []));
}

/** Each table of the text by the words of its first row that has any, " | " between its cells. */
export function tableNames(doc: OpenDocument): string[] {
  const body = viewOf(doc).wdoc.stories.find((s) => s.scope === "body");
  if (body === undefined) return [];
  const n = body.named;
  const rowWords = (cells: readonly { readonly at: number }[]): string => cells.map((c) => allWords(n, c.at)).filter((w) => w !== "").join(" | ");
  return body.blocks.flatMap((b) => (b.k === "tbl" ? [b.rows.map((r) => rowWords(r.cells)).find((w) => w !== "") ?? ""] : []));
}
