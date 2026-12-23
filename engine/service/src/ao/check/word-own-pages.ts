// Where Word ended the pages of a file when it last saved it: it leaves a mark at each page's first words, which another
// program that lays the file out does not agree with throughout.
import type { OpenDocument } from "@agentic-office/contracts";
import { textContent, TOKEN } from "../../core/xml/index.ts";
import { wordRead } from "./word-read.ts";

/** How many letters tell a page's first words. */
const PROBE = 60;

/** The words of its first paragraph that each page but the first starts with as Word laid the file out; none for a file with no such marks. */
export function ownPages(doc: OpenDocument): string[] {
  const n = wordRead(doc).view.wdoc.stories.find((s) => s.scope === "body")?.named;
  if (n === undefined || !n.name.includes("w:lastRenderedPageBreak")) return [];
  const starts: number[] = [];
  let text = "";
  for (const [i, name] of n.name.entries()) {
    if (n.t.kind[i] !== TOKEN.start && n.t.kind[i] !== TOKEN.empty) continue;
    if (name === "w:lastRenderedPageBreak") starts.push(text.length);
    else if (name === "w:t") text += textContent(n.t, i);
    else if (name === "w:p") text += "\n";
    else if (name === "w:tab" || name === "w:br") text += " ";
  }
  return starts.map((at) => /[^\n]*\S[^\n]*/u.exec(text.slice(at, at + PROBE))?.[0] ?? "");
}
