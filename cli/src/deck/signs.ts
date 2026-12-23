// HTML's signs typed among a slide's words (../html-signs.ts), `****`, which marks none (../astray-marks.ts), and a line of dashes typed to part its pieces, which would
// stand on the slide, read before anything else reads the files.
import { ESCAPABLE } from "@agentic-office/contracts/marks";
import { emptyMarksOut, emptySaid } from "../astray-marks.ts";
import { marksIn, signsRead, signsSaid, type SignForm } from "../html-signs.ts";
import { linesSaid } from "../typed-rows.ts";
import type { Noted } from "./change.ts";
import type { DeckBase } from "./folder.ts";

const FORM: SignForm = { lineBreak: "↵", noBreak: "⍽", words: (c) => (ESCAPABLE.has(c) ? `\\${c}` : c), marked: marksIn };
const RULE = /^\s*(?:-{3,}|\*{3,}|_{3,})\s*$/u;

export function signsOff(base: DeckBase, files: ReadonlyMap<string, string>): { readonly files: ReadonlyMap<string, string>; readonly noted: readonly Noted[] } {
  const out = new Map(files);
  const noted: Noted[] = [];
  const held = Object.values(base.files).join("\n");
  for (const [file, text] of files) {
    const was = base.files[file] ?? "";
    if (!file.startsWith("slides/") || text === was) continue;
    const laid = new Set(was.split("\n"));
    const empty = emptyMarksOut(text.split("\n"), (l) => !laid.has(l), held);
    const { lines, read } = signsRead(empty.lines, (l) => !laid.has(l), held, FORM);
    const rules = lines.flatMap((l, k) => (RULE.test(l) && !laid.has(l) ? [k + 1] : []));
    if (empty.at.length + read.length + rules.length === 0) continue;
    out.set(file, lines.map((l, k) => (rules.includes(k + 1) ? "" : l)).join("\n"));
    if (empty.at.length > 0) noted.push({ at: { file, line: empty.at[0] ?? 1 }, note: emptySaid(empty.at) });
    if (read.length > 0) noted.push({ at: { file, line: read[0]?.line ?? 1 }, note: signsSaid(read) });
    if (rules.length > 0) noted.push({ at: { file, line: rules[0] ?? 1 }, note: `${linesSaid(rules)} of dashes left out: it would stand on the slide as words` });
  }
  return { files: out, noted };
}
