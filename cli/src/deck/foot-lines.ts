// A number, date or footer line put on a slide that shows one of its own, as where two slides' lines are put on one
// file: in the words the slide's own line has it asks nothing a save does not do, with another slide's anchor or with
// none, and is passed over and said. With other words, or where the slide shows none, another slide's line is read as a
// new one with no anchor: it makes the slide's own, or is refused with what to write (placeholders.ts), and its own
// slide's deletion does not wait for it.
import type { PieceNode } from "@agentic-office/service/ao/deck";
import { sameBox, type Noted } from "./change.ts";
import { FIELD, isFoot, wordsOf } from "./comes.ts";
import type { DeckBase } from "./folder.ts";
import { ownFiles } from "./repeats.ts";

const nameOf = (p: PieceNode): string => p.label.split(" · ")[0] ?? "";

/** Whether line `p` asks no more than the slide's `own` line of its name shows; a new line's own box asks for a place. */
const asksNone = (p: PieceNode, own: PieceNode): boolean =>
  (wordsOf(p) === "" || wordsOf(p) === wordsOf(own) || (nameOf(p) !== "footer" && FIELD.test(wordsOf(p)) && FIELD.test(wordsOf(own)))) &&
  (p.anchor !== null || p.box === null || (own.box !== null && sameBox(p.box, own.box)));

/** The agent's files with no number, date or footer line of another slide's, and none beside the slide's own that says the same. */
export function footLines(
  base: DeckBase,
  files: ReadonlyMap<string, string>,
  refused: ReadonlySet<string>,
): { readonly files: ReadonlyMap<string, string>; readonly noted: readonly Noted[] } {
  const out = new Map(files);
  const noted: Noted[] = [];
  for (const [file, now] of ownFiles(base, files, refused)) {
    const shown = base.files[base.slides.find((s) => s.anchor === now.head?.anchor)?.file ?? ""] ?? "";
    const isOwn = (p: PieceNode): boolean => p.anchor !== null && shown.includes(`{${p.anchor}}`);
    /** A line of the slide's own under one put in above it, which belongs to the piece further up. */
    const holds = (l: string): boolean => [...l.matchAll(/\{\w{6}\}/gu)].some(([a]) => shown.includes(a));
    const feet = now.pieces.filter(isFoot);
    const put = feet.filter((p) => !isOwn(p));
    if (put.length === 0) continue;
    const lines = (files.get(file) ?? "").split("\n");
    for (const p of put) {
      const own = feet.find((x) => isOwn(x) && nameOf(x) === nameOf(p));
      const none = own !== undefined && asksNone(p, own);
      for (let i = p.line - 1; i < p.last && (i < p.line || !holds(lines[i] ?? "")); i++) lines[i] = none ? "" : (lines[i] ?? "").replace(/\{\w{6}\} ?/u, "");
      if (none) noted.push({ at: { file, line: p.line }, note: `the slide shows its own ${nameOf(p)}, {${own.anchor ?? ""}}: this line adds no second one` });
    }
    out.set(file, lines.join("\n"));
  }
  return { files: out, noted };
}
