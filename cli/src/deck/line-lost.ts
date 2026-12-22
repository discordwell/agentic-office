// A piece's own line taken out while the lines under it stay: they stand under the line above it then, and under the
// title's, or a slide number's, date's or footer's, they would be its words and the piece would go. Such lines are no
// title's: the piece's line is read as standing over them still, so the piece and its words stay where they are, which
// the receipt says. Under any other piece's line they are moved into that piece, as a box's words into another are, and
// so is a line that takes the place of the title's own words; under no piece's they are refused (still-typed.ts).
import { parseSlide, type PieceNode } from "@agentic-office/service/ao/deck";
import type { Noted } from "./change.ts";
import { knownOf, type DeckBase } from "./folder.ts";
import { nameOf } from "./kinds.ts";
import { ownFiles } from "./repeats.ts";

/** The line of a piece that says what the slide is about or is part of. */
const FRAME = /^\{[a-z0-9]+\} (?:title|subtitle|kicker|takeaway|slide number|footer|date)\b/u;
/** The anchor a line starts with. */
const FIRST = /^\s*\{([a-z0-9]+)\}/u;

/**
 * The first of `lines` that stood under `p`'s line, a paragraph or a chart's, and stands under one of the slide's frame
 * now, after its words. A table's rows and a group's members there are refused as they stand (misplaced.ts).
 */
function leftAt(p: PieceNode, had: readonly string[], lines: readonly string[]): number {
  const anchors = new Set(p.paras.map((x) => x.anchor));
  const drawn = new Set(p.chart === null ? [] : had.slice(p.line, p.last).filter((l) => !/^\s*(?:⚑|alt\b)/u.test(l)));
  let head = -1;
  return lines.findIndex((l, i) => {
    if (/^\S/u.test(l)) head = i;
    const over = lines[head] ?? "";
    if (head === i || !FRAME.test(over)) return false;
    const after = i > head + 1 || /: \S/u.test(over);
    return after && (anchors.has(FIRST.exec(l)?.[1] ?? "") || drawn.has(l));
  });
}

/** The agent's files with the line of each such piece back over the lines it held. */
export function linesLost(
  base: DeckBase,
  files: ReadonlyMap<string, string>,
  refused: ReadonlySet<string>,
): { readonly files: ReadonlyMap<string, string>; readonly noted: readonly Noted[] } {
  const stand = new Set([...files.values()].flatMap((t) => t.split("\n").map((l) => FIRST.exec(l)?.[1])));
  const known = knownOf(base);
  const out = new Map(files);
  const noted: Noted[] = [];
  for (const [file, now] of ownFiles(base, files, refused)) {
    const s = base.slides.find((x) => x.anchor === now.head?.anchor);
    const [text, shown] = [files.get(file) ?? "", base.files[s?.file ?? ""] ?? ""];
    if (text === shown) continue;
    const [had, lines] = [shown.split("\n"), text.split("\n")];
    for (const p of parseSlide(shown, known, base.layouts).pieces.filter((x) => !stand.has(x.anchor ?? ""))) {
      const at = leftAt(p, had, lines);
      if (at < 0) continue;
      lines.splice(at, 0, had[p.line - 1] ?? "");
      const name = `{${p.anchor ?? ""}} ${nameOf(p)}`;
      noted.push({
        at: { file, line: at + 1 },
        note: `the line of ${name} was taken out and the lines under it were not, so it is back and they stay in it: to delete the piece, take them out too`,
      });
    }
    out.set(file, lines.join("\n"));
  }
  return { files: out, noted };
}
