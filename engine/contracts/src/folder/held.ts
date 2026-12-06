// A save that refused no line but was held open by the layout notes its pages show, so a fix can still be saved in
// the same turn. A partial save names the notes too.
import { keep, type Line } from "../results/text.ts";
import { plural } from "../view/lines.ts";
import { listed } from "./claim-lines.ts";
import type { Held } from "./report.ts";

/** The layout notes this save made, as pages.md prints them; none when it made none. */
export const pagesLines = (pages: readonly string[] | undefined): Line[] =>
  pages === undefined || pages.length === 0
    ? []
    : [
        keep(`pages.md, as drawn now, has ${plural(pages.length, "layout note")} this save made:`),
        ...pages.map((p) => keep(p)),
      ];

/** The held save's head, its lines after the change lines, and its END line. */
export function openParts(pages: readonly string[]): {
  readonly head: string;
  readonly mid: readonly Line[];
  readonly end: string;
} {
  return {
    head: "SAVED, TURN OPEN doc_save",
    mid: [...pagesLines(pages), keep("claim: not judged yet · no claim attempt used")],
    end: "END saved, turn open · fix what the notes name and call doc_save again with your claim; a save with no change ends the turn as it is",
  };
}

/** The changes a refused or partial save held back with a refused line, by their lines and deletions. */
export function heldParts(held: readonly Held[]): string {
  const lines = [...new Set(held.flatMap((h) => ("at" in h ? [h.at.line] : [])))].sort(
    (a, b) => a - b,
  );
  const parts = [
    ...(lines.length === 0
      ? []
      : [`${lines.length === 1 ? "line" : "lines"} ${listed(lines.map(String))}`]),
    ...held.flatMap((h) =>
      "deleted" in h ? [`the deletion of ${listed(h.deleted.map((a) => `{${a}}`))}`] : [],
    ),
  ];
  return parts.length <= 1
    ? (parts[0] ?? "")
    : `${parts.slice(0, -1).join(", ")}, and ${parts.at(-1) ?? ""}`;
}

export const heldText = (held: readonly Held[]): string =>
  `held back: ${plural(held.length, "change")} that would save: ${heldParts(held)}`;
