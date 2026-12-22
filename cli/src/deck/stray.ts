// What a new table's, chart's or pieces block's own line holds past what one takes: a clause that is no fact of it,
// `chart column · Dogs`, or words after its colon. Each is named with where it goes and nothing is written, so no word
// of the line is lost in silence.
import type { PieceNode } from "@agentic-office/service/ao/deck";
import { q } from "./change.ts";

/** The clauses of a new piece's line after its name, those before its box and those after it. */
export const clausesOf = (p: Pick<PieceNode, "label" | "facts">): string[] =>
  [...p.label.split(" · ").slice(1), ...p.facts].map((x) => x.trim()).filter((x) => x !== "");

const GOES: Readonly<Record<"table" | "chart" | "pieces", (words: string) => string>> = {
  table: () => "words over a table are a text box's, a line of its own",
  chart: (w) => `its title goes on a line under it, \`title: ${w}\``,
  pieces: (w) => `a heading over them is \`· title ${w}\` on their line, and a piece's own words go on its \`- \` item`,
};

/** Why the words after the colon of a new table's, chart's or pieces block's line are not written; null with none. */
export function strayWords(p: Pick<PieceNode, "text">, what: keyof typeof GOES): string | null {
  const words = (p.text ?? "").trim();
  if (words === "") return null;
  return `${q(words)}, after the colon, is no part of a new ${what === "pieces" ? "pieces" : `${what}'s`} line: ${GOES[what](words)}`;
}
