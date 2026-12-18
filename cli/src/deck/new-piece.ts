// A new piece's facts its add takes none of, written in the save that makes it: each a follow-up op that names the
// piece by tokens, which the save puts to the piece's anchor and name once its add has made it (send.ts). The add
// carries the key its piece is known by, `makes`; each follow-up names that key as the change it goes after.
import type { PieceNode } from "@agentic-office/service/ao/deck";
import { change, q, type Change, type Problem } from "./change.ts";
import { TEXT_SIZE } from "./departs.ts";

/** The key a new piece is known by until its add has made it: its line in the agent's file. */
export const pieceKey = (file: string, line: number): string => `${line}@${file}`;

/** What stands for a new piece's anchor in a follow-up op until its add has run. */
export const pieceToken = (key: string): string => `@piece:${key}`;

/** What stands for a new piece's name, an op's expect, until its add has run. */
export const nameToken = (key: string): string => `@name:${key}`;

/** Where the new piece's follow-ups go: its line, its slide's anchor (or a new slide's token) and its key. */
export interface NewPieceAt {
  readonly file: string;
  readonly line: number;
  readonly slide: string;
  readonly key: string;
}

/** A new text box's `text N pt`: its text's size, set once the box is made; none without one. */
export function boxSize(at: NewPieceAt, p: PieceNode, problems: Problem[]): Change[] {
  const fact = p.facts.find((f) => /^text \d/u.test(f));
  if (fact === undefined) return [];
  const pt = TEXT_SIZE.exec(fact)?.[1];
  const line = { file: at.file, line: at.line };
  if (pt === undefined) {
    problems.push({
      at: line,
      why: `${q(fact)} is no text size: write one size, as \`text 20 pt\``,
    });
    return [];
  }
  const anchor = pieceToken(at.key);
  return [
    change(
      line,
      `its text set to ${pt} pt`,
      "deck.style",
      {
        set: { size: Number(pt) },
        targets: [{ anchor, expect: nameToken(at.key) }],
        departure: true,
      },
      [anchor],
      at.slide,
      at.key,
    ),
  ];
}

/**
 * The agent's files with the line of each new piece a save made given the piece's anchor, as the folder now names
 * it: a line of it the save did not write is then the piece's, and the lines under it its own.
 */
export function withMadeAnchors(
  files: ReadonlyMap<string, string>,
  pieces: Iterable<{ readonly file: string; readonly line: number; readonly anchor: string }>,
): Map<string, string> {
  const out = new Map(files);
  for (const p of pieces) {
    const lines = (out.get(p.file) ?? "").split("\n");
    const l = lines[p.line - 1];
    if (l === undefined) continue;
    lines[p.line - 1] = l.replace(/^(\s*)/u, `$1{${p.anchor}} `);
    out.set(p.file, lines.join("\n"));
  }
  return out;
}
