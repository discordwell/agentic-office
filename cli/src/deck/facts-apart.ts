// The facts of a piece's line typed with no ` · ` between them, `text 24 pt bold`, or in other words than a folder's, parted
// into the facts they are (fact-runs.ts), which a save says once, however many lines are typed so.
import { factsIn, wordsAt } from "@agentic-office/service/ao/deck";
import type { At, Noted } from "./change.ts";
import { isFact } from "./facts.ts";
import { clausesOf } from "./line-facts.ts";

/** A part of a line read as other facts than it was typed as. */
export interface Run {
  readonly at: At;
  readonly typed: string;
  readonly read: string;
}

/** A piece's line with its facts parted, each part read so put on `runs`; `shown`: the line as the folder showed it. */
export function factsApart(line: string, shown: string, at: At, runs: Run[]): string {
  // A line with no words may end at its colon.
  const end = wordsAt(line) < 0 && line.endsWith(":") ? line.length - 1 : wordsAt(line);
  const [label = "", ...facts] = (end < 0 ? line : line.slice(0, end)).split(" · ");
  const was = clausesOf(wordsAt(shown) < 0 ? shown : shown.slice(0, wordsAt(shown)));
  const read = facts.map((typed) => {
    const now = was.includes(typed.trim()) ? typed : factsIn(typed, !isFact(typed)).join(" · ");
    if (now !== typed) runs.push({ at, typed: typed.trim(), read: now });
    return now;
  });
  return [label, ...read].join(" · ") + (end < 0 ? "" : line.slice(end));
}

export function runsSaid(runs: readonly Run[]): Noted[] {
  const [first] = runs;
  if (first === undefined) return [];
  const others = new Set(runs.map((r) => `${r.at.file}:${r.at.line}`)).size - 1;
  const more = others === 0 ? "" : `, and ${others === 1 ? "one other line is" : `${others} other lines are`} read so`;
  return [{ at: first.at, note: `\`${first.typed}\` is read as \`${first.read}\`${more}: a line's facts are parted by \` · \`` }];
}
