// The lines of a table's cells, as its line writes them (ao/deck cell-lines.ts): `lines 1 pt 808080` on every side of
// every cell, the same ` between rows` alone, or `no lines`; one taken off gives the table back the lines of its style.
// A new table's are set once its add has made it.
import { isLines, linesAsked, linesText, type LinesAsked, type PieceNode } from "@agentic-office/service/ao/deck";
import { change, q, type At, type Change, type Problem } from "./change.ts";
import { colourOf } from "./diff-colours.ts";
import { nameToken, pieceToken, type NewPieceAt } from "./new-piece.ts";
import { lostFact } from "./own-looks.ts";

interface Target {
  readonly anchor: string;
  readonly expect: string;
  readonly slide: string;
}

const FORMS = "`lines 1 pt 808080`, `lines 1 pt 808080 between rows` or `no lines`";
/** The widths PowerPoint's own list has, a quarter of a point to 6. */
const [LEAST, MOST] = [0.25, 6];

/** What a fact asks of a table of `rows` rows, its colour as a save sends it; null, named, for one that asks nothing. */
function asked(fact: string, rows: number, at: At, problems: Problem[]): LinesAsked | "none" | null {
  const refuse = (why: string): null => {
    problems.push({ at, why });
    return null;
  };
  const l = linesAsked(fact);
  if (l === null) return refuse(`${q(fact)} is no form of a table's lines a save writes: write ${FORMS}`);
  if (l === "none") return l;
  const color = colourOf(l.color);
  if (color === null) return refuse(`${q(l.color)} is no colour: write six hex digits, or a theme colour such as accent1`);
  if (l.pt < LEAST || l.pt > MOST) return refuse(`${q(fact)}: a line is from ${LEAST} to ${MOST} pt wide`);
  if (l.between && rows < 2) return refuse(`${q(fact)}: this table has one row, so no line stands between two`);
  return { ...l, color };
}

const linesOf = (p: PieceNode): string | undefined => p.facts.find(isLines);

function ruling(t: Target, at: At, whose: string, l: LinesAsked | "none" | null, after?: string): Change {
  const lines = l === null || l === "none" ? l : { pt: l.pt, color: l.color, ...(l.between ? { between: "rows" } : {}) };
  const what = l === null ? "lines taken off: its table style's are drawn now" : l === "none" ? "cells set to draw no lines" : linesSaid(l);
  return change(at, `${whose} ${what}`, "deck.table", { table: t.anchor, expect: t.expect, lines }, [t.anchor], t.slide, after);
}

const linesSaid = (l: LinesAsked): string =>
  `lines set to ${l.pt} pt ${l.color}${l.between ? " between its rows, and none else" : " on every side of its cells"}`;

/** A standing table's `lines …`, where it changed. */
export function tableLines(t: Target, at: At, base: PieceNode, now: PieceNode, problems: Problem[]): Change[] {
  const [was, is] = [linesOf(base), linesOf(now)];
  if (base.rows.length === 0 || was === is) return [];
  if (is === undefined) return lostFact(base, now, isLines) ? [ruling(t, at, `{${t.anchor}}`, null)] : [];
  const l = asked(is, now.rows.length, at, problems);
  return l === null ? [] : [ruling(t, at, `{${t.anchor}}`, l)];
}

/** A new table's; null, with nothing made, for one that asks none, named. */
export function newTableLines(at: NewPieceAt, line: At, p: PieceNode, problems: Problem[], of: string): Change[] | null {
  const fact = linesOf(p);
  if (fact === undefined) return [];
  const l = asked(fact, p.rows.length, line, problems);
  if (l === null) return null;
  const target = { anchor: pieceToken(at.key), expect: nameToken(at.key), slide: at.slide };
  return [ruling(target, { file: at.file, line: at.line }, of, l, at.key)];
}

/** The fact a deck.table op's `lines` sets, as the table's line shows it. */
export const linesSet = (op: Readonly<Record<string, unknown>>): string | null => {
  const { lines } = op;
  if (lines === "none") return linesText("none");
  if (typeof lines !== "object" || lines === null) return null;
  const { pt, color, between } = lines as { readonly pt: number; readonly color: string; readonly between?: string };
  return linesText({ pt, color, between: between !== undefined });
};
