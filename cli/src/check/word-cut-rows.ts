// The words of a table's cell that its rows cut off, each being exactly so high, and those of a text box of a set size:
// Word draws both at their height and nothing of what runs below, while the file and its text have them whole. Reckoned
// from the file alone, as a save reckons it (core/drawn), and said only where letters go and not the blank under them.
import { randomBytes } from "node:crypto";
import type { OpenDocument } from "@agentic-office/contracts";
import { cut, isUneven, some, type Finding } from "@agentic-office/service/ao/check";
import { mintInitialAnchors } from "@agentic-office/service/core/anchors";
import { drawnIn } from "@agentic-office/service/core/drawn";
import type { WordLook } from "./parts.ts";

/** The share of a line that lies under its letters' feet. */
const UNDER_FEET = 0.22;

interface CutCell {
  readonly words: string;
  readonly needs: number;
  readonly lines: number;
  readonly high: number;
  readonly rows: number;
}
const lost = (c: CutCell): number => c.needs - c.high;
const start = (c: CutCell): string => c.words.split("\n")[0] ?? "";

function cutCells(doc: OpenDocument | null): CutCell[] {
  if (doc === null) return [];
  const drawn = drawnIn({ doc, anchors: mintInitialAnchors(doc, { bytes: (n) => new Uint8Array(randomBytes(n)) }) });
  return drawn.flatMap(({ level, words = "" }) => {
    if (level === undefined || words.trim() === "" || /\n\s*$/u.test(words)) return [];
    const cell = { words, needs: level.pt, lines: level.lines, high: level.high, rows: level.rows };
    return lost(cell) > (UNDER_FEET * cell.needs) / cell.lines ? [cell] : [];
  });
}

const pt = (n: number): string => `${Math.round(n * 10) / 10} pt`;

const high = ({ rows, high: h }: CutCell): string => (rows === 0 ? `it is ${pt(h)} high inside` : `${rows === 1 ? "its row is" : `its ${rows} merged rows together are`} exactly ${pt(h)} high`);

function saidOf(what: string, found: readonly CutCell[], grow: string): Finding[] {
  const [first] = found;
  if (first === undefined) return [];
  const one = found.length === 1;
  return [
    {
      key: `cut rows ${found.map(start).join("|")}`,
      at: `the ${what}${one ? "" : what.endsWith("x") ? "es" : "s"} ${some(found.map((c) => `"${cut(c.words.replaceAll("\n", " "), 48)}"`))}`,
      seen: `${one ? "it needs" : "the first needs"} ${pt(first.needs)} for its ${first.lines === 1 ? "line" : `${first.lines} lines`}, and ${high(first)}: Word cuts off what runs below`,
      fix: `Make ${one ? "its words" : "their words"} smaller or fewer, or ${grow}`,
      rank: 1,
    },
  ];
}

export function cutRowFindings({ was, now }: WordLook): Finding[] {
  const all = cutCells(now);
  if (all.length === 0) return [];
  const had = cutCells(was);
  const found = all.filter((c) => !had.some((o) => start(o) === start(c) && lost(o) > lost(c) - 1));
  // Which rows a merged cell runs over goes by its column, which cells in rows that count more columns than the table have not.
  const [boxes, cells] = [found.filter((c) => c.rows === 0), isUneven(now) ? [] : found.filter((c) => c.rows > 0)];
  return [
    ...saidOf("table cell", cells, `let the ${cells.length === 1 && cells[0]?.rows === 1 ? "row" : "rows"} grow (w:hRule="atLeast" in w:trHeight)`),
    // By itself a box may be as its author left it: its words show how much of them is meant to be seen.
    ...(was === null ? [] : saidOf("text box", boxes, "make the box higher")),
  ];
}
