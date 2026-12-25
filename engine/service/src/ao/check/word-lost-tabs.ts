// Words that a tab or a line's end kept apart and that run into each other now: "Hire" at the left of a header and
// "Price list" at its right, "HirePrice list" once a script had written the line's words without the tab between them.
import { paragraphStyleName, type Piece, type Revision, type WBlock } from "../../core/index.ts";
import { some, type Finding } from "./things.ts";
import { isEntry, type WordRead } from "./word-read.ts";

/** What a field shows, whatever that is now, and a picture or another thing among the words. */
const [FIELD, THING] = ["\uE000", "\uE001"];
const isOut = (revs: readonly Revision[]): boolean => revs.some((r) => r.kind === "del" || r.kind === "moveFrom");

/** A paragraph's words as its pending changes leave them, "\t" for a tab and "\n" for a line's end among them. */
function lineOf(pieces: readonly Piece[]): string {
  return pieces.map((p): string => {
    if (p.k === "link") return lineOf(p.children);
    if (p.k === "mark" || isOut(p.revs)) return "";
    if (p.k === "control") return lineOf(p.children);
    if (p.k === "text") return p.text;
    if (p.k === "field") return FIELD;
    return p.k === "tab" ? "\t" : p.k === "break" ? "\n" : THING;
  }).join("");
}

function linesIn(r: WordRead, blocks: readonly WBlock[]): string[] {
  return blocks.flatMap((b): string[] => {
    if (b.k === "sdt") return linesIn(r, b.blocks);
    if (b.k === "tbl") return b.rows.flatMap((row) => row.cells.flatMap((c) => linesIn(r, c.blocks)));
    return isEntry(paragraphStyleName(r.view.wdoc.sheet, b.styleId)) ? [] : [lineOf(b.pieces)];
  });
}
const linesOf = (r: WordRead, is: RegExp): string[] => r.view.wdoc.stories.filter((s) => is.test(s.scope)).flatMap((s) => linesIn(r, s.blocks));

/** The word before a tab or a line's end, the one after it, and how many such its line has. */
interface Apart {
  readonly left: string;
  readonly right: string;
  readonly by: "tab" | "line break";
  readonly of: number;
}
const gapsIn = (line: string): number => line.trim().split(/[\t\n]/u).length - 1;
const apartIn = (line: string): Apart[] =>
  [...line.matchAll(/([^\s\uE000\uE001]*[\p{L}\p{N}.,:;)\]”’]) *([\t\n])\s*(?=(\uE000|[\p{L}\p{N}][^\s\uE000\uE001]*))/gu)].map(([, left = "", gap = "", right = ""]) => ({
    ...{ left, right, by: gap === "\t" ? "tab" : "line break", of: gapsIn(line) },
  }));

const wordsOf = (line: string): string[] => line.split(/\s+/u).filter((w) => w !== "");
const shown = (word: string): string => word.replaceAll(FIELD, "1").replaceAll(THING, "");
/** Letters of a word that tell it from the end of another. */
const OWN = 3;

/** The words of a line that hold two that stood apart; `isRunning`: a header's or a footer's, where the first may be another word by now. */
function joinedIn(line: string, apart: readonly Apart[], had: ReadonlySet<string>, isRunning: boolean): { readonly word: string; readonly by: Apart["by"] }[] {
  const [words, gaps] = [wordsOf(line), gapsIn(line)];
  return words.flatMap((word) => {
    if (had.has(word)) return [];
    const from = apart.find((a) => {
      if (a.of <= gaps || !word.endsWith(a.right)) return false;
      const left = word.slice(0, -a.right.length);
      if (left === a.left) return left.length > 1;
      return isRunning && /[\p{L}\p{N}.,)]$/u.test(left) && (a.right === FIELD || a.right.length >= OWN) && !words.includes(a.right);
    });
    return from === undefined ? [] : [{ word, by: from.by }];
  });
}

const PLACES: readonly (readonly [RegExp, string])[] = [[/^body$/u, "the text"], [/^hdr/u, "the header"], [/^ftr/u, "the footer"]];

export function lostTabs(was: WordRead, now: WordRead): Finding[] {
  return PLACES.flatMap(([is, at]): Finding[] => {
    const old = linesOf(was, is);
    const [stood, apart] = [new Set(old), old.flatMap(apartIn)];
    if (apart.length === 0) return [];
    const had = new Set(old.flatMap(wordsOf));
    const fresh = linesOf(now, is).filter((l) => !stood.has(l));
    const those = new Map(fresh.flatMap((l) => joinedIn(l, apart, had, at !== "the text")).map((j) => [shown(j.word), j.by] as const));
    if (those.size === 0) return [];
    const by = [...new Set(those.values())].join(" or ");
    return [{
      key: `lost tab ${[...those.keys()].join(" ")}`,
      at,
      seen: `the ${by} between two words is gone and they run into each other: ${some([...those.keys()].map((w) => `"${w}"`))}`,
      fix: `Put the ${by} back between them`,
      rank: 1,
    }];
  });
}
