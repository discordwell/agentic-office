// The last part of master.md: the words the layouts draw on their slides, and those of a master no piece's line of
// its own holds, a line a text however many layouts draw it. A save writes a changed line's words in every place that
// draws them, and takes them off where the line is deleted. The words of a master's own piece, on its line above, are
// written the same way.
import { drawnWords, masterPieces, type DrawnWords } from "@agentic-office/service/core/pieces";
import type { DeckModel } from "@agentic-office/service/core/pml";
import { oneLine, plainOf } from "@agentic-office/service/ao/deck";
import { drawsMaster } from "./master-seen.ts";
import { change, q, type At, type Change, type Problem } from "./change.ts";

export const MASTER_MD = "master.md";

/** A text, the anchor of the line of master.md that holds it, and the places that draw it, `the layouts "Cover" and "Divider"`. */
export interface WordsLine {
  readonly anchor: string;
  readonly words: string;
  readonly on: string;
  /** Whether the line of a master's own piece holds them, where they are changed. */
  readonly held: boolean;
  /** The slides that show them, by number. */
  readonly slides: readonly number[];
}

const HEAD = "## Words the layouts draw on their slides (a save writes a change to one, and takes off one whose line you delete)";
const LINE = /^\{([a-z0-9]+)\} words on [^\n]*?(?:: |:$)/u;
/** The layouts a line names; the rest are counted. */
const NAMED = 4;

/** `the layouts "Cover", "Divider"`. */
export function layoutsSaid(layouts: readonly string[]): string {
  const more = layouts.length - NAMED;
  return `the layout${layouts.length === 1 ? "" : "s"} ${layouts.slice(0, NAMED).map(q).join(", ")}${more > 0 ? ` and ${more} more` : ""}`;
}

function placesSaid(d: DrawnWords, several: boolean): string {
  const masters = [...new Set(d.at.flatMap((x) => (x.layout === null ? [x.master] : [])))];
  const layouts = [...new Set(d.at.flatMap((x) => x.layout ?? []))];
  return [
    ...(masters.length === 0 ? [] : [several ? `the master${masters.length === 1 ? "" : "s"} ${masters.map(q).join(", ")}` : "the master"]),
    ...(layouts.length === 0 ? [] : [layoutsSaid(layouts)]),
  ].join(" and ");
}

/** The anchor of the master's own piece whose line in master.md holds these words alone; null where none does. */
function pieceOf(deck: DeckModel, d: DrawnWords): string | null {
  const own = d.at.find((x) => x.layout === null && !x.inGroup && x.piece.text?.paragraphs.length === 1);
  return masterPieces(deck).find((m) => m.piece === own?.piece)?.anchor ?? null;
}

function slidesOf(deck: DeckModel, d: DrawnWords): number[] {
  const on = new Set(d.at.map((x) => x.part));
  return deck.slides.flatMap((s, i) => {
    const m = deck.masters.find((x) => x.part === s.master);
    return on.has(s.layout) || (m !== undefined && on.has(m.part) && drawsMaster(m, s)) ? [i + 1] : [];
  });
}

/** Every text the masters and layouts draw. */
export const wordsOf = (deck: DeckModel): WordsLine[] =>
  drawnWords(deck).map((d) => ({
    anchor: pieceOf(deck, d) ?? d.anchor,
    words: d.words,
    on: placesSaid(d, deck.masters.length > 1),
    held: pieceOf(deck, d) !== null,
    slides: slidesOf(deck, d),
  }));

export function wordsText(all: readonly WordsLine[]): string[] {
  const lines = all.filter((l) => !l.held).map((l) => `{${l.anchor}} words on ${l.on}: ${oneLine(l.words)}`);
  return lines.length === 0 ? [] : ["", HEAD, ...lines];
}

interface Taken {
  /** The file with these lines blank, so every other keeps its number. */
  readonly rest: string;
  readonly headed: boolean;
  readonly lines: ReadonlyMap<string, { readonly line: number; readonly words: string }>;
}

export function wordsTaken(text: string): Taken {
  const lines = new Map<string, { line: number; words: string }>();
  let headed = false;
  const rest = text.split("\n").map((l, i) => {
    const head = /^## words the layouts draw/iu.test(l);
    headed ||= head;
    const m = LINE.exec(l);
    if (m !== null) lines.set(m[1] ?? "", { line: i + 1, words: plainWords(l.slice(m[0].length)) });
    return head || m !== null ? "" : l;
  });
  return { rest: rest.join("\n"), headed, lines };
}

/** A line's words as the engine takes them: a line break stays its sign. */
const plainWords = (s: string): string => plainOf(s.trim()).replaceAll("\n", "↵");

/** `was` drawn as `words` wherever a master or a layout draws it. */
export function wordsChange(at: At, anchor: string, was: string, words: string): Change {
  const what = words === "" ? `{${anchor}} words ${q(was)} taken off` : `{${anchor}} words: ${q(words)}`;
  return change(at, what, "deck.picture", { masters: { was: plainWords(was), words: plainWords(words) } }, [anchor], null);
}

export function wordChanges(was: Taken, now: Taken, problems: Problem[]): Change[] {
  for (const [a, { line }] of now.lines)
    if (!was.lines.has(a))
      problems.push({ at: { file: MASTER_MD, line }, why: `{${a}} is no text a layout draws: a save changes the words of the lines ao wrote there` });
  return [...was.lines].flatMap(([a, old]) => {
    const line = now.lines.get(a);
    if (line === undefined)
      return now.headed ? [wordsChange({ file: MASTER_MD, line: null }, a, old.words, "")] : [];
    return line.words === old.words ? [] : [wordsChange({ file: MASTER_MD, line: line.line }, a, old.words, line.words)];
  });
}
