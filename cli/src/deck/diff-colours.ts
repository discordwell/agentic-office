// A piece's own colours, as PowerPoint's font colour and shape fill set them: a text piece's `words 1F4E79 on FFFFFF`
// sets the colour of all its words and a fill of its own behind them, and a shape with no words its `fill 1F4E79`;
// each colour six hex digits or a theme colour such as accent1. A line without the words fact has the usual colours
// deck.md names, so deleting it asks for them: the usual words' colour, and the piece's own fill taken off, or set to
// the usual one where the usual colours stand on a piece's own fill. A theme change leaves a typed-in colour as it is:
// only this line sets one.
import type { PieceNode } from "@agentic-office/service/ao/deck";
import { change, q, type At, type Change, type Problem } from "./change.ts";

/** `words 1F4E79 on FFFFFF`, or two colours before `on`; not `words drawn at …` nor `words over …`. */
export const WORDS_ON: RegExp = /^words ([^\s,]+(?:, [^\s,]+)*) on (.+)$/u;
const FILL = /^fill (\S+)$/u;
const COLOUR = /^(?:#?([0-9A-Fa-f]{6})|(dk1|lt1|dk2|lt2|tx1|tx2|bg1|bg2|accent[1-6]))$/u;

/** A colour as a save sends it: hex upper case, or the theme colour's name; null for any other text. */
export function colourOf(text: string): string | null {
  const m = COLOUR.exec(text.trim());
  return m === null ? null : (m[1]?.toUpperCase() ?? m[2] ?? null);
}

const factOf = (p: PieceNode, re: RegExp): RegExpExecArray | null =>
  p.facts.map((f) => re.exec(f)).find((m) => m !== null) ?? null;

interface Target {
  readonly anchor: string;
  readonly expect: string;
  readonly slide: string;
}

/** What one part of a changed line asks: a colour to write, the piece's own fill taken off (null), or why not. */
type Asked =
  | { readonly key: "color" | "fill"; readonly colour: string }
  | { readonly key: "fill"; readonly colour: null }
  | { readonly key: "color" | "fill"; readonly why: string };

const noColour = (sent: string): string =>
  `${q(sent)} is no colour: write six hex digits, or a theme colour such as accent1`;

const asked = (key: "color" | "fill", sent: string): Asked => {
  const colour = colourOf(sent);
  return colour === null ? { key, why: noColour(sent) } : { key, colour };
};

/**
 * The words' colours a line asks: one colour, or the list ao shows of words that have several, which names no colour
 * a save could give them all.
 */
function inkAsked(ink: string, on: string): Asked {
  if (!ink.includes(",")) return asked("color", ink);
  const one = ink.split(",")[0]?.trim() ?? "";
  return {
    key: "color",
    why: `${q(ink)} is the colours of words that have several, as ao shows them; a save gives a piece's words one colour: write one, as \`words ${one} on ${on}\`, or leave the line's colours as ao shows them`,
  };
}

/** deck.md's usual colours, `words X on Y`, and what is behind a piece with no fill of its own: null where Y is a fill. */
interface Usual {
  readonly words: string | null;
  readonly behind: string | null;
}

/** The line's `words X on Y` was deleted: it asks for the usual colours. */
const deleted = (base: PieceNode, now: PieceNode): boolean =>
  factOf(now, WORDS_ON) === null && factOf(base, WORDS_ON) !== null;

/**
 * What a text piece's changed `words X on Y` asks: the first word after `on` is the fill, the rest what was read. A
 * deleted one asks for the usual colours: what is behind the usual words is no fill of the piece's own, so it is
 * taken off.
 */
function wordsAsked(now: PieceNode, base: PieceNode, usual: Usual): Asked[] {
  const back = deleted(base, now);
  const usualWords = usual.words === null ? null : WORDS_ON.exec(usual.words);
  const words = back ? usualWords : factOf(now, WORDS_ON);
  const was = factOf(base, WORDS_ON) ?? usualWords;
  if (words === null || was === null || words[0] === was[0]) return [];
  const [ink, on] = [words[1] ?? "", (words[2] ?? "").split(" ")[0] ?? ""];
  const fill: Asked =
    back && usual.behind !== null ? { key: "fill", colour: null } : asked("fill", on);
  return [
    ...(ink === was[1] ? [] : [inkAsked(ink, on)]),
    ...(on === (was[2] ?? "").split(" ")[0] ? [] : [fill]),
  ];
}

/** The receipt's words for one part written: `words set to …`, `filled with …`, or the fill taken off. */
function said(key: string, colour: string | null, usual: boolean): string {
  if (colour === null) return "its fill taken off";
  const the = usual ? "the usual " : "";
  return key === "fill" ? `filled with ${the}${colour}` : `words set to ${the}${colour}`;
}

/**
 * The colour change of one piece's line, as one op: its words' colour, its fill, or both. `usual`: deck.md's
 * `words X on Y`, for a text piece whose line names none. A part that names no colour is named, not written; so is a
 * line with two `words X on Y`, which names no one colour.
 */
export function colourChanges(
  at: At,
  t: Target,
  sides: { readonly base: PieceNode; readonly now: PieceNode; readonly usual: Usual },
  problems: Problem[],
): Change[] {
  const { base, now } = sides;
  if (now.facts.filter((f) => WORDS_ON.test(f)).length > 1) {
    problems.push({ at, why: TWO_WORDS });
    return [];
  }
  const fill = factOf(now, FILL)?.[1];
  const had = factOf(base, FILL)?.[1];
  const parts: Asked[] = [
    ...(fill !== undefined && fill !== had ? [asked("fill", fill)] : []),
    ...wordsAsked(now, base, sides.usual),
  ];
  const set: Record<string, string | null> = {};
  for (const a of parts)
    if ("why" in a) problems.push({ at, why: a.why });
    else set[a.key] = a.colour;
  const keys = Object.keys(set);
  if (keys.length === 0) return [];
  const usual = deleted(base, now);
  const what = `{${t.anchor}} ${keys.map((k) => said(k, set[k] ?? null, usual)).join(", ")}`;
  const op = {
    set,
    targets: [{ anchor: t.anchor, expect: t.expect }],
    departure: true,
    // The usual colours written as deck.md says them, so the line that names none reads back so.
    ...(usual ? { asSaid: true } : {}),
  };
  return [change(at, what, "deck.style", op, [t.anchor], t.slide)];
}

/** Why a line with two `words X on Y` is not written. */
export const TWO_WORDS = "two `words … on …` on one line: keep one";
