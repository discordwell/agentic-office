// A piece's own colours, as PowerPoint's font colour and shape fill set them: a text piece's `words 1F4E79 on FFFFFF`
// sets the colour of all its words and a fill of its own behind them, and a shape with no words its `fill 1F4E79`;
// each colour six hex digits or a theme colour such as accent1. A line that lost its words fact and nothing else asks
// for the usual colours deck.md names in place of the piece's own, and nothing of a piece that has none
// (usual-colours.ts); a line typed again without it changes no colours. A theme change leaves a typed-in colour as it
// is: only this line sets one.
import type { PieceNode } from "@agentic-office/service/ao/deck";
import { change, q, sameBox, type At, type Change, type Problem } from "./change.ts";
import { PARA_KEYS, PARA_LOOKS } from "./para-looks.ts";
import type { UsualBack } from "./usual-colours.ts";

/** `words 1F4E79 on FFFFFF`, or two colours before `on`; not `words drawn at …` nor `words over …`. */
export const WORDS_ON: RegExp = /^words ([^\s,]+(?:, [^\s,]+)*) on (.+)$/u;
/** `words 1F4E79`, the words' colour alone. */
export const INK: RegExp = /^words (\S+)$/u;
const FILL = /^fill (\S+)$/u;
/** Whether a fact names a piece's colours: its words', what is behind them, its fill. */
export const namesColours = (f: string): boolean => WORDS_ON.test(f) || INK.test(f) || FILL.test(f);
const COLOUR = /^(?:#?([0-9A-Fa-f]{6})|(dk1|lt1|dk2|lt2|tx1|tx2|bg1|bg2|accent[1-6]))$/u;

/** A colour as a save sends it: hex upper case, or the theme colour's name; null for any other text. */
export function colourOf(text: string): string | null {
  const m = COLOUR.exec(text.trim());
  return m === null ? null : (m[1]?.toUpperCase() ?? m[2] ?? null);
}

const factOf = (p: PieceNode, re: RegExp): RegExpExecArray | null =>
  p.facts.map((f) => re.exec(f)).find((m) => m !== null) ?? null;

/** What a line says is behind words where that is a picture: its name, with its colour there where that is read. */
const GROUND = /^(?:a|the|its) .*?(?:\(([0-9A-F]{6}) there\))?$/u;

/**
 * The fill that what a line names after `words … on` asks: its first word, a colour or not; null where it says what is
 * behind the words, a picture by its name or, as a folder an older ao laid out does, a colour said to be a sample.
 */
export const fillIn = (on: string): string | null =>
  GROUND.test(on) || on.includes(" (") ? null : (on.split(" ")[0] ?? "");

/** The colour a line shows behind words: the one it names, or the one the picture it names has there. */
export const shownBehind = (on: string): string => GROUND.exec(on)?.[1] ?? on.split(" ")[0] ?? "";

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

export const noColour = (sent: string): string =>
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

/** The line names no `words X on Y`, where it did. */
export const coloursGone = (base: PieceNode, now: PieceNode): boolean =>
  factOf(now, WORDS_ON) === null && factOf(base, WORDS_ON) !== null;

/** A piece's own size, typeface, alignment or spacing, which may go from its line with its colours (own-looks.ts). */
const isOwnLook = (f: string): boolean => /^(?:text \d|fonts? )/u.test(f) || PARA_KEYS.some((k) => PARA_LOOKS[k].is.test(f));

/**
 * The line lost its `words X on Y`: its box, its other facts and the words on it are as ao wrote them. A line
 * typed again leaves out what ao shows of its fit too, or has other words, in place of the lines under it even.
 */
const onlyColoursGone = (base: PieceNode, now: PieceNode): boolean =>
  coloursGone(base, now) &&
  (base.box === null || now.box === null ? base.box === now.box : sameBox(base.box, now.box)) &&
  now.text === base.text &&
  !now.paras.some((x) => x.line === now.line) &&
  base.facts
    .filter((f) => !WORDS_ON.test(f) && (!isOwnLook(f) || now.facts.includes(f)))
    .join(" · ") === now.facts.join(" · ");

/**
 * What a text piece's changed `words X on Y` asks: Y is the fill, but where it is what the line showed behind the words.
 * `usual`: deck.md's, which a line that names none shows.
 */
function wordsAsked(now: PieceNode, base: PieceNode, usual: string | null): Asked[] {
  const words = factOf(now, WORDS_ON);
  const was = factOf(base, WORDS_ON) ?? (usual === null ? null : WORDS_ON.exec(usual));
  const alone = words === null ? factOf(now, INK)?.[1] : undefined;
  if (alone !== undefined) return alone === was?.[1] ? [] : [asked("color", alone)];
  if (words === null || was === null || words[0] === was[0]) return [];
  const [ink, on, had] = [words[1] ?? "", words[2] ?? "", was[2] ?? ""];
  const fill = fillIn(on);
  return [
    ...(ink === was[1] ? [] : [inkAsked(ink, on)]),
    ...(fill === null || fill === shownBehind(had) ? [] : [asked("fill", fill)]),
  ];
}

/** What a line whose colours were deleted asks (usual-colours.ts); a fill of `none` is taken off. */
const backAsked = (back: UsualBack | undefined): Asked[] =>
  back === undefined
    ? []
    : [
        ...(back.color === null ? [] : [{ key: "color", colour: back.color } as const]),
        ...(back.fill === null
          ? []
          : [{ key: "fill", colour: back.fill === "none" ? null : back.fill } as const]),
      ];

/** The receipt's words for one part written: `words set to …`, `filled with …`, or the fill taken off. */
function said(key: string, colour: string | null, back: UsualBack | undefined): string {
  if (colour === null) return "its fill taken off";
  if (key === "fill") return `filled with ${back === undefined ? "" : "the usual "}${colour}`;
  return `words set to ${back?.usual === true ? "the usual " : ""}${colour}`;
}

/**
 * The colour change of one piece's line, as one op: its words' colour, its fill, or both. `usual`: deck.md's
 * `words X on Y`, for a text piece whose line names none; `back`: what this piece's line asks once it alone is gone. A
 * part that names no colour is named, not written; so is a line with two `words X on Y`, which names no one colour.
 */
export function colourChanges(
  at: At,
  t: Target,
  sides: {
    readonly base: PieceNode;
    readonly now: PieceNode;
    readonly usual: string | null;
    readonly back: UsualBack | undefined;
  },
  problems: Problem[],
): Change[] {
  const { base, now } = sides;
  if (now.facts.filter((f) => WORDS_ON.test(f)).length > 1) {
    problems.push({ at, why: TWO_WORDS });
    return [];
  }
  const fill = factOf(now, FILL)?.[1];
  const had = factOf(base, FILL)?.[1];
  const back = onlyColoursGone(base, now) ? sides.back : undefined;
  const parts: Asked[] = [
    ...(fill !== undefined && fill !== had ? [asked("fill", fill)] : []),
    ...wordsAsked(now, base, sides.usual),
    ...backAsked(back),
  ];
  const set: Record<string, string | null> = {};
  for (const a of parts)
    if ("why" in a) problems.push({ at, why: a.why });
    else set[a.key] = a.colour;
  if (back === undefined && sides.back !== undefined && coloursGone(base, now))
    problems.push(coloursStay(at, t.anchor, base));
  const keys = Object.keys(set);
  if (keys.length === 0) return [];
  const usualInk = sides.usual === null ? "" : (WORDS_ON.exec(sides.usual)?.[1] ?? "");
  const why =
    back === undefined || back.usual || back.color === null
      ? ""
      : ` (the usual ${usualInk} would not read there)`;
  const what = `{${t.anchor}} ${keys.map((k) => said(k, set[k] ?? null, back)).join(", ")}${why}`;
  const op = {
    set,
    targets: [{ anchor: t.anchor, expect: t.expect }],
    departure: true,
    // The usual colours written as deck.md says them, so the line that names none reads back so.
    ...(back === undefined ? {} : { asSaid: true }),
  };
  return [change(at, what, "deck.style", op, [t.anchor], t.slide)];
}

/** Why a line with two `words X on Y` is not written. */
export const TWO_WORDS = "two `words … on …` on one line: keep one";

/** A line that names no colours and changes none, with the colours its piece keeps: no fault. */
export const coloursStay = (at: At, a: string, base: PieceNode): Problem => ({
  at,
  why: `{${a}} ${factOf(base, WORDS_ON)?.[0] ?? ""}`,
  kept: true,
});
