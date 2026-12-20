// A piece's own colours, as PowerPoint's font colour and shape fill set them: a text piece's `words 1F4E79 on FFFFFF`
// sets the colour of all its words and a fill of its own behind them, and a shape with no words its `fill 1F4E79`;
// each colour six hex digits or a theme colour such as accent1. A line without the words fact has the usual colours
// deck.md names. A theme change leaves a typed-in colour as it is: only this line sets one.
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

/** Each part of the line that changed: what it asks, or null when it names no colour, then why when not the form. */
interface Asked {
  readonly key: "color" | "fill";
  readonly sent: string;
  readonly colour: string | null;
  readonly why?: string;
}

/**
 * The words' colours a line asks: one colour, or the list ao shows of words that have several, which names no colour
 * a save could give them all.
 */
function inkAsked(ink: string, on: string): Asked {
  if (!ink.includes(","))
    return { key: "color", sent: ink, colour: colourOf(ink) };
  const one = ink.split(",")[0]?.trim() ?? "";
  return {
    key: "color",
    sent: ink,
    colour: null,
    why: `${q(ink)} is the colours of words that have several, as ao shows them; a save gives a piece's words one colour: write one, as \`words ${one} on ${on}\`, or leave the line's colours as ao shows them`,
  };
}

/** What a text piece's changed `words X on Y` asks: the first word after `on` is the fill, the rest what was read. */
function wordsAsked(now: PieceNode, base: PieceNode, usual: string | null): Asked[] {
  const words = factOf(now, WORDS_ON);
  const was = factOf(base, WORDS_ON) ?? (usual === null ? null : WORDS_ON.exec(usual));
  if (words === null || was === null || words[0] === was[0]) return [];
  const [ink, on] = [words[1] ?? "", (words[2] ?? "").split(" ")[0] ?? ""];
  return [
    ...(ink === was[1] ? [] : [inkAsked(ink, on)]),
    ...(on === (was[2] ?? "").split(" ")[0]
      ? []
      : [{ key: "fill" as const, sent: on, colour: colourOf(on) }]),
  ];
}

/**
 * The colour change of one piece's line, as one op: its words' colour, its fill, or both. `usual`: deck.md's
 * `words X on Y`, for a text piece whose line names none. A part that names no colour is named, not written.
 */
export function colourChanges(
  at: At,
  t: Target,
  sides: { readonly base: PieceNode; readonly now: PieceNode; readonly usual: string | null },
  problems: Problem[],
): Change[] {
  const { base, now } = sides;
  const fill = factOf(now, FILL)?.[1];
  const had = factOf(base, FILL)?.[1];
  const asked: Asked[] = [
    ...(fill !== undefined && fill !== had
      ? [{ key: "fill" as const, sent: fill, colour: colourOf(fill) }]
      : []),
    ...wordsAsked(now, base, sides.usual),
  ];
  const set: Record<string, string> = {};
  for (const a of asked)
    if (a.colour === null)
      problems.push({
        at,
        why:
          a.why ?? `${q(a.sent)} is no colour: write six hex digits, or a theme colour such as accent1`,
      });
    else set[a.key] = a.colour;
  const keys = Object.keys(set);
  if (keys.length === 0) return [];
  const what = `{${t.anchor}} ${keys.map((k) => (k === "fill" ? `filled with ${set[k] ?? ""}` : `words set to ${set[k] ?? ""}`)).join(", ")}`;
  const op = { set, targets: [{ anchor: t.anchor, expect: t.expect }], departure: true };
  return [change(at, what, "deck.style", op, [t.anchor], t.slide)];
}
