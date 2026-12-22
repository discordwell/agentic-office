// A new piece's facts its add takes none of, written in the save that makes it: each a follow-up op that names the
// piece by tokens, which the save puts to the piece's anchor and name once its add has made it (send.ts). The add
// carries the key its piece is known by, `makes`; each follow-up names that key as the change it goes after.
import type { InchBox, PieceNode } from "@agentic-office/service/ao/deck";
import { change, q, type Change, type Problem } from "./change.ts";
import { noSize, TEXT_SIZE } from "./text-size.ts";
import { colourOf, fillIn, TWO_WORDS, WORDS_ON } from "./diff-colours.ts";
import { isMeasured, newFactWhy } from "./facts.ts";
import { noColon } from "./last-words.ts";
import { asksPara, PARA_KEYS, PARA_LOOKS } from "./para-looks.ts";
import { linkChanges, linkIn } from "./piece-link.ts";
import { fontSet, fontTyped, isFont } from "./piece-font.ts";

/** The key a new piece is known by until its add has made it: its line in the agent's file. */
export const pieceKey = (file: string, line: number): string => `${line}@${file}`;

/** What stands for a new piece's anchor in a follow-up op until its add has run. */
export const pieceToken = (key: string): string => `@piece:${key}`;

/** What stands for a new piece's name, an op's expect, until its add has run. */
export const nameToken = (key: string): string => `@name:${key}`;

/** What stands for the anchor of a new table's cell, by its row and column from 0, until its add has run. */
export const cellToken = (key: string, row: number, column: number): string => `@cell:${row}.${column}:${key}`;

/** Where the new piece's follow-ups go: its line, its slide's anchor (or a new slide's token) and its key. */
export interface NewPieceAt {
  readonly file: string;
  readonly line: number;
  readonly slide: string;
  readonly key: string;
}

/** The new piece put in the middle down the slide, at the height its add made it. */
export const centredDown = (at: NewPieceAt, line: Change["at"]): Change =>
  change(
    line,
    "centred down the slide",
    "deck.place",
    { targets: [{ anchor: pieceToken(at.key), expect: nameToken(at.key) }], align: "middle", to: "slide" },
    [pieceToken(at.key)],
    at.slide,
    at.key,
  );

/** A new piece's `text N pt`: its text's size, set once the piece is made, `of` its name; none without one. */
export function boxSize(at: NewPieceAt, p: PieceNode, problems: Problem[], of = "its"): Change[] {
  const fact = p.facts.find((f) => /^text \d/u.test(f));
  if (fact === undefined) return [];
  const pt = TEXT_SIZE.exec(fact)?.[1];
  const line = { file: at.file, line: at.line };
  if (pt === undefined) {
    problems.push({
      at: line,
      why: noSize(fact, "text 20 pt"),
    });
    return [];
  }
  const anchor = pieceToken(at.key);
  return [
    change(
      line,
      `${of} text set to ${pt} pt`,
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

/** A new piece's `link https://…`, set once the piece is made; `had`: the one it has from the piece it copies. */
export const newLink = (at: NewPieceAt, line: Change["at"], p: PieceNode, had = ""): Change[] =>
  linkChanges(
    line,
    { anchor: pieceToken(at.key), expect: nameToken(at.key), slide: at.slide, name: "its", after: at.key },
    had,
    linkIn(p.facts),
  );

/** A new piece's `font X`, set once it is made, `of` its name; none without one. */
export function newFont(at: NewPieceAt, line: Change["at"], facts: readonly string[], problems: Problem[], of = "its"): Change[] {
  const fact = fontTyped(facts);
  const to = { anchor: pieceToken(at.key), expect: nameToken(at.key), slide: at.slide, after: at.key, of };
  return fact === undefined ? [] : fontSet(line, to, fact, problems);
}

/** A new piece's alignment and spacing, set once it is made, `of` its name; none without one. */
export function newParas(at: NewPieceAt, line: Change["at"], facts: readonly string[], problems: Problem[], of = "its"): Change[] {
  return PARA_KEYS.flatMap((k) => {
    const all = facts.filter((f) => PARA_LOOKS[k].is.test(f));
    const [fact] = all;
    if (fact === undefined) return [];
    const ask = all.length > 1 ? `two \`${PARA_LOOKS[k].name}\` on one line: keep one` : asksPara(k, fact);
    if (typeof ask === "string") {
      problems.push({ at: line, why: ask });
      return [];
    }
    const anchor = pieceToken(at.key);
    const op = { set: ask.set, targets: [{ anchor, expect: nameToken(at.key) }], departure: true };
    return [change(line, `${of} ${ask.what}`, "deck.style", op, [anchor], at.slide, at.key)];
  });
}

/**
 * The add that makes a placeholder from its line, then what the line gives it beside its words (placeFacts). A fact not
 * written leaves the placeholder made, so it is named with no line of the file to keep.
 */
export function withFacts(add: Change, p: PieceNode, behind: Behind, problems: Problem[]): Change[] {
  const { file } = add.at;
  const key = pieceKey(file, p.line);
  const own: Problem[] = [];
  const looks = placeFacts({ file, line: p.line, slide: add.slide ?? "", key }, p, behind, false, own);
  problems.push(...own.map(({ why }) => ({ at: { file, line: null }, why: `the new ${p.label}'s ${why}` })));
  return looks.length === 0 ? [add] : [{ ...add, makes: key }, ...looks];
}

/** The colours a folder shows behind words that have no fill of their own, which a new line's fill is told from. */
export type Behind = readonly (string | null)[];

/** What the folder says is behind words: deck.md's usual colour (null: it says none), and each placeholder's own. */
export interface Grounded {
  readonly behind: string | null;
  readonly grounds: Readonly<Record<string, readonly string[]>>;
}

export const behindAt = (c: Grounded, placeholder: string): Behind => [c.behind, ...(c.grounds[placeholder] ?? [])];

/**
 * A new piece's `words X on Y`: its words' colour, and a fill of its own where Y is a colour none of `behind`; a Y that
 * names a picture is what is behind, no fill. Null where a part names no colour, named in `problems`.
 */
function boxColours(
  fact: string | undefined,
  behind: Behind,
  at: Problem["at"],
  problems: Problem[],
): Record<string, string> | null {
  const m = fact === undefined ? null : WORDS_ON.exec(fact);
  if (m === null) return {};
  const on = fillIn(m[2] ?? "");
  const asked = [
    ["color", m[1] ?? ""],
    ...(on === null || behind.includes(on) ? [] : [["fill", on]]),
  ];
  const set: Record<string, string> = {};
  for (const [key, sent] of asked) {
    const colour = colourOf(sent ?? "");
    if (colour === null) {
      problems.push({
        at,
        why: `${q(sent ?? "")} is no colour: write six hex digits, or a theme colour such as accent1`,
      });
      return null;
    }
    set[key ?? ""] = colour;
  }
  return set;
}

/** A new piece's colours, set once it is made, `of` its name. */
function coloured(at: NewPieceAt, line: Change["at"], set: Readonly<Record<string, string>>, of: string): Change[] {
  const said = [
    ...(set.color === undefined ? [] : [`${of} words set to ${set.color}`]),
    ...(set.fill === undefined ? [] : [`${set.color === undefined && of !== "its" ? `${of} ` : ""}filled with ${set.fill}`]),
  ];
  if (said.length === 0) return [];
  const anchor = pieceToken(at.key);
  const op = { set, targets: [{ anchor, expect: nameToken(at.key) }], departure: true };
  return [change(line, said.join(", "), "deck.style", op, [anchor], at.slide, at.key)];
}

const isPara = (f: string): boolean => PARA_KEYS.some((k) => PARA_LOOKS[k].is.test(f));

/** Why a size, a look or colours on the line of a placeholder with no words are not written. */
export const nothingToSize = (label: string, fact: string): string =>
  `${q(fact)} has no words to ${/^text \d/u.test(fact) ? "size" : isPara(fact) || isFont(fact) ? "set" : "colour"}: write the words with it, as \`${label} · ${fact}: words\``;

/** A placeholder's box as its new line writes it, where its layout gives another. */
function boxedAt(at: NewPieceAt, line: Change["at"], b: InchBox, of: string): Change[] {
  const anchor = pieceToken(at.key);
  const targets = [{ anchor, expect: nameToken(at.key) }];
  const [cx, cy] = [b.centred?.x === true, b.centred?.y === true];
  const place = (what: string, op: Record<string, unknown>): Change =>
    change(line, `${of} ${what}`, "deck.place", { targets, ...op }, [anchor], at.slide, at.key);
  const move = { ...(cx ? {} : { x: b.x }), ...(cy ? {} : { y: b.y }) };
  const said = `${cx ? "" : `x ${b.x.toFixed(2)} `}${cy ? "" : `y ${b.y.toFixed(2)} `}w ${b.w.toFixed(2)} h ${b.h.toFixed(2)}`;
  return [
    place(`placed at ${said}`, {
      ...(cx && cy ? {} : { move }),
      size: { w: b.w, h: b.h, keepAspect: false },
    }),
    ...(cx ? [place("centred across the slide", { align: "center", to: "slide" })] : []),
    ...(cy ? [place("centred down the slide", { align: "middle", to: "slide" })] : []),
  ];
}

/** The kinds of fact a new line of words takes (facts.ts). */
const NEW_WORDS = ["size", "font", "words", "alignment", "line spacing", "space before", "space after"];

/**
 * What a placeholder's new line gives it beside its words, set once a new slide's add has written them: its size, its
 * colours and its own box. `empty`: it has no words. A fact not written is named in `problems`, and the words stay.
 */
export function placeFacts(
  at: NewPieceAt,
  p: PieceNode,
  behind: Behind,
  empty: boolean,
  problems: Problem[],
): Change[] {
  const line = { file: at.file, line: at.line };
  const worded = p.facts.filter((f) => /^text \d/u.test(f) || WORDS_ON.test(f) || isPara(f) || isFont(f));
  const whys = [
    ...(empty ? worded.map((f) => nothingToSize(p.label, f)) : []),
    ...(worded.filter((f) => WORDS_ON.test(f)).length > 1 ? [TWO_WORDS] : []),
    ...p.facts.flatMap((f) => newFactWhy(f, NEW_WORDS) ?? []),
  ];
  problems.push(...whys.map((why) => ({ at: line, why })));
  const box = p.box === null ? [] : boxedAt(at, line, p.box, p.label);
  if (empty || whys.includes(TWO_WORDS)) return box;
  const set = boxColours(worded.find((f) => WORDS_ON.test(f)), behind, line, problems);
  return [...boxSize(at, p, problems, p.label), ...newFont(at, line, p.facts, problems, p.label), ...newParas(at, line, p.facts, problems, p.label), ...(set === null ? [] : coloured(at, line, set, p.label)), ...box];
}

/**
 * A new text box's facts, each set once the box is made: `text N pt`, `font X`, `words X on Y` (boxColours) and its link. Null where a fact
 * is none a save writes, or names no colour: the line is not written, and `problems` names the fact.
 */
export function boxFacts(
  at: NewPieceAt & { readonly lines: readonly number[] },
  p: PieceNode,
  behind: string | null,
  problems: Problem[],
): Change[] | null {
  const where = { file: at.file, line: at.line, lines: at.lines };
  const bare = p.paras.length === 0 ? noColon(p) : null;
  if (bare !== null) {
    problems.push({ at: where, why: bare });
    return null;
  }
  if ([p.text ?? "", ...p.paras.map((x) => x.text)].every((t) => t.trim() === "")) {
    problems.push({
      at: where,
      why: "a new text box gives its words, after its line's `: ` or on the lines under it, two spaces in",
    });
    return null;
  }
  const other = p.facts.find((f) => !isMeasured(f) && !/^(?:text \d|link \S)/u.test(f) && !WORDS_ON.test(f) && !isPara(f) && !isFont(f));
  if (other !== undefined) {
    problems.push({
      at: where,
      why: `${q(other)} is no fact a new text box takes: it takes \`text N pt\`, \`font X\`, \`centered\`, \`line 1.2\`, \`6 pt after\`, \`words RRGGBB on RRGGBB\` (its words' colour and its fill) and \`link https://…\`; drop the rest`,
    });
    return null;
  }
  if (p.facts.filter((f) => WORDS_ON.test(f)).length > 1) {
    problems.push({ at: where, why: TWO_WORDS });
    return null;
  }
  const set = boxColours(p.facts.find((f) => WORDS_ON.test(f)), [behind], where, problems);
  return set === null
    ? null
    : [...boxSize(at, p, problems), ...newFont(at, where, p.facts, problems), ...newParas(at, where, p.facts, problems), ...coloured(at, where, set, "its"), ...newLink(at, where, p)];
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
