// A piece's facts as people write them, given in the folder's own words: `size 18 pt` and `18pt`, `align right`,
// `color navy`, `background F4F1EA`, `border 1px 1F3A5F`. A fact in none of these forms stays as typed.
import { holdsBox, wordsAt } from "@agentic-office/service/ao/deck";
import { presetNamed } from "@agentic-office/service/core/pieces";
import { PRESET_COLORS } from "@agentic-office/service/core/pml";
import { colourOf } from "./diff-colours.ts";
import { clausesOf } from "./line-facts.ts";

const N = String.raw`\d+(?:\.\d+)?`;
const SIZE = new RegExp(`^(?:(?:font|text)[ -]?size|size|font|text)[:=]? ?(${N}) ?pts?$|^(?:(?:font|text)[ -]?size|size)[:=]? ?(${N})$|^((?:[5-9]|\\d\\d+)(?:\\.\\d+)?) ?pts?$`, "iu");
const ALIGN = /^(?:(?:text[ -])?align(?:ed|ment)?[:=]? ?(\w+)|(\w+)[ -]align(?:ed|ment)?)$/iu;
const SIDES: Readonly<Record<string, string>> = {
  left: "left",
  right: "right",
  center: "centered",
  centre: "centered",
  centered: "centered",
  centred: "centered",
  justify: "justified",
  justified: "justified",
};
const INK = /^(?:(?:text|font|words?)[ -])?colou?r[:=]? ?(\S+)$|^(?:text|words)[:=]? (\S+)$/iu;
const FILL = /^(?:fill(?:ed)?(?: colou?r)?|background(?:[ -]colou?r)?|bg|shading|shaded)[:=]? (?:with )?(\S+)$/iu;
const OUTLINE = /^(?:outlined?|border(?:ed)?|stroke|line)[:=]? (.+)$/iu;
const NO_FILL = /^(?:no fill|unfilled|transparent)$/iu;
const NO_OUTLINE = /^(?:no (?:border|line|stroke)|borderless|(?:outline|border|stroke)[:=]? none)$/iu;

/** A colour as a line writes it, from its digits, its theme name or its name in English; null for no colour. */
export const colourNamed = (s: string | undefined): string | null =>
  s === undefined ? null : (colourOf(s) ?? PRESET_COLORS.get(s.toLowerCase()) ?? null);

/** An outline's width and colour, typed in any order: points, or a browser's pixels. */
function outlineOf(said: string): string | null {
  const width = new RegExp(`(?:^| )(${N}) ?(pt|px)(?= |$)`, "iu").exec(said);
  const rest = (width === null ? said : said.replace(width[0], "")).replace(/\bsolid\b/iu, "").trim();
  const ink = colourNamed(rest);
  if (ink === null) return null;
  return `outline ${Number(width?.[1] ?? 1) * (width?.[2]?.toLowerCase() === "px" ? 0.75 : 1)} pt ${ink}`;
}

/** One fact in the folder's words; `alone`: what a colour that stands by itself sets on the piece. */
function factOf(typed: string, alone: "words" | "fill"): string {
  const size = SIZE.exec(typed);
  if (size !== null) return `text ${size[1] ?? size[2] ?? size[3] ?? ""} pt`;
  const align = ALIGN.exec(typed);
  const side = SIDES[(align?.[1] ?? align?.[2] ?? "").toLowerCase()];
  if (side !== undefined) return side;
  if (NO_FILL.test(typed)) return "no fill";
  if (NO_OUTLINE.test(typed)) return "no outline";
  const ink = INK.exec(typed);
  const sets: readonly (readonly [string, string | null])[] = [
    ["words", colourNamed(ink?.[1] ?? ink?.[2])],
    ["fill", colourNamed(FILL.exec(typed)?.[1])],
    [alone, colourNamed(typed)],
  ];
  const set = sets.find(([, c]) => c !== null);
  return set === undefined ? (outlineOf(OUTLINE.exec(typed)?.[1] ?? "") ?? typed) : `${set[0]} ${set[1] ?? ""}`;
}

/** A fact's name at the end of what stands before a colon, `· color: navy`. */
const KEY = / · (?:(?:font|text)[ -]?)?(?:size|colou?r|align(?:ment)?|fill|background(?:[ -]colou?r)?|border|outline|stroke)$/iu;

/** The line without the colon after a fact's name, which would end its facts there. */
function unkeyed(line: string): string {
  const at = wordsAt(line);
  const head = line.slice(0, Math.max(at, 0)).trimEnd();
  return KEY.test(head) ? unkeyed(`${head} ${line.slice(at + 1).trimStart()}`) : line;
}

/** The pieces whose facts are of other things: a chart's kind, a line's own width and colour. */
const OTHER = /^(?:table|chart|pieces|picture|drawing|group|arrow|line|connector)\b/iu;

/** A line of a text box, shape or placeholder with its facts after its box in the folder's words. */
export function factsRead(typed: string): string {
  const line = unkeyed(typed);
  const at = wordsAt(line);
  const head = at < 0 ? line.replace(/\s*:\s*$/u, "") : line.slice(0, at);
  const own = clausesOf(head);
  const name = (own[0] ?? "").replace(/^\{\w+\} /u, "");
  const box = own.findIndex(holdsBox);
  if (box < 0 || OTHER.test(name)) return typed;
  const alone = presetNamed(name) === null ? "words" : "fill";
  const read = own.map((f, k) => (k <= box ? f : factOf(f, alone)));
  return read.every((f, k) => f === own[k]) ? line : `${read.join(" · ")}${line.slice(head.length)}`;
}
