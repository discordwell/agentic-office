// A piece's facts as people write them, given in the folder's own words: `size 18 pt` and `18pt`, `align right`,
// `color navy`, `background F4F1EA`, `border 1px 1F3A5F`. A fact in none of these forms stays as typed.
import { colourOf, factMeant, holdsBox, wordsAt } from "@agentic-office/service/ao/deck";
import { presetNamed } from "@agentic-office/service/core/pieces";
import { clausesOf } from "./line-facts.ts";

/** One fact in the folder's words; `alone`: what a colour that stands by itself sets on the piece. */
function factOf(typed: string, alone: "words" | "fill"): string {
  const colour = colourOf(typed);
  return colour === null ? (factMeant(typed) ?? typed) : `${alone} ${colour}`;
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
