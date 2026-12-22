// A unit a save writes otherwise than the file does: "18 p" in a letter whose own figures read 15p and 30p, or "18p"
// where they read 15 p. The file's way is the one all its own figures with that unit have; a file that writes the unit
// both ways, or nowhere, has none, and nothing is said.
import type { Placed } from "./dates-said.ts";

/**
 * Units written beside a number, in letters no other word is written in; `in` and `s` read as words, and `pt` is in a
 * folder's own facts.
 */
const UNITS =
  "p|m|g|l|L|t|h|k|K|V|W|mm|cm|km|kg|mg|µg|ml|mL|cl|kJ|kW|kWh|MW|MWh|kB|KB|MB|GB|TB|Hz|kHz|MHz|GHz|mph|kph|rpm|ft|lb|lbs|oz|ha|hr|hrs|min|mins|sec|secs|bn|kcal|°C|°F";
const SPACES = "[ \\u00a0\\u202f⍽]";
const FIGURE = new RegExp(
  `(?<![\\p{L}\\p{N}.,])(?<n>\\d(?:[\\d.,]*\\d)?)(?<space>${SPACES}?)(?<unit>${UNITS})(?!\\.?[\\p{L}\\p{N}])`,
  "gu",
);

interface Figure {
  readonly said: string;
  readonly n: string;
  readonly unit: string;
  readonly apart: boolean;
}

/** The figures with a unit in a folder's text, its anchors and the looks and objects in brackets left out. */
function figuresIn(text: string): Figure[] {
  const words = text.replace(/\{[0-9a-z]{6}\}\+?|(?<!\\)\[[^\]\n]*\](?!\()|⟦[^⟧\n]*⟧|\*+/gu, "");
  return [...words.matchAll(FIGURE)].map((g) => {
    const { n = "", space = "", unit = "" } = g.groups ?? {};
    return { said: g[0], n, unit, apart: space !== "" };
  });
}

/** The files that hold the document's words; a guide, a styles or a theme file holds examples and sizes. */
const WORDS = /^(?:body|notes|header-footer|slides)\b/u;
/** A folder's files, by path. */
type Files = Iterable<readonly [path: string, text: string]>;
const inWords = (files: Files): Figure[] =>
  [...files].flatMap(([path, text]) => (WORDS.test(path) ? figuresIn(text) : []));

/** Figures named in the line; past this many the rest are counted. */
const NAMED = 4;

/**
 * The receipt's line of the units in the words a save wrote, `added` by place, that stand from their number, or close
 * up to it, otherwise than in every figure of the file; none for none. `had`: the folder before the save, `now` with
 * the save's edits, so a unit the save sets anew throughout is none.
 */
export function unitSpaceLine(added: readonly Placed[], had: Files, now: Files): string[] {
  const own = new Map<string, Figure | null>();
  for (const f of inWords(had)) {
    const known = own.get(f.unit);
    if (known === undefined) own.set(f.unit, f);
    else if (known !== null && known.apart !== f.apart) own.set(f.unit, null);
  }
  if (own.size === 0) return [];
  const still = new Set(inWords(now).map((f) => `${f.unit} ${f.apart}`));
  const found = new Map<string, string>();
  for (const { at, text } of added.filter((x) => WORDS.test(x.at)))
    for (const f of figuresIn(text)) {
      const way = own.get(f.unit);
      if (way === undefined || way === null || way.apart === f.apart || found.has(f.said)) continue;
      if (!still.has(`${f.unit} ${way.apart}`)) continue;
      const right = `${f.n}${way.apart ? "⍽" : ""}${f.unit}`;
      found.set(f.said, `"${f.said}" (${at}), where the file has "${way.said}": write "${right}"`);
    }
  if (found.size === 0) return [];
  const more = found.size > NAMED ? `; and ${found.size - NAMED} more` : "";
  return [
    `A unit this save wrote is not set as the file sets it: ${[...found.values()].slice(0, NAMED).join("; ")}${more}.`,
  ];
}
