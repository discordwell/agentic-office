// A border in format.md's words: `border` for a line on every side of each cell, `top border` and `bottom border` for
// one on that side alone, with a weight where it is not thin and a colour where it is not black, `top border medium
// 1F4E78`. A border the words do not say, a left side's or sides of two kinds, reads `border`, which a save gives cells
// by copying it from one that has it.
import { COLOUR_NAMES, colourNamed } from "@agentic-office/contracts/marks";
import {
  BORDER_SIDES,
  BORDER_WEIGHTS,
  type BorderLines,
  type BorderSide,
  type BorderWeight,
} from "@agentic-office/types";
import type { BorderFacts } from "../../core/sml/index.ts";

type Line = NonNullable<BorderLines[BorderSide]>;

const isWeight = (s: string): s is BorderWeight => (BORDER_WEIGHTS as readonly string[]).includes(s);
const HEX = /^[0-9A-F]{6}$/u;

const suffix = (weight: string, color: string | null): string =>
  `${weight === "thin" ? "" : ` ${weight}`}${color === null || color === "000000" ? "" : ` ${color}`}`;

/** The words for a cell's border by its sides; `any`: whether it has one at all, on a side or across the cell. */
export function borderWords(sides: BorderFacts, any: boolean): string[] {
  if (!any) return [];
  const said = BORDER_SIDES.map((s) => {
    const l = sides[s];
    return l === null ? null : isWeight(l.style) ? suffix(l.style, l.color) : undefined;
  });
  const [left, right, top, bottom] = said;
  if (said.includes(undefined)) return ["border"];
  if (left !== null && said.every((x) => x === left)) return [`border${left ?? ""}`];
  if (left !== null || right !== null) return ["border"];
  const lines = [...(top === null ? [] : [`top border${top ?? ""}`]), ...(bottom === null ? [] : [`bottom border${bottom ?? ""}`])];
  return lines.length === 0 ? ["border"] : lines;
}

/** Whether a word is of a border: `border`, `top border`, `bottom border`, with a weight, a colour or neither. */
export const isBorder = (word: string): boolean => /^(?:(?:top|bottom) )?border(?: |$)/u.test(word);

const WHOLE = new RegExp(`^(?:(?:top|bottom) )?border(?: (?:${BORDER_WEIGHTS.join("|")}))?(?: [0-9A-F]{6})?$`, "u");
/** Whether a word says a border format.md writes, and nothing beside it. */
export const isWholeBorder = (word: string): boolean => WHOLE.test(word);

/** The kind of a border's word: the sides it draws; null for another word. */
export const borderKind = (word: string): string | null =>
  /^(?:(?:top|bottom) )?border(?= |$)/u.exec(word)?.[0] ?? null;

/** A line's width in points or a browser's pixels, `1 pt`, `2px`, as the weight Excel draws near it. */
const WIDTH = /(?<=^| )(\d+(?:\.\d+)?) ?(pt|px)(?= |$)/gu;
const weightOf = (width: number, unit: string): string => {
  const points = unit === "px" ? width * 0.75 : width;
  return points <= 1 ? "thin" : points <= 2 ? "medium" : "thick";
};
const NAMED = new RegExp(`(?<=^| )(?:${COLOUR_NAMES})(?= |$)`, "gu");
/** Words a border is typed with that say no more than it does. */
const FILLER: ReadonlySet<string> = new Set(["and", "in", "color", "all", "around", "round", "line", "lines", "solid", "single"]);

/**
 * A word that names a border as format.md writes it, whatever the order it was typed in: `thick top border` is `top
 * border thick`, `top and bottom border` two words, `border 2 pt red` is `border medium FF0000`. Any other word, or a border with a part no line takes, as it is.
 */
export function borderTyped(word: string): string[] {
  const said = word
    .toLowerCase()
    .replace(WIDTH, (_, n: string, unit: string) => weightOf(Number(n), unit))
    .replace(NAMED, (name) => colourNamed(name) ?? name);
  const parts = said.split(/[\s-]+/u).map((p) => (p === "borders" ? "border" : p));
  if (!parts.includes("border")) return [word];
  const sides = parts.filter((p) => p === "top" || p === "bottom");
  const weights = parts.filter(isWeight);
  const colors = parts.map((p) => p.toUpperCase()).filter((p) => HEX.test(p));
  const known = sides.length + weights.length + colors.length + 1;
  const filler = parts.filter((p) => FILLER.has(p)).length;
  if (known + filler !== parts.length || weights.length > 1 || colors.length > 1) return [word];
  const tail = suffix(weights[0] ?? "thin", colors[0] ?? null);
  return sides.length === 0 ? [`border${tail}`] : [...new Set(sides)].map((s) => `${s} border${tail}`);
}

export const BORDER_FORM =
  "a border is `border`, `top border` or `bottom border`, with a weight, thin, medium, thick or double, and a colour, as `top border medium RRGGBB`";

const SIDES: { readonly [kind: string]: readonly BorderSide[] } = {
  border: BORDER_SIDES,
  "top border": ["top"],
  "bottom border": ["bottom"],
};

/** The line a border's word asks for, on each side it names; null for a word with a part no line takes. */
function lineOf(word: string): { readonly sides: readonly BorderSide[]; readonly line: Line } | null {
  const kind = borderKind(word);
  if (kind === null || !isWholeBorder(word)) return null;
  const parts = word.slice(kind.length).trim().split(" ");
  const color = parts.find((p) => HEX.test(p)) ?? null;
  return { sides: SIDES[kind] ?? [], line: { weight: parts.find(isWeight) ?? "thin", color } };
}

/**
 * The border a look line's words come to: the lines the words `off` drew taken off, and those of the words `on` drawn,
 * `border` first, so that a side's own word stands on it. A string says why a word draws none; null: it asks for none.
 */
export function bordersOf(on: readonly string[], off: readonly string[]): false | BorderLines | string | null {
  const lines: { [S in BorderSide]?: Line | null } = {};
  const whole = on.some((w) => borderKind(w) === "border");
  for (const w of whole ? [] : off) for (const s of SIDES[borderKind(w) ?? ""] ?? []) lines[s] = null;
  for (const w of on.toSorted((a, b) => Number(borderKind(b) === "border") - Number(borderKind(a) === "border"))) {
    const read = lineOf(w);
    if (read === null) return `"${w}" is no border a save draws: ${BORDER_FORM}`;
    for (const s of read.sides) lines[s] = read.line;
  }
  const set = Object.values(lines);
  if (set.length === 0) return null;
  return set.length === BORDER_SIDES.length && set.every((l) => l === null) ? false : lines;
}
