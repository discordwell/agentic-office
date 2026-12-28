// The words a deck result prints for a box, a fit, a flag and a departure. Positions are inches to two decimals;
// an approximate fit never says overflows; every flag starts ⚑ and says its number. The plain view prints a
// flag's words up to its first comma.
import type { Box } from "@agentic-office/types";
import type { FitFact } from "../deck/fit.ts";
import { LEAST_PT } from "../deck/past-place.ts";
import type { DeckDeparture, PlaceClass } from "../deck/model-values.ts";
import type { LookFlag } from "../deck/look-flags.ts";
import type { DeckFlag, PieceView } from "../deck/projection.ts";
import { plural } from "../view/lines.ts";

export { DATA_NOTICE, plural } from "../view/lines.ts";

export const inch = (e: number): string => (e / 914_400).toFixed(2);

/** "slide 5", "slides 3 and 5", "slides 2, 4 and 6". */
export function slidesWords(numbers: readonly number[]): string {
  if (numbers.length === 1) return `slide ${numbers[0] ?? ""}`;
  return `slides ${numbers.slice(0, -1).join(", ")} and ${numbers.at(-1) ?? ""}`;
}

export const boxText = (b: Box): string =>
  `x ${inch(b.x)} y ${inch(b.y)} w ${inch(b.w)} h ${inch(b.h)}`;

/** A body's paragraphs that show something, the sub-points among them, and its level-1 bullets. */
export function bulletSummary(p: PieceView): string | null {
  const unit = p.units.length === 1 ? p.units[0] : undefined;
  if (unit === undefined || unit.bullets === null || unit.anchor !== null) return null;
  return unitSummary(unit);
}

export function unitSummary(u: PieceView["units"][number]): string {
  const bullets = u.bullets ?? 0;
  const shown = u.paragraphs.filter((x) => x.text !== "").length;
  const subs = Math.max(0, shown - bullets);
  return `${plural(bullets, "bullet")}${subs === 0 ? "" : `, ${plural(subs, "sub-point")}`}`;
}

/** The fit as a piece line prints it: fits, its free space for bullets, approximate, or ⚑ overflows. */
export function fitText(f: FitFact, bullets: boolean): string {
  const over = f.needs === null ? null : f.needs - f.has;
  if (f.status === "not_computed") return `fit not computed: ${f.why ?? "unknown"}`;
  if (f.status === "overflows" && f.needs !== null && over !== null)
    return `⚑ overflows by ${inch(over)} in (needs ${inch(f.needs)} in)`;
  if (f.status === "may_overflow")
    return f.metrics === "approximate"
      ? "⚑ may overflow, approximate"
      : `⚑ may overflow${over !== null && over > 0 ? ` by ${inch(over)} in` : ", near the edge"}`;
  if (f.metrics === "approximate") return "fits, approximate";
  return bullets && f.needs !== null ? `fits, ${inch(f.has - f.needs)} in free` : "fits";
}

function lookWords(prop: string, value: string): string {
  if (prop === "face") return value.includes("font") ? value : `font ${value}`;
  if (prop === "sizePt") return `${value} pt`;
  if (prop === "color") return `colour ${value}`;
  if (prop === "bullet") return `bullet ${value}`;
  return value;
}

/** Where a box sits against its place: the largest move, or the largest change of size. */
function placeWords(d: Extract<DeckDeparture, { kind: "place_differs" }>, source: string): string {
  const { box, place } = d;
  const moves: readonly (readonly [number, string, string])[] = [
    [box.y - place.y, "below", "above"],
    [box.x - place.x, "right of", "left of"],
  ];
  const [by, more, less] = [...moves].sort((a, b) => Math.abs(b[0]) - Math.abs(a[0]))[0] ?? [
    0,
    "",
    "",
  ];
  if (Math.abs(by) > 45_720) {
    const at = more === "below" ? `y ${inch(place.y)}` : `x ${inch(place.x)}`;
    return `⚑ ${inch(Math.abs(by))} in ${by > 0 ? more : less} its place (${at}, ${source})`;
  }
  const dw = box.w - place.w;
  const dh = box.h - place.h;
  const wide = Math.abs(dw) >= Math.abs(dh);
  const n = wide ? dw : dh;
  const word = wide ? (n > 0 ? "wider" : "narrower") : n > 0 ? "taller" : "shorter";
  const at = wide ? `w ${inch(place.w)}` : `h ${inch(place.h)}`;
  return `⚑ ${inch(Math.abs(n))} in ${word} than its place (${at}, ${source})`;
}

const same = (a: Box, b: Box): boolean => a.x === b.x && a.y === b.y && a.w === b.w && a.h === b.h;

export function departureText(d: DeckDeparture, places: readonly PlaceClass[]): string {
  switch (d.kind) {
    case "look_differs": {
      const mine = d.diffs.map((x) => lookWords(x.prop, x.value)).join(" ");
      const theirs = d.diffs.map((x) => lookWords(x.prop, x.classValue)).join(" ");
      return `⚑ ${mine}; class ${d.klass} is ${theirs}`;
    }
    case "place_differs":
      return placeWords(
        d,
        places.some((p) => same(p.box, d.place)) ? "a habit of the deck" : "declared by the layout",
      );
    case "off_theme_color":
      return `⚑ colour ${d.rgb}, not a theme colour; nearest ${d.nearest}`;
    case "font_not_in_theme":
      return `⚑ font ${d.face}, not a theme font`;
    case "shrunk":
      return `⚑ shrunk to ${d.scalePct}% to fit; its class is drawn at ${d.classPct}%`;
    case "title_in_text_box":
      return `⚑ a title typed in a text box; the layout's title {${d.emptyTitle}} is empty`;
  }
}

/** The short name of another piece, as an overlap names it: "chart", "picture \"Map\"", "content". */
export function shortLabel(p: PieceView): string {
  return p.label.split(", ")[0] ?? p.label;
}

const SIDE = {
  left: "left of it",
  right: "right of it",
  top: "above it",
  bottom: "below it",
} as const;

/** Every look flag's kind, a Record so the type checker holds it to LookFlag's list. */
const LOOKS: Readonly<Record<LookFlag["flag"], true>> = {
  title_break: true,
  title_wraps: true,
  half_empty: true,
  small_type: true,
  picture_aside: true,
  wide_column: true,
  sparse_box: true,
  same_notes: true,
  bare_axis: true,
  axis_above_zero: true,
  dense_pieces: true,
  off_layout: true,
};
const isLook = (f: DeckFlag): f is LookFlag => f.flag in LOOKS;

export function flagText(
  f: DeckFlag,
  others: ReadonlyMap<string, PieceView>,
  places: readonly PlaceClass[],
): string {
  if (isLook(f)) return lookText(f);
  switch (f.flag) {
    case "departs":
      return departureText(f.departure, places);
    case "overflows":
      return `⚑ overflows by ${inch(f.by)} in (needs ${inch(f.needs)} in)${overflowWays(f)}`;
    case "may_overflow":
      return f.why === "approximate"
        ? "⚑ may overflow, approximate"
        : `⚑ may overflow${f.by === null ? ", near the edge" : ` by ${inch(f.by)} in`}`;
    case "overlaps": {
      const other = others.get(f.other);
      const name = other === undefined ? "a piece" : shortLabel(other);
      const covers = f.covers ? ", covering its text" : "";
      const inside = f.inside === undefined ? "" : `, ${inch(f.inside.by)} in inside its ${f.inside.side} edge`;
      return `⚑ in front of ${name} {${f.other}}, overlapping it by ${inch(f.w)} × ${inch(f.h)} in${covers}${inside}`;
    }
    case "off_slide":
      return f.wholly
        ? `⚑ wholly off the slide, ${SIDE[f.side]}; a viewer never sees it`
        : `⚑ ${inch(f.by)} in past the slide's ${f.side} edge`;
    case "empty_placeholder":
      return "⚑ empty placeholder: a viewer sees nothing here";
    case "stretched":
      return `⚑ stretched ${f.by.toFixed(2)} times ${f.wide ? "wide" : "tall"} against its image`;
    case "shrunk_small":
      return `⚑ shrunk to ${f.pct}%, so its smallest words are drawn at ${f.pt} pt: deck.style match draws it at full size`;
    case "past_place":
      return pastPlaceText(f);
  }
}

/**
 * Where a piece's text size goes in the folder: its line, by the words it starts with up to its box (`{a} content ·`),
 * the text size that line already holds, null for none, and whether the line ends with the piece's words after `: `.
 */
export interface SizeLine {
  readonly head: string;
  readonly size: string | null;
  readonly words: boolean;
}

/** A table's column widths in inches as its line shows them. */
export const widthsFact = (inches: readonly number[]): string =>
  `widths ${inches.map((w) => w.toFixed(2)).join(", ")} in`;

/** "its last paragraph", "its last 3 rows": the last of a box's units, `n` of them. */
const lastOf = (n: number, one: string): string => `its last ${n === 1 ? one : `${n} ${one}s`}`;

/** The size a flag names, "18", of words of several sizes "16–21"; null for none. */
const sizeWords = (f: { readonly pt?: number | null | undefined; readonly upTo?: number | undefined }): string | null =>
  f.pt == null ? null : f.upTo === undefined ? `${f.pt}` : `${f.pt}–${f.upTo}`;

/** The way a text size, `18` or `16–21`, takes: as the tools name it, or in the folder what to write on the piece's line. */
function sizeWay(size: string | null, line: SizeLine | null): string | null {
  if (size === null) return null;
  if (line === null) return `\`text ${size} pt\``;
  // Its words have that size: what is larger is an empty cell, which the line does not show.
  if (line.size === `text ${size} pt`) return null;
  return line.size !== null
    ? `write \`text ${size} pt\` for \`${line.size}\` on the \`${line.head}\` line`
    : line.words
      ? `add \`· text ${size} pt\` to the \`${line.head}\` line, before the \`: \` of its words`
      : `add \`· text ${size} pt\` to the end of the \`${line.head}\` line`;
}

/**
 * The way other widths for a table's columns take, with the text size `size` where they alone do not keep it inside. The
 * widths the line holds are not quoted: an edit of those words would then find them on this line too.
 */
function widthsWay(widths: readonly number[], size: string | null, line: SizeLine | null): string {
  const to = `\`${widthsFact(widths)}\``;
  if (line === null) return size === null ? to : `${to} with \`text ${size} pt\``;
  const set = `set its columns to ${to} on the \`${line.head}\` line`;
  if (size === null) return set;
  return `${set} and ${line.size === null ? `add \`· text ${size} pt\` to its end` : `its text to \`text ${size} pt\``}`;
}

/**
 * What keeps a box inside, as the tools say it (the ways, then the verb, agreeing with the nearer way) or, given the
 * piece's `line`, as the folder says it: what to write on that line, or what to move.
 */
function keeps(
  way: string | null,
  last: { readonly n: number; readonly one: string } | null,
  none: string,
  what: string,
  line: SizeLine | null,
): string {
  if (line !== null) {
    const ways = [
      ...(way === null ? [] : [way]),
      ...(last === null ? [] : [`move ${lastOf(last.n, last.one)} to another slide`]),
    ];
    return `${ways.length === 0 ? none : ways.join(", or ")}${ways.length > 1 ? "," : ""} to keep ${what} inside`;
  }
  const ways = [
    ...(way === null ? [] : [way]),
    ...(last === null ? [] : [`${lastOf(last.n, last.one)} on another slide`]),
  ];
  const many = last !== null ? last.n > 1 : way === null;
  return `${ways.length === 0 ? none : ways.join(", or ")}${ways.length > 1 ? "," : ""} ${many ? "keep" : "keeps"} ${what} inside`;
}

/**
 * A table past its place, and what keeps it inside: other widths for its columns alone; or a text size, with other
 * widths or without, its last rows on another slide, or both; half its rows where none of them does. `line`: the table's line, where the folder says what to write.
 */
export function pastPlaceText(
  f: Extract<DeckFlag, { flag: "past_place" }>,
  line: SizeLine | null = null,
): string {
  const rows = f.rows === null ? null : { n: f.rows, one: "row" };
  const half = line === null ? "half its rows on another slide" : "move half its rows to another slide";
  const size = sizeWords(f);
  const way = f.widths === undefined ? sizeWay(size, line) : widthsWay(f.widths, size, line);
  const same = f.widths !== undefined && size === null ? " at the text size it has" : "";
  const place = f.onto !== undefined ? `the top of the ${f.onto}` : f.slide ? "the slide's foot" : "the foot of its place";
  return `⚑ the table's foot runs ${inch(f.by)} in past ${place}, at y ${inch(f.foot)} in: ${keeps(way, rows, half, "it", line)}${same}`;
}

/**
 * What keeps an overflowing body's words inside, after its overflow: its empty last lines deleted, where they alone push
 * its words out; else a text size, its last paragraphs on another slide, or a larger box where neither does; nothing where not measured. `line`: the body's line, where the folder says what
 * to write.
 */
export function overflowWays(
  f: Extract<DeckFlag, { flag: "overflows" }>,
  line: SizeLine | null = null,
): string {
  if (f.blank !== undefined)
    return `: delete ${f.blank === 1 ? "its empty last line" : `its ${f.blank} empty last lines`} to keep its words inside`;
  if (f.pt === undefined && f.paras === undefined) return "";
  const paras = f.paras == null ? null : { n: f.paras, one: "paragraph" };
  const none = f.pt === null ? `no text size down to ${LEAST_PT} pt fits; ` : "";
  const room = line === null ? "a larger box, or part of them on another slide," : "give it a larger box, or move part of its words to another slide,";
  return `: ${none}${keeps(sizeWay(sizeWords(f), line), paras, room, "its words", line)}`;
}

/** A value axis that starts above zero, as a sentence of its own: how each reader mends it comes after. */
export const aboveZero = (starts: string | null): string =>
  `⚑ the chart's scale starts ${starts === null ? "above zero, as its bars are close in value" : `at ${starts}, not at zero`}, so its bars look further apart than their numbers are`;

/** A look flag's words. */
function lookText(f: LookFlag): string {
  switch (f.flag) {
    case "title_break":
      return titleBreakText(f);
    case "title_wraps":
      return titleWrapsText(f, (t) => `a line break where ↵ stands in "${t}"`);
    case "half_empty":
      return `⚑ content ends ${inch(f.ends)} in down: the lower ${f.empty}% of the slide is empty`;
    case "small_type":
      return `⚑ text ${f.pt} pt with room to grow${f.below >= 914_400 ? ` (${inch(f.below)} in free under the content)` : ""}: compose the pieces into the whole content area for larger type`;
    case "picture_aside":
      return `⚑ ${inch(f.empty)} in of the content area empty on its ${f.side}; centred, it sits at x ${inch(f.centred)}`;
    case "wide_column":
      return `⚑ column ${f.column}${f.header === "" ? "" : ` ("${f.header}")`} is ${inch(f.w)} in wide for text ${inch(f.text)} in wide, the others about ${inch(f.others)} in: "fit":"content" or "widths" evens them`;
    case "sparse_box":
      return sparseText(f);
    case "same_notes":
      return `⚑ word for word the notes of slide ${f.slide}: write what the speaker says on this slide`;
    case "dense_pieces":
      return `⚑ its pieces' words are ${f.pt} pt, under the ${f.floor} pt a card's words take where there is room: ${roomFor(f)}`;
    case "bare_axis":
      return `⚑ the chart's scale shows bare numbers such as ${f.shows}: deck.chart's numberFormat on it gives them separators and a currency sign`;
    case "axis_above_zero":
      return `${aboveZero(f.starts)}: deck.chart's valueAxis {"min":0,"max":null} starts it at zero`;
    case "off_layout":
      return offLayoutText(f);
  }
}

/** What gives a packed block's words their size: so many words fewer, or none where their cards have the room. */
function roomFor(f: Extract<DeckFlag, { flag: "dense_pieces" }>): string {
  if (f.cut === undefined) return "split the slide in two, or drop a row of pieces";
  if (f.cut === 0) return `their cards have room for ${f.floor} pt`;
  return `cut about ${f.cut} word${f.cut === 1 ? "" : "s"} for ${f.floor} pt, or split the slide in two`;
}

function sparseText(f: Extract<DeckFlag, { flag: "sparse_box" }>): string {
  const more =
    f.others === 0 ? "" : `, and ${f.others} more box${f.others === 1 ? "" : "es"} on this slide`;
  return `⚑ its words fill ${f.fills}% of the box${more}: more support in each, fewer and larger pieces, or a figure or chart in its place`;
}

function titleBreakText(f: Extract<DeckFlag, { flag: "title_break" }>): string {
  const fix =
    f.wider === null
      ? "a no-break space in it keeps it together"
      : `${inch(f.wider)} in wider keeps it together, or a no-break space in it`;
  return `⚑ title breaks "${f.words}" across lines: ${fix}`;
}

/** A title's ⚑ for a part between its line breaks that wraps; `quoted` writes the title with its ↵ as the reader reads it. */
export function titleWrapsText(
  f: Extract<DeckFlag, { flag: "title_wraps" }>,
  quoted: (title: string) => string,
): string {
  const ways = [
    ...(f.balanced === null ? [] : [`${quoted(f.balanced)} sets it on two`]),
    ...(f.wider === null ? [] : [`a box ${inch(f.wider)} in wider keeps each part on its line`]),
    "no line break lets it wrap as it fits",
  ];
  return `⚑ title's line break leaves "${f.words}" wrapping, so it is drawn on ${f.lines} lines: ${ways.join(", or ")}`;
}

function offLayoutText(f: Extract<DeckFlag, { flag: "off_layout" }>): string {
  const ways = [
    ...(Math.abs(f.dy) >= OFF
      ? [`${inch(Math.abs(f.dy))} in ${f.dy > 0 ? "lower" : "higher"}`]
      : []),
    ...(Math.abs(f.dx) >= OFF ? [`${inch(Math.abs(f.dx))} in ${f.dx > 0 ? "right" : "left"}`] : []),
  ];
  const on = f.slides.length === 1 ? `slide ${f.slides[0]}` : `slides ${listed(f.slides)}`;
  return `⚑ ${ways.join(" and ")} than on ${on} of its layout, which ${f.slides.length === 1 ? "sits" : "sit"} at x ${inch(f.at.x)} y ${inch(f.at.y)} in`;
}

/** 0.05 in: a smaller move is not named. */
const OFF = 45_720;
const listed = (ns: readonly number[]): string =>
  ns.length <= 1 ? ns.join("") : `${ns.slice(0, -1).join(", ")} and ${ns.at(-1)}`;

/** The plain view's words for a flag: up to its first comma. */
export const plainFlag = (text: string): string => text.split(",")[0] ?? text;
