// A slide as its folder file: the head line and the slide's own ⚑ lines under it, each piece as a line with its anchor,
// label, box in inches and fit, then indented under it its paragraphs, table rows, chart lines, alt text and ⚑ flags,
// then the speaker notes.
// Members of a group are indented under the group. parse.ts reads the same forms back.
import type {
  ChartView,
  DeckFlag,
  DeckProjection,
  ParagraphView,
  PieceView,
  PlaceClass,
  SlideView,
} from "@agentic-office/contracts";
import {
  aboveZero,
  boxText,
  flagText,
  overflowWays,
  pastPlaceText,
  titleWrapsText,
  type SizeLine,
} from "@agentic-office/contracts/deck-view";
import { cropWords } from "../../core/pml/crop.ts";
import type { ChartLook } from "./chart-look.ts";
import { rowsFile, type ChartTable } from "./chart-rows.ts";
import { departureWords } from "./flag-words.ts";
import { EMPTY_POINT } from "./chart-number.ts";
import { AXIS_KEY, FORMAT_KEY, SIZES_KEY } from "./parse-line.ts";

/** A piece as its folder file shows it: the projection's view and what ao's read of the file adds to it (departs.ts). */
export interface FolderPiece extends PieceView {
  /** The alt text's title (p:cNvPr title): a screen reader may speak it, and a translated deck kept one in the old language, unseen. */
  readonly altTitle?: string;
  /** A chart's text sizes and series colours. */
  readonly chartLook?: ChartLook;
  /** Every point of a chart with more than its lines show, for a file of their own (chart-rows.ts). */
  readonly chartTable?: ChartTable;
  /** The ⚑ lines of words a box a save made or narrowed leaves alone on a line (lone-words.ts). */
  readonly loneWords?: readonly string[];
  /** What an overflow's ⚑ line asks for in place of a text size: a figure alone (one-figure.ts). */
  readonly instead?: string;
  /** The ⚑ line of words drawn in nearly the colour behind them, which a viewer cannot read (behind.ts). */
  readonly unseen?: string;
  /**
   * The words of its departures' ⚑ lines, its paragraphs' among them, that deleting puts back: those a save made on
   * it (departs.ts). Any other departure is shown with no offer, and its line deleted asks for nothing.
   */
  readonly backs?: ReadonlySet<string>;
  readonly children: readonly FolderPiece[];
}

/**
 * A slide as its folder file shows it, with its own ⚑ lines (titleless.ts): a title it lacks; and the deck's place
 * habits, which a placeholder's place ⚑ names as the deck's where its place is one.
 */
export interface FolderSlide extends SlideView {
  readonly pieces: readonly FolderPiece[];
  readonly slideFlags?: readonly string[];
  readonly places?: readonly PlaceClass[];
  /** It draws none of the pieces its master has. */
  readonly hidesMaster?: boolean;
  /** Its own background, or its layout's where that is not the master's, in the words of its first line. */
  readonly background?: string | null;
}

/** The projection as the folder lays it out. */
export interface FolderDeck extends DeckProjection {
  readonly slides: readonly FolderSlide[];
  /** The layouts whose slides draw none of the pieces their master has, by name. */
  readonly hiding?: readonly string[];
  /** Each layout's places for a list whose words take no bullet there, by its name. */
  readonly plain?: Readonly<Record<string, readonly string[]>>;
  /** The colours one slide alone draws and nothing else in the deck goes with, each with the slide's number. */
  readonly alone?: readonly { readonly rgb: string; readonly slide: number }[];
}

/** What a slide's first line and theme.md's line of a layout say where the master's pieces are hidden. */
export const HIDES_MASTER = "hides the master's pieces";

export const inch = (e: number): string => (e / 914_400).toFixed(2);
const pad = (depth: number): string => "  ".repeat(depth);

/**
 * A text on one line in the notation a save sends: a line break is ↵, a tab ⇥ and a no-break space ⍽, as the engine
 * takes them, and a backslash before an n is doubled so it reads back (an older line's `\n` is a line break too).
 */
export const oneLine = (s: string): string =>
  s
    .replace(/\\n/gu, "\\\\n")
    .replace(/\r?\n|\v/gu, "↵")
    .replace(/\t/gu, "⇥")
    .replace(/ /gu, "⍽");

/** A table cell's words, with `|` written `\|` so a row's cells split back. */
export const cellText = (s: string): string => oneLine(s).replace(/\|/gu, "\\|");

/**
 * The words a piece prints on its own line: one unit of one paragraph its anchor stands for, or none in an empty text
 * placeholder, whose line ends `: ` for its words.
 */
export function ownWords(p: PieceView): string | null {
  const u = p.units.length === 1 ? p.units[0] : undefined;
  const only = u?.paragraphs.length === 1 ? u.paragraphs[0] : undefined;
  if (u?.anchor === null && only?.anchor === null) return only.text;
  const emptyText = p.placeholder !== null && p.file.element === "sp" && p.units.length === 0;
  return emptyText && p.table === null && p.chart === null && p.children.length === 0 ? "" : null;
}

/**
 * Pieces whose alt text a reader of the slide needs: pictures, tables, charts and groups. A group in a group is told
 * with the one round it, so it shows only an alt text it has.
 */
const wantsAlt = (p: PieceView, depth: number): boolean =>
  ["pic", "graphicFrame"].includes(p.file.element) ||
  (p.file.element === "grpSp" && depth === 0) ||
  p.alt !== null;

/** What a departure's ⚑ line ends with where deleting it puts its piece back. */
export const PUT_BACK = "(delete this line to put it back)";
const NO_BACKS: ReadonlySet<string> = new Set();

/**
 * A flag in the folder's words: the typed tools' own text, but where it names a tool, what the folder does instead; a
 * departure in `backs` offers to be put back. `places`: the deck's place habits.
 */
export function flagLine(
  f: DeckFlag,
  pieces: ReadonlyMap<string, PieceView>,
  backs: ReadonlySet<string> = NO_BACKS,
  places: readonly PlaceClass[] = [],
  line: SizeLine | null = null,
): string {
  if (f.flag === "shrunk_small")
    return `⚑ shrunk to ${f.pct}%, so its smallest words are drawn at ${f.pt} pt: delete this line to draw it at full size`;
  if (f.flag === "stretched") {
    const crop = f.crop === undefined ? null : cropWords(f.crop);
    const whole = f.fits === undefined ? "" : `, or \`${f.wide ? "w" : "h"} ${inch(f.fits)}\` to keep all of it`;
    return `${flagText(f, pieces, [])}${crop === null ? "" : `: write \`${crop}\` on its line to cut off what is too much${whole}`}`;
  }
  if (f.flag === "bare_axis")
    return `⚑ the chart's scale shows bare numbers such as ${f.shows}: write the values with separators and their sign`;
  if (f.flag === "axis_above_zero")
    return `${aboveZero(f.starts)}: write \`${AXIS_KEY}: 0 to auto\` under it to start it at zero`;
  if (f.flag === "wide_column")
    return `⚑ column ${f.column}${f.header === "" ? "" : ` ("${cellText(f.header)}")`} is ${inch(f.w)} in wide for text ${inch(f.text)} in wide, the others about ${inch(f.others)} in`;
  if (f.flag === "departs") {
    const words = departureWords(f.departure, places);
    return backs.has(words) ? `${words} ${PUT_BACK}` : words;
  }
  if (f.flag === "past_place") return pastPlaceText(f, line);
  if (f.flag === "title_wraps")
    return titleWrapsText({ ...f, words: oneLine(f.words) }, (t) => `"${oneLine(t)}" (↵ a line break)`);
  if (f.flag === "title_break") {
    const wider = f.wider === null ? "" : `, or a box ${inch(f.wider)} in wider,`;
    return `⚑ title breaks "${oneLine(f.words)}" across lines: ⍽ (a no-break space) for the space inside it${wider} keeps it together`;
  }
  return flagText(f, pieces, []);
}

/** Words that fit, and the empty lines after them that run past the box, which draw nothing. */
const blankWords = (b: NonNullable<NonNullable<PieceView["fit"]>["blankEnd"]>): string =>
  `fits, ${b.lines === 1 ? "its empty last line runs" : `its ${b.lines} empty last lines run`} ${inch(b.past)} in past its box`;

/** The fit a piece line ends with, when the text fits; an overflow or a doubt is a ⚑ line. */
function fitWords(p: PieceView): string | null {
  const f = p.fit;
  if (f === null || (f.status !== "fits" && f.status !== "not_computed")) return null;
  if (f.status === "not_computed") return null;
  if (f.blankEnd !== undefined) return blankWords(f.blankEnd);
  const paras = p.units.flatMap((u) => u.paragraphs).length;
  return paras > 1 && f.needs !== null ? `fits, ${inch(f.has - f.needs)} in free` : "fits";
}

/** The piece's line as a flag names it, up to its box (`{a} content ·`), with the text size it states, if one. */
const sizeLine = (p: PieceView): SizeLine => ({
  head: `{${p.anchor}} ${labelOf(p)} ·`,
  size: p.facts.find((f) => /^text [\d.–]+ pt$/u.test(f)) ?? null,
  words: ownWords(p) !== null,
});

/** A fit that is not plain "fits", as a ⚑ line. */
function fitFlag(p: FolderPiece): string | null {
  const f = p.fit;
  if (f === null) return null;
  const over = f.needs === null ? null : f.needs - f.has;
  if (f.status === "overflows" && f.needs !== null && over !== null) {
    const flag = p.flags.find((x) => x.flag === "overflows");
    const ways = p.instead ?? (flag?.flag === "overflows" ? overflowWays(flag, sizeLine(p)) : "");
    return `⚑ overflows by ${inch(over)} in (needs ${inch(f.needs)} in)${ways}`;
  }
  if (f.status === "may_overflow")
    return f.metrics === "approximate"
      ? "⚑ may overflow: measured with a font of other widths"
      : `⚑ may overflow${over !== null && over > 0 ? ` by ${inch(over)} in` : ", near the edge"}`;
  return null;
}

/** The label a piece line shows: its placeholder's name, then its own label where that says more. */
export function labelOf(p: PieceView): string {
  const head = p.placeholder ?? p.label;
  return p.placeholder !== null && p.label !== p.placeholder ? `${head} · ${p.label}` : head;
}

function pieceHead(p: PieceView): string {
  const parts = [`{${p.anchor}} ${labelOf(p)}`];
  if (p.box !== null) parts.push(boxText(p.box));
  const fit = fitWords(p);
  if (fit !== null) parts.push(fit);
  parts.push(...p.facts.map((f) => f.replace(/: /gu, ", ")));
  if (p.kept !== null) parts.push(`kept as is, ${p.kept.replace(/: /gu, ", ")}`);
  const words = ownWords(p);
  return words === null ? parts.join(" · ") : `${parts.join(" · ")}: ${oneLine(words)}`;
}

/** A paragraph with no bullet or a number in a class that draws one, or a • in one that draws none: its line shows it. */
export const bulletShown = (f: DeckFlag): boolean =>
  f.flag === "departs" &&
  f.departure.kind === "look_differs" &&
  f.departure.diffs.every(
    (d) =>
      d.prop === "bullet" &&
      (["no bullet", "numbered"].includes(d.value) || (d.value === '"•"' && d.classValue === "no bullet")),
  );

function paragraphLines(
  x: ParagraphView,
  depth: number,
  pieces: ReadonlyMap<string, PieceView>,
  backs: ReadonlySet<string> = NO_BACKS,
): string[] {
  const at = depth + x.level - 1;
  const bullet = x.bullet === null ? "" : `${x.bullet} `;
  const anchor = x.anchor === null ? "" : `{${x.anchor}} `;
  return [
    `${pad(at)}${anchor}${bullet}${oneLine(x.text)}`,
    ...x.flags.filter((f) => !bulletShown(f)).map((f) => `${pad(at + 1)}${flagLine(f, pieces, backs)}`),
  ];
}

const listed = (xs: readonly string[]): string => xs.map(oneLine).join(" · ");

const values = (xs: readonly string[]): string =>
  xs.map((v) => (v === "" ? EMPTY_POINT : oneLine(v))).join(" · ");

/** A chart's words and values, each on a line the save can read back, and its look's lines where ao read it; `file`: a long chart's points. */
export function chartLines(c: ChartView, depth: number, look: ChartLook | null = null, file: string | null = null): string[] {
  const inner = pad(depth);
  const more = (n: number, shown: number, what: string, where = ""): string =>
    n > shown ? ` · and ${n - shown} more ${what}${where}` : "";
  const asks = (i: number): string => {
    const x = look?.colours[i] ?? null;
    return [...(look?.asks[i] ?? []), ...(x === null ? [] : [`colour ${x}`])].map((a) => ` · ${a}`).join("");
  };
  /** A second value axis, of a chart that has categories across, by its own name. */
  const axisName = (a: ChartView["axes"][number], i: number): string =>
    a.axis === "value" && c.axes.findIndex((b) => b.axis === "value") < i ? "second value" : a.axis;
  return [
    `${inner}title: ${oneLine(c.title ?? "")}`,
    ...c.axes.flatMap((a, i) =>
      a.title === null ? [] : [`${inner}${axisName(a, i)} axis title: ${oneLine(a.title)}`],
    ),
    `${inner}categories: ${listed(c.categories)}${more(c.categoryCount, c.categories.length, "categories", file === null ? "" : `: a row each in ${file}`)}`,
    ...c.series.flatMap((s, i) => [
      `${inner}series "${oneLine(s.name ?? "")}": ${values(s.values)}${more(s.count, s.values.length, "values")}${asks(i)}`,
      // A data label's words of its own, which a chart's word edits count among its texts.
      ...s.labels.map(
        (l) => `${inner}label "${oneLine(s.name ?? "")}" ${l.point}: ${oneLine(l.text)}`,
      ),
    ]),
    ...(c.moreSeries > 0 ? [`${inner}and ${c.moreSeries} more series${file === null ? ", not shown" : `: a column each in ${file}`}`] : []),
    ...(look === null || look.format === "" ? [] : [`${inner}${FORMAT_KEY}: ${look.format}`]),
    ...(look === null || look.axis === "" ? [] : [`${inner}${AXIS_KEY}: ${look.axis}`]),
    ...(look === null || look.second === "" ? [] : [`${inner}second ${AXIS_KEY}: ${look.second}`]),
    ...(look === null || look.gridlines === "" ? [] : [`${inner}gridlines: ${look.gridlines}`]),
    ...(look?.values === true ? [`${inner}data labels`] : []),
    ...(look === null || look.stack === "" ? [] : [`${inner}${look.stack}`]),
    ...(look === null || look.firstAt === "" ? [] : [`${inner}first at ${look.firstAt}`]),
    ...(look === null || look.labels === "" ? [] : [`${inner}labels: ${look.labels}`]),
    ...(c.legend === null ? [] : [`${inner}legend: ${c.legend}`]),
    ...(look === null || look.sizes === "" ? [] : [`${inner}${SIZES_KEY}: ${look.sizes}`]),
    ...(look === null || look.ink === "" ? [] : [`${inner}text colour: ${look.ink}`]),
    ...(c.readOnly === null ? [] : [`${inner}⚑ its points cannot be changed here: ${c.readOnly}`]),
    ...(c.data.from === "embedded" && c.data.differs.length > 0
      ? [`${inner}⚑ its points differ from its own workbook: ${c.data.differs.join("; ")}`]
      : []),
  ];
}

function rowLines(p: PieceView, depth: number): string[] {
  return (p.table ?? []).map(
    (row) => `${pad(depth)}| ${row.map((c) => `{${c.anchor}} ${cellText(c.text)} |`).join(" ")}`,
  );
}

/** A piece's line, then its words, rows, chart, alt, flags and members, each two spaces in. */
export function pieceLines(
  p: FolderPiece,
  depth: number,
  pieces: ReadonlyMap<string, PieceView>,
  places: readonly PlaceClass[] = [],
): string[] {
  const own = ownWords(p) !== null;
  const fit = fitFlag(p);
  const title = p.altTitle ?? null;
  return [
    `${pad(depth)}${pieceHead(p)}`,
    ...(fit === null ? [] : [`${pad(depth + 1)}${fit}`]),
    ...p.flags
      .filter((f) => p.fit === null || (f.flag !== "overflows" && f.flag !== "may_overflow"))
      .map((f) => `${pad(depth + 1)}${flagLine(f, pieces, p.backs, places, sizeLine(p))}`),
    ...(p.loneWords ?? []).map((l) => `${pad(depth + 1)}${l}`),
    ...(p.unseen === undefined ? [] : [`${pad(depth + 1)}${p.unseen}`]),
    ...(p.chart === null ? [] : chartLines(p.chart, depth + 1, p.chartLook ?? null, p.chartTable === undefined ? null : rowsFile(p.anchor))),
    ...(own
      ? []
      : p.units.flatMap((u) =>
          u.paragraphs.flatMap((x) => paragraphLines(x, depth + 1, pieces, p.backs)),
        )),
    ...rowLines(p, depth + 1),
    ...(wantsAlt(p, depth) ? [`${pad(depth + 1)}alt: ${oneLine(p.alt ?? "")}`] : []),
    ...(title === null ? [] : [`${pad(depth + 1)}alt title: ${oneLine(title)}`]),
    ...p.children.flatMap((c) => pieceLines(c, depth + 1, pieces, places)),
  ];
}

export function piecesByAnchor(
  ps: readonly PieceView[],
  out: Map<string, PieceView> = new Map(),
): Map<string, PieceView> {
  for (const p of ps) {
    out.set(p.anchor, p);
    piecesByAnchor(p.children, out);
  }
  return out;
}

export function slideHeadLine(s: FolderSlide): string {
  return [
    `# {${s.anchor}} slide ${s.number}`,
    `layout "${s.layout}"`,
    ...(s.section === null ? [] : [`section "${oneLine(s.section)}"`]),
    ...(s.hidden ? ["hidden"] : []),
    ...(s.background == null ? [] : [`background ${s.background}`]),
    ...(s.transition === null ? [] : [`transition ${s.transition}`]),
    ...(s.hidesMaster === true ? [HIDES_MASTER] : []),
  ].join(" · ");
}

/** The slide's file text. */
export function slideText(s: FolderSlide): string {
  const pieces = piecesByAnchor(s.pieces);
  return `${[
    slideHeadLine(s),
    ...(s.slideFlags ?? []).map((l) => `${pad(1)}${l}`),
    ...s.pieces.flatMap((p) => pieceLines(p, 0, pieces, s.places)),
    `notes {${s.notes.anchor}}:`,
    ...s.notes.paragraphs.flatMap((x) => paragraphLines(x, 1, pieces)),
  ].join("\n")}\n`;
}

/** How many ⚑ lines a slide's file prints: the count deck.md gives for the slide is of these lines themselves. */
export const flagCount = (s: FolderSlide): number => slideText(s).match(/^ *⚑/gmu)?.length ?? 0;

/** The file a slide is laid out in: its number, then its anchor, so a stale path after a renumber finds nothing. */
export const slidePath = (
  s: { readonly number: number; readonly anchor: string },
  of: number,
): string =>
  `slides/${String(s.number).padStart(Math.max(2, String(of).length), "0")}-${s.anchor}.md`;
