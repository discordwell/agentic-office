// A slide as its folder file: the head line and the slide's own ⚑ lines under it, each piece as a line with its anchor,
// label, box in inches and fit, then indented under it its paragraphs, table rows, chart lines, alt text and ⚑ flags,
// then the speaker notes.
// Members of a group are indented under the group. parse.ts reads the same forms back.
import type {
  ChartView,
  DeckFlag,
  ParagraphView,
  PieceView,
  SlideView,
} from "@agentic-office/contracts";
import { aboveZero, boxText, flagText, pastPlaceText } from "@agentic-office/contracts/deck-view";
import type { ChartLook } from "./chart-look.ts";
import { AXIS_KEY, EMPTY_POINT, FORMAT_KEY, SIZES_KEY } from "./parse-line.ts";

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
 * The alt text's title (p:cNvPr title) where the piece has one, which ao's read of the file adds to the view
 * (departs.ts): a screen reader may speak it, and a translated deck kept one in the old language, unseen.
 */
const altTitleOf = (p: PieceView): string | null =>
  "altTitle" in p && typeof p.altTitle === "string" && p.altTitle !== "" ? p.altTitle : null;

/** Pieces whose alt text a reader of the slide needs: pictures, tables, charts and groups. */
export const wantsAlt = (p: PieceView): boolean =>
  ["pic", "graphicFrame", "grpSp"].includes(p.file.element) || p.alt !== null;

/** A flag in the folder's words: the typed tools' own text, but where it names a tool, what the folder does instead. */
export function flagLine(f: DeckFlag, pieces: ReadonlyMap<string, PieceView>): string {
  if (f.flag === "shrunk_small")
    return `⚑ shrunk to ${f.pct}%, so its smallest words are drawn at ${f.pt} pt: delete this line to draw it at full size`;
  if (f.flag === "bare_axis")
    return `⚑ its value axis shows bare numbers such as ${f.shows}: write the values with separators and their sign`;
  if (f.flag === "axis_above_zero")
    return `${aboveZero(f.starts)}: \`${AXIS_KEY}: 0 to auto\` under it starts it at zero`;
  if (f.flag === "wide_column")
    return `⚑ column ${f.column}${f.header === "" ? "" : ` ("${f.header}")`} is ${inch(f.w)} in wide for text ${inch(f.text)} in wide, the others about ${inch(f.others)} in`;
  if (f.flag === "departs") return `${flagText(f, pieces, [])} (delete this line to put it back)`;
  if (f.flag === "past_place") return pastPlaceText(f, " on its line");
  if (f.flag === "title_break") {
    const even =
      f.balanced === null ? "" : `"${f.balanced}" (↵ a line break) gives balanced lines; `;
    const what = f.alone
      ? `title's last line is one word, "${f.words}": ${even}⍽ (a no-break space) for the space before it`
      : `title breaks "${f.words}" across lines: ⍽ (a no-break space) for the space inside it`;
    const wider = f.wider === null ? "" : `, a box ${inch(f.wider)} in wider`;
    return `⚑ ${what}${wider} or a shorter title keeps it together`;
  }
  return flagText(f, pieces, []);
}

/** The fit a piece line ends with, when the text fits; an overflow or a doubt is a ⚑ line. */
function fitWords(p: PieceView): string | null {
  const f = p.fit;
  if (f === null || (f.status !== "fits" && f.status !== "not_computed")) return null;
  if (f.status === "not_computed") return null;
  const paras = p.units.flatMap((u) => u.paragraphs).length;
  return paras > 1 && f.needs !== null ? `fits, ${inch(f.has - f.needs)} in free` : "fits";
}

/** A fit that is not plain "fits", as a ⚑ line. */
function fitFlag(p: PieceView): string | null {
  const f = p.fit;
  if (f === null) return null;
  const over = f.needs === null ? null : f.needs - f.has;
  if (f.status === "overflows" && f.needs !== null && over !== null)
    return `⚑ overflows by ${inch(over)} in (needs ${inch(f.needs)} in)`;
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

function paragraphLines(
  x: ParagraphView,
  depth: number,
  pieces: ReadonlyMap<string, PieceView>,
): string[] {
  const at = depth + x.level - 1;
  const bullet = x.bullet === null ? "" : `${x.bullet} `;
  const anchor = x.anchor === null ? "" : `{${x.anchor}} `;
  return [
    `${pad(at)}${anchor}${bullet}${oneLine(x.text)}`,
    ...x.flags.map((f) => `${pad(at + 1)}${flagLine(f, pieces)}`),
  ];
}

const listed = (xs: readonly string[]): string => xs.map(oneLine).join(" · ");

const values = (xs: readonly string[]): string =>
  xs.map((v) => (v === "" ? EMPTY_POINT : oneLine(v))).join(" · ");

const isChartLook = (x: unknown): x is ChartLook =>
  typeof x === "object" && x !== null && "sizes" in x && "colours" in x && "format" in x;

/** A chart's text sizes and series colours, which ao's read of the file adds to the view (departs.ts). */
function chartLookIn(p: PieceView): ChartLook | null {
  const x: unknown = "chartLook" in p ? p.chartLook : null;
  return isChartLook(x) ? x : null;
}

/** The ⚑ lines of words a box a save made or narrowed leaves alone on a line, which ao's save adds (lone-words.ts). */
function loneIn(p: PieceView): readonly string[] {
  const x: unknown = "loneWords" in p ? p.loneWords : null;
  return Array.isArray(x) ? x.filter((l): l is string => typeof l === "string") : [];
}

/** A chart's words and values, each on a line the save can read back, and its look's lines where ao read it. */
export function chartLines(c: ChartView, depth: number, look: ChartLook | null = null): string[] {
  const inner = pad(depth);
  const more = (n: number, shown: number, what: string): string =>
    n > shown ? ` · and ${n - shown} more ${what}` : "";
  const colour = (i: number): string => {
    const x = look?.colours[i] ?? null;
    return x === null ? "" : ` · colour ${x}`;
  };
  return [
    `${inner}title: ${oneLine(c.title ?? "")}`,
    ...c.axes.flatMap((a) =>
      a.title === null ? [] : [`${inner}${a.axis} axis title: ${oneLine(a.title)}`],
    ),
    `${inner}categories: ${listed(c.categories)}${more(c.categoryCount, c.categories.length, "categories")}`,
    ...c.series.flatMap((s, i) => [
      `${inner}series "${oneLine(s.name ?? "")}": ${values(s.values)}${more(s.count, s.values.length, "values")}${colour(i)}`,
      // A data label's words of its own, which a chart's word edits count among its texts.
      ...s.labels.map(
        (l) => `${inner}label "${oneLine(s.name ?? "")}" ${l.point}: ${oneLine(l.text)}`,
      ),
    ]),
    ...(c.moreSeries > 0 ? [`${inner}and ${c.moreSeries} more series, not shown`] : []),
    ...(look === null || look.format === "" ? [] : [`${inner}${FORMAT_KEY}: ${look.format}`]),
    ...(look === null || look.axis === "" ? [] : [`${inner}${AXIS_KEY}: ${look.axis}`]),
    ...(look === null || look.stack === "" ? [] : [`${inner}${look.stack}`]),
    ...(c.legend === null ? [] : [`${inner}legend: ${c.legend}`]),
    ...(look === null || look.sizes === "" ? [] : [`${inner}${SIZES_KEY}: ${look.sizes}`]),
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
  p: PieceView,
  depth: number,
  pieces: ReadonlyMap<string, PieceView>,
): string[] {
  const own = ownWords(p) !== null;
  const fit = fitFlag(p);
  const title = altTitleOf(p);
  return [
    `${pad(depth)}${pieceHead(p)}`,
    ...(fit === null ? [] : [`${pad(depth + 1)}${fit}`]),
    ...p.flags
      .filter((f) => p.fit === null || (f.flag !== "overflows" && f.flag !== "may_overflow"))
      .map((f) => `${pad(depth + 1)}${flagLine(f, pieces)}`),
    ...loneIn(p).map((l) => `${pad(depth + 1)}${l}`),
    ...(p.chart === null ? [] : chartLines(p.chart, depth + 1, chartLookIn(p))),
    ...(own
      ? []
      : p.units.flatMap((u) => u.paragraphs.flatMap((x) => paragraphLines(x, depth + 1, pieces)))),
    ...rowLines(p, depth + 1),
    ...(wantsAlt(p) ? [`${pad(depth + 1)}alt: ${oneLine(p.alt ?? "")}`] : []),
    ...(title === null ? [] : [`${pad(depth + 1)}alt title: ${oneLine(title)}`]),
    ...p.children.flatMap((c) => pieceLines(c, depth + 1, pieces)),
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

export function slideHeadLine(s: SlideView): string {
  return [
    `# {${s.anchor}} slide ${s.number}`,
    `layout "${s.layout}"`,
    ...(s.section === null ? [] : [`section "${s.section}"`]),
    ...(s.hidden ? ["hidden"] : []),
    ...(s.transition === null ? [] : [`transition ${s.transition}`]),
  ].join(" · ");
}

/** The ⚑ lines of the slide itself, which ao's read of the file adds to the view (titleless.ts): a title it lacks. */
function slideFlagsIn(s: SlideView): readonly string[] {
  const x: unknown = "slideFlags" in s ? s.slideFlags : null;
  return Array.isArray(x) ? x.filter((l): l is string => typeof l === "string") : [];
}

/** The slide's file text. */
export function slideText(s: SlideView): string {
  const pieces = piecesByAnchor(s.pieces);
  return `${[
    slideHeadLine(s),
    ...slideFlagsIn(s).map((l) => `${pad(1)}${l}`),
    ...s.pieces.flatMap((p) => pieceLines(p, 0, pieces)),
    `notes {${s.notes.anchor}}:`,
    ...s.notes.paragraphs.flatMap((x) => paragraphLines(x, 1, pieces)),
  ].join("\n")}\n`;
}

/** The file a slide is laid out in: its number, then its anchor, so a stale path after a renumber finds nothing. */
export const slidePath = (
  s: { readonly number: number; readonly anchor: string },
  of: number,
): string =>
  `slides/${String(s.number).padStart(Math.max(2, String(of).length), "0")}-${s.anchor}.md`;
