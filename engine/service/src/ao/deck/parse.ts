// A slide file read back into its tree: the forms render.ts writes, and the forms the guide gives for new pieces and
// new slides. Two spaces are one depth; a piece's children are the lines deeper than it, up to the next line at its
// depth or above. An anchor the base knows as a piece starts a piece; any other a paragraph.
import type { ChartStack } from "@agentic-office/types";
import {
  AXIS_KEY,
  FORMAT_KEY,
  holdsBox,
  lineTail,
  noBoxWhy,
  pieceHeadOf,
  SIZES_KEY,
  splitList,
  STACK_LINES,
  splitValues,
  unescapeCells,
  wordsIn,
} from "./parse-line.ts";
import { allPieces } from "./tree.ts";
import type {
  ChartNode,
  FlagNode,
  HeadNode,
  ItemNode,
  Known,
  ParaNode,
  PieceNode,
  RowNode,
  SlideDoc,
  Stray,
} from "./tree.ts";

interface Line {
  readonly n: number;
  readonly depth: number;
  readonly s: string;
}

const ANCHORED = /^\{([a-z0-9]+)\}(?: (.*))?$/u;
/** A table row's line: `| words | words |`. */
const ROW = /^\|.*\|$/u;

/** The file's lines with their depth; blank lines dropped. */
function linesOf(text: string): Line[] {
  return text.split("\n").flatMap((raw, i) => {
    const t = raw.replace(/\r$/u, "");
    // A tab in the indent is one depth; a tab in the words is the words' own.
    const indent = /^[ \t]*/u.exec(t)?.[0] ?? "";
    const s = t.slice(indent.length);
    if (s.trim() === "") return [];
    const width = indent.replace(/\t/gu, "  ").length;
    return [{ n: i + 1, depth: Math.floor(width / 2), s }];
  });
}

/** The head line's parts: anchor, layout, section, hidden. */
export function headOf(s: string): HeadNode {
  const parts = s.replace(/^#\s*/u, "").split(" · ");
  const anchor = /^\{([a-z0-9]+)\}/u.exec(parts[0] ?? "")?.[1] ?? null;
  const quoted = (key: string): string | null => {
    const part = parts.find((x) => x.startsWith(`${key} `));
    if (part === undefined) return null;
    const v = part.slice(key.length + 1).trim();
    return /^".*"$/u.test(v) ? v.slice(1, -1) : v;
  };
  return {
    anchor,
    layout: quoted("layout"),
    section: quoted("section"),
    hidden: parts.some((x) => x.trim() === "hidden"),
  };
}

/** A bullet glyph typed before a new line's words. */
const GLYPH = /^[•◦▪▫‣⁃–—*●○■□➢✓-]\s+/u;

/**
 * The bullet a paragraph's words start with: the one the base drew for its anchor, or a common glyph on a new line. A
 * paragraph the base drew no bullet for keeps its words whole: "9. " typed in the file is its words. A number typed on
 * a new line stays its words too, but in a piece that draws numbers (numbered).
 */
function withoutBullet(s: string, anchor: string | null, known: Known): string {
  const drawn = anchor === null ? undefined : known.bullets.get(anchor);
  if (drawn !== undefined && s.startsWith(`${drawn} `)) return s.slice(drawn.length + 1);
  if (anchor !== null) return s;
  return s.replace(GLYPH, "");
}

/** A number the deck draws before a paragraph: `3.`, `b)`, `iv.`. */
const NUMBER = /^(?:\d{1,3}|[a-z]{1,4})[.)]$/iu;

/**
 * How a line's start marks its bullet: with one (the one the deck draws for it, the folder's `•`, or a glyph on a new
 * line); with none, on a line whose deck draws a bullet (not a number) or a new line; or neither, on a line the deck
 * draws nothing or a number for, written without it.
 */
function markOf(s: string, anchor: string | null, known: Known): "bullet" | "none" | "kept" {
  if (anchor === null) return GLYPH.test(s) ? "bullet" : "none";
  const drawn = known.bullets.get(anchor);
  if ((drawn !== undefined && s.startsWith(`${drawn} `)) || s.startsWith("• ")) return "bullet";
  return drawn === undefined || NUMBER.test(drawn) ? "kept" : "none";
}

/**
 * A box's lines as written: a new line with no bullet draws none only in a box with a line written with one, since
 * a list written with no bullet at all is the deck's own list (numbered() reads a numbered list's new lines).
 */
const bulletsRead = (paras: readonly ParaNode[], marked: boolean): ParaNode[] =>
  marked ? [...paras] : paras.map((p) => (p.anchor === null ? { ...p, unbulleted: false } : p));

/** The new paragraphs of a piece whose paragraphs the deck numbers, each without the number typed before its words. */
function numbered(paras: readonly ParaNode[], known: Known): ParaNode[] {
  const draws = paras.some((p) => p.anchor !== null && NUMBER.test(known.bullets.get(p.anchor) ?? ""));
  return paras.map((p) =>
    draws && p.anchor === null
      ? { ...p, text: p.text.replace(/^\d{1,2}[.)]\s+/u, ""), unbulleted: false }
      : p,
  );
}

const CHART_KEY =
  /^(title|categories|legend|text size|number format|value axis|(?:category|value|date|series) axis title): ?(.*)$/u;
/** A series line's last part `colour accent1`: the series' colour, where it has one the line names. */
const COLOUR = /(?:^|·)\s*colour:?\s+([^·]+?)\s*$/u;
/** `series "2030" · colour accent3: 10 · 20`: the colour written before the `: `, as a piece line's facts are. */
const COLOUR_FIRST = /^series "(.*)" · colour:? +([^·:]+?) *: ?(.*)$/u;

function chartLine(chart: ChartDraft, l: Line): boolean {
  const first = COLOUR_FIRST.exec(l.s);
  const series = first ?? /^series "(.*)": ?(.*)$/u.exec(l.s);
  if (series !== null) {
    const rest = (first === null ? series[2] : series[3]) ?? "";
    const c = first === null ? COLOUR.exec(rest) : null;
    const { list, cut } = splitValues(c === null ? rest : rest.slice(0, c.index));
    const colour = first !== null ? (first[2] ?? "").trim() : c === null ? null : (c[1] ?? "").trim();
    chart.series.push({ name: lineTail(series[1] ?? ""), colour, values: list, cut, line: l.n });
    return true;
  }
  if (/^and \d+ more series/u.test(l.s)) return true;
  const stack = (Object.keys(STACK_LINES) as ChartStack[]).find(
    (k) => STACK_LINES[k] === l.s.trim(),
  );
  if (stack !== undefined) {
    chart.stack = { stack, line: l.n };
    return true;
  }
  const label = /^label "(.*)" (\d+): ?(.*)$/u.exec(l.s);
  if (label !== null) {
    const [series, point, text] = [label[1] ?? "", Number(label[2]), label[3] ?? ""];
    chart.labels.push({ series: lineTail(series), point, text: lineTail(text), line: l.n });
    return true;
  }
  const m = CHART_KEY.exec(l.s);
  if (m === null) return false;
  const [key, value] = [m[1] ?? "", m[2] ?? ""];
  if (key === "title") chart.title = { text: lineTail(value), line: l.n };
  else if (key === "legend") chart.legend = { text: value.trim(), line: l.n };
  else if (key === SIZES_KEY) chart.sizes = { text: value.trim(), line: l.n };
  else if (key === FORMAT_KEY) chart.numberFormat = { text: value.trim(), line: l.n };
  else if (key === AXIS_KEY) chart.valueAxis = { text: value.trim(), line: l.n };
  else if (key === "categories") chart.categories = { ...splitList(value), line: l.n };
  else if (key.endsWith("axis title"))
    chart.axes.push({ axis: key.split(" ")[0] ?? "", text: lineTail(value), line: l.n });
  return true;
}

interface ChartDraft {
  title: ChartNode["title"];
  axes: { axis: string; text: string; line: number }[];
  categories: ChartNode["categories"];
  series: ChartNode["series"][number][];
  labels: ChartNode["labels"][number][];
  legend: ChartNode["legend"];
  sizes: ChartNode["sizes"];
  numberFormat: ChartNode["numberFormat"];
  valueAxis: ChartNode["valueAxis"];
  stack: ChartNode["stack"];
}

interface Draft {
  paras: ParaNode[];
  rows: RowNode[];
  chart: ChartDraft | null;
  alt: PieceNode["alt"];
  altTitle: PieceNode["altTitle"];
  flags: FlagNode[];
  members: PieceNode[];
  items: { fields: { key: string; value: string; line: number }[]; line: number }[];
  /** A pieces block, whose children are its items. */
  readonly pieces: boolean;
  /** A paragraph line is written with a bullet. */
  marked: boolean;
}

const isChart = (label: string): boolean => /^chart\b|· chart\b|^\S+ · chart/u.test(label);

/** A ⚑ line, under the paragraph above it when it sits deeper than that paragraph. */
function flag(draft: Draft, l: Line, d: number): void {
  const prev = draft.paras.at(-1);
  const under = prev !== undefined && l.depth > d + prev.level ? prev.anchor : null;
  draft.flags.push({ text: l.s, line: l.n, paragraph: under });
}

/** One child line of a piece at depth d; returns how many lines it took (a member takes its own children). */
function child(draft: Draft, lines: readonly Line[], k: number, d: number, known: Known): number {
  const l = lines[k];
  if (l === undefined) return 1;
  if (l.s.startsWith("⚑")) {
    flag(draft, l, d);
    return 1;
  }
  if (l.depth === d + 1 && l.s.startsWith("alt title:")) {
    draft.altTitle = { text: lineTail(l.s.slice(10).trimStart()), line: l.n };
    return 1;
  }
  if (l.depth === d + 1 && l.s.startsWith("alt:")) {
    draft.alt = { text: lineTail(l.s.slice(4).trimStart()), line: l.n };
    return 1;
  }
  if (l.s.startsWith("|")) {
    draft.rows.push({ cells: unescapeCells(l.s), line: l.n });
    return 1;
  }
  if (draft.chart !== null && l.depth === d + 1 && chartLine(draft.chart, l)) return 1;
  if (draft.pieces) return item(draft, l);
  const m = ANCHORED.exec(l.s);
  if (m !== null && known.pieces.has(m[1] ?? "")) {
    const end = blockEnd(lines, k);
    draft.members.push(pieceOf(lines.slice(k, end), known));
    return end - k;
  }
  const anchor = m === null ? null : (m[1] ?? null);
  const words = m === null ? l.s : (m[2] ?? "");
  const mark = markOf(words, anchor, known);
  draft.marked ||= mark === "bullet";
  draft.paras.push({
    anchor,
    level: Math.max(1, l.depth - d),
    text: wordsIn(withoutBullet(words, anchor, known)),
    line: l.n,
    unbulleted: mark === "none",
  });
  return 1;
}

function item(draft: Draft, l: Line): number {
  const m = /^(- )?([a-z]+): ?(.*)$/u.exec(l.s);
  if (m === null) {
    draft.items
      .at(-1)
      ?.fields.push({ key: "text", value: wordsIn(l.s.replace(/^- /u, "")), line: l.n });
    return 1;
  }
  const field = { key: m[2] ?? "", value: wordsIn(m[3] ?? ""), line: l.n };
  if (m[1] !== undefined || draft.items.length === 0)
    draft.items.push({ fields: [field], line: l.n });
  else draft.items.at(-1)?.fields.push(field);
  return 1;
}

/** The index after a block that starts at k: the next line at its depth or above. */
function blockEnd(lines: readonly Line[], k: number): number {
  const d = lines[k]?.depth ?? 0;
  let end = k + 1;
  while (end < lines.length && (lines[end]?.depth ?? 0) > d) end++;
  return end;
}

/** A piece and its children, from its block's lines. */
function pieceOf(block: readonly Line[], known: Known): PieceNode {
  const [first, ...rest] = block;
  if (first === undefined) throw new Error("an empty block");
  const head = pieceHeadOf(first.s, known.size);
  const draft: Draft = {
    paras: [],
    rows: [],
    chart:
      isChart(head.label) ||
      head.kind === "chart" ||
      (head.kind === "placeholder" && /^chart\b/u.test(head.text ?? ""))
        ? {
            title: null,
            axes: [],
            categories: null,
            series: [],
            labels: [],
            legend: null,
            sizes: null,
            numberFormat: null,
            valueAxis: null,
            stack: null,
          }
        : null,
    alt: null,
    altTitle: null,
    flags: [],
    members: [],
    items: [],
    pieces:
      head.kind === "pieces" || (head.kind === "placeholder" && /^pieces\b/u.test(head.text ?? "")),
    marked: false,
  };
  for (let k = 0; k < rest.length;) k += child(draft, rest, k, first.depth, known);
  const c = draft.chart;
  const chart: ChartNode | null =
    c === null || (c.categories === null && c.series.length === 0 && c.title === null) ? null : c;
  const items: ItemNode[] = draft.items;
  return {
    ...head,
    line: first.n,
    last: block.at(-1)?.n ?? first.n,
    depth: first.depth,
    paras: numbered(bulletsRead(draft.paras, draft.marked), known),
    rows: draft.rows,
    chart,
    alt: draft.alt,
    altTitle: draft.altTitle,
    flags: draft.flags,
    members: draft.members,
    items,
  };
}

function notesOf(block: readonly Line[], known: Known): SlideDoc["notes"] {
  const [first, ...rest] = block;
  const anchor = /^notes \{([a-z0-9]+)\}/u.exec(first?.s ?? "")?.[1] ?? null;
  const draft: Draft = {
    paras: [],
    rows: [],
    chart: null,
    alt: null,
    altTitle: null,
    flags: [],
    members: [],
    items: [],
    pieces: false,
    marked: false,
  };
  for (let k = 0; k < rest.length;) k += child(draft, rest, k, 0, known);
  const inline = /^notes(?: \{[a-z0-9]+\})?: ?(.+)$/u.exec(first?.s ?? "")?.[1];
  const paras =
    inline === undefined || inline === "none"
      ? draft.paras
      : [
          { anchor: null, level: 1, text: wordsIn(inline), line: first?.n ?? 0, unbulleted: false },
          ...draft.paras,
        ];
  return { anchor, paras };
}

/** A line of a slide's date, footer or number with no box, which no layout's list of placeholders names. */
const FOOT = /^(?:date|footer|slide number) *(?::|$)/u;

/**
 * Whether a line at the left edge starts a block of a new slide: a piece, a new piece, notes, or a placeholder, its
 * layout's or another layout's, which the slide then refuses by name rather than take as words of the block above.
 */
export function startsBlock(s: string, places: ReadonlySet<string>): boolean {
  // A line that gives a box is a piece's line, never words of the block above: a copied date or footer line is one.
  if (/^[{#]|^(?:text box|table|chart|picture|pieces|notes)\b/u.test(s) || FOOT.test(s) || holdsBox(s)) return true;
  // A placeholder's name, then its line's colon or its first fact: `content: `, `content · text 18 pt:`.
  const name = /^([A-Za-z][\w ]*?)(?::| · )/u.exec(s)?.[1];
  return name !== undefined && places.has(name);
}

/**
 * A new slide's lines with a list, items or notes written at the left edge under the block above them: each such line
 * and the lines after it go one level in, up to the next line that starts a block.
 */
function underBlocks(lines: readonly Line[], places: ReadonlySet<string>): Line[] {
  let shift = 0;
  let open = false;
  return lines.map((l) => {
    if (l.depth === 0 && startsBlock(l.s, places)) {
      shift = 0;
      open = true;
      return l;
    }
    if (l.depth === 0 && open) shift = 1;
    return shift === 0 ? l : { ...l, depth: l.depth + shift };
  });
}

/**
 * Why a line at the left edge under a slide's notes is not read, when it reads as no slide form: words with no box, no
 * name before a colon, and not a table's row or a piece's `- ` item, which keep their own refusals. Such a line was
 * meant as the notes, yet may be a piece written in no form, so it is not taken.
 */
function notesWhy(block: readonly Line[], notes: SlideDoc["notes"], known: Known): string | null {
  const first = block[0];
  if (first === undefined || notes === null || ROW.test(first.s) || first.s.startsWith("- "))
    return null;
  const p = pieceOf(block, known);
  if (p.kind !== null && (p.kind !== "placeholder" || p.text !== null || p.box !== null)) return null;
  const head = notes.anchor === null ? "notes:" : `notes {${notes.anchor}}:`;
  const form = `lines of a slide's notes take two spaces before them, under \`${head}\``;
  return `"${first.s}" is no form a slide takes here: ${form}`;
}

/**
 * The lines of a piece and its members whose box is none: a new piece's whole, which then is not read as one; a line of
 * the deck's own alone, whose piece stays where it is.
 */
const badBoxes = (piece: PieceNode, isNew: boolean): Stray[] =>
  allPieces([piece]).flatMap((p) =>
    p.badBox === null
      ? []
      : [{ line: p.line, why: noBoxWhy(p.badBox), ...(isNew && p === piece ? { piece } : {}) }],
  );

export function parseSlide(
  text: string,
  known: Known,
  layouts: Readonly<Record<string, readonly string[]>> = {},
): SlideDoc {
  const lines = linesOf(text);
  const head = lines[0]?.s.startsWith("#") === true ? headOf(lines[0].s) : null;
  const rest = head === null ? lines : lines.slice(1);
  const places = new Set(Object.values(layouts).flat());
  const body = head?.anchor == null ? underBlocks(rest, places) : rest;
  const pieces: PieceNode[] = [];
  const strays: Stray[] = [];
  const foreign: string[] = [];
  let notes: SlideDoc["notes"] = null;
  // The block just read when it is a piece's, which a table row written at the left edge under its rows joins.
  let last: readonly Line[] | null = null;
  // On a slide the deck has, whether the blocks since its notes line are the notes and lines refused under them.
  let underNotes = false;
  for (let k = 0; k < body.length;) {
    const end = blockEnd(body, k);
    const block = body.slice(k, end);
    const l = body[k];
    k = end;
    if (l === undefined) continue;
    const row = l.depth === 0 && ROW.test(l.s) && (pieces.at(-1)?.rows.length ?? 0) > 0;
    if (row && last !== null) {
      last = [...last, { ...l, depth: 1 }, ...block.slice(1)];
      pieces[pieces.length - 1] = pieceOf(last, known);
      continue;
    }
    last = null;
    const said: string | null =
      underNotes && l.depth === 0 && !startsBlock(l.s, places) ? notesWhy(block, notes, known) : null;
    underNotes = said !== null;
    if (said !== null) strays.push({ line: l.n, why: said });
    else if (/^notes(?: \{[a-z0-9]+\})?:/u.test(l.s)) {
      notes = notesOf(block, known);
      underNotes = head?.anchor != null;
    }
    // The slide's own ⚑ lines under its head say what a viewer sees; a save reads them as nothing.
    else if (l.depth > 0 && l.s.startsWith("⚑") && pieces.length === 0 && notes === null) continue;
    else if (l.depth > 0)
      strays.push({ line: l.n, why: "it is indented with no line above it to belong to" });
    else {
      const m = ANCHORED.exec(l.s);
      const mine = m === null || known.pieces.has(m[1] ?? "");
      // A new slide's line with an anchor the deck lacks is read as a new piece (ao's new-slide.ts).
      if (!mine && head?.anchor != null)
        strays.push({
          line: l.n,
          why: `{${m?.[1] ?? ""}} is not a piece of this deck`,
          piece: pieceOf(block, known),
        });
      else {
        const piece = pieceOf(block, known);
        const isNew = m === null || head?.anchor == null;
        strays.push(...badBoxes(piece, isNew));
        if (isNew && piece.badBox !== null) continue;
        if (!mine) foreign.push(m?.[1] ?? "");
        pieces.push(piece);
        last = block;
      }
    }
  }
  return { head, pieces, notes, strays, foreign };
}
