// A slide file read back into its tree: the forms render.ts writes, and the forms the guide gives for new pieces and
// new slides. Two spaces are one depth; a piece's children are the lines deeper than it, up to the next line at its
// depth or above. An anchor the base knows as a piece starts a piece; any other a paragraph.
import type { ChartStack } from "@agentic-office/types";
import {
  AXIS_KEY,
  FORMAT_KEY,
  lineTail,
  noBoxWhy,
  pieceHeadOf,
  type PieceHead,
  plainOf,
  SIZES_KEY,
  splitList,
  STACK_LINES,
  splitValues,
  unescapeCells,
  wordsIn,
} from "./parse-line.ts";
import { boxLines, draftPara, noteLines, type DraftPara } from "./marks.ts";
import { underBlocks, type Line } from "./new-lines.ts";
import { allPieces } from "./tree.ts";
import type {
  ChartNode,
  FlagNode,
  HeadNode,
  ItemNode,
  Known,
  PieceNode,
  RowNode,
  SlideDoc,
  Stray,
} from "./tree.ts";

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

/** The head line's parts: anchor, number, layout, section, hidden, and the rest as written. */
export function headOf(s: string): HeadNode {
  const parts = s.replace(/^#\s*/u, "").split(" · ");
  const first = (parts[0] ?? "").replace(/^\{[a-z0-9]+\}\s*/u, "");
  const number = /^slide (\d+)\s*$/u.exec(first)?.[1];
  const anchor = /^\{([a-z0-9]+)\}/u.exec(parts[0] ?? "")?.[1] ?? null;
  const quoted = (key: string): string | null => {
    const part = parts.find((x) => x.startsWith(`${key} `));
    if (part === undefined) return null;
    const v = part.slice(key.length + 1).trim();
    return /^".*"$/u.test(v) ? v.slice(1, -1) : v;
  };
  const section = quoted("section");
  return {
    anchor,
    number: number === undefined ? null : Number(number),
    layout: quoted("layout"),
    section: section === null ? null : plainOf(lineTail(section)),
    hidden: parts.some((x) => x.trim() === "hidden"),
    others: parts
      .slice(1)
      .map((x) => x.trim())
      .filter((x) => x !== "" && x !== "hidden" && !/^(?:layout|section) /u.test(x)),
  };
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
  paras: DraftPara[];
  rows: RowNode[];
  chart: ChartDraft | null;
  alt: PieceNode["alt"];
  altTitle: PieceNode["altTitle"];
  flags: FlagNode[];
  members: PieceNode[];
  items: { fields: { key: string; value: string; line: number }[]; line: number }[];
  /** A pieces block, whose children are its items. */
  readonly pieces: boolean;
  /** A new drawing's lines of SVG, which its children are; null for any other piece. */
  readonly drawn: { text: string; line: number }[] | null;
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
  if (draft.drawn !== null) {
    draft.drawn.push({ text: l.s, line: l.n });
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
  draft.paras.push(draftPara(words, { anchor, level: Math.max(1, l.depth - d), line: l.n }, known));
  return 1;
}

function item(draft: Draft, l: Line): number {
  // A dash alone starts a piece, whose words are the lines under it.
  if (/^-\s*$/u.test(l.s)) {
    draft.items.push({ fields: [], line: l.n });
    return 1;
  }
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

/** Whether a line starts a new piece of a kind, on its own or in the placeholder it names. */
const isA = (head: PieceHead, kind: "pieces" | "drawing"): boolean =>
  head.kind === kind || (head.kind === "placeholder" && new RegExp(`^${kind}\\b`, "u").test(head.text ?? ""));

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
    pieces: isA(head, "pieces"),
    drawn: isA(head, "drawing") ? [] : null,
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
    paras: boxLines(draft.paras),
    rows: draft.rows,
    chart,
    alt: draft.alt,
    altTitle: draft.altTitle,
    flags: draft.flags,
    members: draft.members,
    items,
    drawn: draft.drawn ?? [],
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
    drawn: null,
  };
  for (let k = 0; k < rest.length;) k += child(draft, rest, k, 0, known);
  const inline = /^notes(?: \{[a-z0-9]+\})?: ?(.+)$/u.exec(first?.s ?? "")?.[1];
  const paras =
    inline === undefined || inline === "none"
      ? noteLines(draft.paras)
      : [
          { anchor: null, level: 1, text: wordsIn(inline), line: first?.n ?? 0, unbulleted: false, number: null },
          ...noteLines(draft.paras),
        ];
  return { anchor, paras };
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

/** The layouts whose lines are counted, by the names ao's own starter gives them. */
const COUNTED = /^(?:agenda|closing)$/iu;

export function parseSlide(
  text: string,
  base: Known,
  layouts: Readonly<Record<string, readonly string[]>> = {},
): SlideDoc {
  const lines = linesOf(text);
  const head = lines[0]?.s.startsWith("#") === true ? headOf(lines[0].s) : null;
  const known: Known = COUNTED.test(head?.layout ?? "") ? { ...base, counted: true } : base;
  const rest = head === null ? lines : lines.slice(1);
  const isNew = head?.anchor == null;
  const { lines: body, readAs } = isNew ? underBlocks(rest, head?.layout ?? "", layouts) : { lines: rest, readAs: [] };
  const pieces: PieceNode[] = [];
  const strays: Stray[] = [];
  const flags: FlagNode[] = [];
  const foreign: string[] = [];
  let notes: SlideDoc["notes"] = null;
  // The block just read when it is a piece's, which a table row written at the left edge under its rows joins.
  let last: readonly Line[] | null = null;
  for (let k = 0; k < body.length;) {
    const end = blockEnd(body, k);
    const block = body.slice(k, end);
    const l = body[k];
    k = end;
    if (l === undefined) continue;
    // A table's row or a drawing's element at the left edge under its block is a line of it.
    const row =
      l.depth === 0 &&
      ((ROW.test(l.s) && (pieces.at(-1)?.rows.length ?? 0) > 0) || (l.s.startsWith("<") && pieces.at(-1)?.kind === "drawing"));
    if (row && last !== null) {
      last = [...last, { ...l, depth: 1 }, ...block.slice(1)];
      pieces[pieces.length - 1] = pieceOf(last, known);
      continue;
    }
    last = null;
    if (/^notes(?: \{[a-z0-9]+\})?:/u.test(l.s)) notes = notesOf(block, known);
    // The slide's own ⚑ lines under its head say what a viewer sees.
    else if (l.depth > 0 && l.s.startsWith("⚑") && pieces.length === 0 && notes === null)
      flags.push({ text: l.s, line: l.n, paragraph: null });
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
        const added = m === null || isNew;
        strays.push(...badBoxes(piece, added));
        if (added && piece.badBox !== null) continue;
        if (!mine) foreign.push(m?.[1] ?? "");
        pieces.push(piece);
        last = block;
      }
    }
  }
  return { head, pieces, notes, flags, strays, foreign, readAs };
}
