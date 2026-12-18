// New pieces written as lines with no anchor: a text box (doc.insert with a box), a table (deck.table add), a chart
// (deck.chart add), a picture from an image file beside the deck (deck.picture add) and a block of composed pieces
// (deck.shapes), on a slide that exists or on a new slide once it is added. Each maps to the typed tool's own wire
// form.
import {
  formatsOf,
  plainOf,
  type ChartNode,
  type ItemNode,
  type PieceNode,
} from "@agentic-office/service/ao/deck";
import { formatKind } from "@agentic-office/service/core/sml";
import { change, q, type Change, type Problem } from "./change.ts";
import { TEXT_SIZE, WIDTHS } from "./departs.ts";
import { valueOf } from "./diff-chart.ts";

/** Where the blocks go: a slide's anchor, or a new slide's file whose anchor the slide's add gives. */
export interface BlockCtx {
  readonly file: string;
  readonly slide: string;
  /** The new slide's file the slide anchor stands for, or null on a slide that exists. */
  readonly after: string | null;
}

const KINDS = ["bar", "column", "line", "pie"] as const;

/**
 * A new chart's kind, title, categories, series, number format and stacking from its lines, or why they cannot be
 * written. With
 * no `number format:` line, the engine takes one from the chart's words, and a value's `%` is a hundredth.
 */
export function chartFill(
  label: string,
  c: ChartNode | null,
): { readonly fill: Record<string, unknown> } | { readonly why: string } {
  const kind = KINDS.find((k) => new RegExp(`\\b${k}\\b`, "u").test(label));
  if (kind === undefined)
    return {
      why: "a new chart names its kind: `chart column`, `chart bar`, `chart line` or `chart pie`",
    };
  if (c?.categories == null || c.series.length === 0)
    return { why: 'a new chart needs a `categories:` line and at least one `series "Name":` line' };
  const format = c.numberFormat === null ? null : formatsOf(c.numberFormat.text);
  if (format !== null && (format.own === "" || format.parts.length > 0))
    return {
      why: "a new chart takes one number format: write one code, as `number format: #,##0`",
    };
  const pct = format === null || formatKind(format.own) === "percent";
  const series: { name: string; values: (number | null)[] }[] = [];
  for (const s of c.series) {
    const values = s.values.map((v) => valueOf(v, pct));
    const bad = values.findIndex((v) => v === undefined);
    if (bad >= 0) return { why: `${q(s.values[bad] ?? "")} in series "${s.name}" is not a number` };
    series.push({ name: plainOf(s.name), values: values.map((v) => v ?? null) });
  }
  return {
    fill: {
      chart: kind,
      ...(c.title === null || c.title.text === "" ? {} : { title: plainOf(c.title.text) }),
      categories: c.categories.list.map(plainOf),
      series,
      ...(format === null ? {} : { numberFormat: format.own }),
      ...(c.stack === null ? {} : { stack: c.stack.stack }),
    },
  };
}

/** Why a new piece's `alt:` line waits, where the save that makes it takes none. */
export const LATER_ALT =
  "the save that makes this piece takes no alt text for it: once it is made, write the words on its own alt: line and save again";

/** The lines under a new chart that no save writes, each named with why; its title, data and alt text are written. */
export function chartUnsent(file: string, c: ChartNode | null, problems: Problem[]): void {
  const named = (line: number, why: string): void => {
    problems.push({ at: { file, line }, why });
  };
  for (const a of c?.axes ?? [])
    named(a.line, "a new chart is made with no axis titles, and a save adds none to a chart");
  for (const l of c?.labels ?? [])
    named(l.line, "a new chart's data labels show its values; a save gives a label no words");
  if (c?.legend != null)
    named(
      c.legend.line,
      "a save sets no chart's legend: a new chart's legend is its look's, which its line shows after the save",
    );
  const later =
    "a new chart is made in the deck's look: once it is made, change this on its line and save again";
  if (c?.sizes != null) named(c.sizes.line, later);
  // A series line's values are the chart's data, which the save writes: only its colour waits.
  for (const s of c?.series ?? [])
    if (s.colour !== null)
      named(
        s.line,
        "its values are written, its colour not: a new chart is made in the deck's look: once it is made, write the colour on this line again and save",
      );
  if (c?.valueAxis != null)
    named(
      c.valueAxis.line,
      "a new chart is made with its value axis as the application sets it: once it is made, write this line under it and save again",
    );
}

const field = (it: ItemNode, key: string): string | undefined =>
  it.fields.find((f) => f.key === key)?.value;

/** A bar's values: `3 Now · 5 Target`, or `42 of 120`. */
function barOf(s: string): Record<string, unknown> | null {
  const of = /^(-?[\d.]+)\s+of\s+(-?[\d.]+)$/u.exec(s.trim());
  if (of !== null) return { values: [Number(of[1])], of: Number(of[2]) };
  const parts = s.split(" · ").map((p) => /^(-?[\d.]+)\s*(.*)$/u.exec(p.trim()));
  if (parts.some((m) => m === null)) return null;
  return {
    values: parts.map((m) => Number(m?.[1])),
    labels: parts.map((m) => (m?.[2] ?? "").trim()),
  };
}

const KEYS = ["label", "stat", "heading", "icon", "number", "badge", "chip", "tone"] as const;
/** The keys whose words a card draws as its paragraphs. */
const WORDS: readonly string[] = ["label", "heading", "stat", "text"];

/** Every line of these blocks: each one's own line and the lines under it. */
export const blockLines = (bs: readonly PieceNode[]): number[] =>
  bs.flatMap((b) => Array.from({ length: b.last - b.line + 1 }, (_, i) => b.line + i));

type Shape =
  | { readonly wire: Record<string, unknown> }
  | { readonly why: string; readonly line: number };

/** One composed piece in deck.shapes' wire form, or why it cannot be, at the line that says it. */
function shapeOf(it: ItemNode): Shape {
  const out: Record<string, unknown> = {};
  for (const k of KEYS) {
    const v = field(it, k);
    if (v !== undefined) out[k] = v;
  }
  const texts = it.fields.filter((f) => f.key === "text").map((f) => f.value);
  if (texts.length > 0) out.text = texts;
  // The card draws its words in the order its lines give them.
  const words = it.fields.filter((f) => WORDS.includes(f.key));
  const twice = words.find(
    (f, i) => f.key !== "text" && words.findIndex((x) => x.key === f.key) !== i,
  );
  if (twice !== undefined)
    return {
      why: `\`${twice.key}:\` twice: a piece takes one label, heading and stat; more words go on \`text:\` lines`,
      line: twice.line,
    };
  out.order = words.map((f) => f.key);
  const bar = it.fields.find((f) => f.key === "bar");
  if (bar !== undefined) {
    const b = barOf(bar.value);
    if (b === null)
      return {
        why: `bar: ${q(bar.value)} is not values: write \`bar: 3 Now · 5 Target\` or \`bar: 42 of 120\``,
        line: bar.line,
      };
    out.bar = b;
  }
  const unknown = it.fields.find((f) => !["text", "bar", ...KEYS].includes(f.key));
  if (unknown !== undefined)
    return {
      why: `\`${unknown.key}:\` is not a piece's key: use label, stat, heading, text, icon, number, badge, chip, tone or bar`,
      line: unknown.line,
    };
  return { wire: out };
}

/** A pieces block's options: `pieces · timeline · join arrow · grid 3 · share 2 · title Words`. */
function partOf(p: PieceNode): Record<string, unknown> {
  const opts = [...p.label.split(" · ").slice(1), ...p.facts]
    .map((x) => x.trim())
    .filter((x) => x !== "");
  const part: Record<string, unknown> = {};
  for (const o of opts) {
    const grid = /^grid(?: (\d+))?$/u.exec(o);
    if (grid !== null) {
      part.arrange = "grid";
      if (grid[1] !== undefined) part.columns = Number(grid[1]);
    } else if (o === "row" || o === "column" || o === "timeline") part.arrange = o;
    else if (o === "join arrow") part.join = "arrow";
    else if (o.startsWith("join ")) part.join = o.slice(5).split(/\s+/u);
    else if (o.startsWith("share ")) part.share = Number(o.slice(6));
    else if (o.startsWith("title ")) part.title = o.slice(6);
  }
  return part;
}

/** Why a pieces block with no item under its line is not written. */
const NO_ITEMS =
  "no item under this pieces block: write each piece as a `- ` item under its line, indented two spaces (`  - heading: …`)";

/** Why a block marked `beside` with no new block above it in its run is not written. */
const BESIDE_NOTHING =
  "`· beside` puts a block beside the new pieces block written right above it, and there is none: drop `· beside` to draw it under the slide's pieces, or delete the lines of the pieces it goes beside and write them again as a pieces block right above it";

/** Consecutive pieces blocks as one deck.shapes op: each block a row, a block marked `beside` a part of the row above. */
export function shapesOp(
  c: BlockCtx,
  blocks: readonly PieceNode[],
  problems: Problem[],
): Change | null {
  const rows: { parts: Record<string, unknown>[] }[] = [];
  // A block not written keeps all its lines, and those of the blocks it goes with.
  const lines = blockLines(blocks);
  for (const b of blocks) {
    const beside = b.facts.includes("beside") || /\bbeside\b/u.test(b.label);
    const why = b.items.length === 0 ? NO_ITEMS : beside && rows.length === 0 ? BESIDE_NOTHING : "";
    if (why !== "") {
      problems.push({ at: { file: c.file, line: b.line, lines }, why });
      return null;
    }
    const shapes: Record<string, unknown>[] = [];
    for (const s of b.items.map(shapeOf)) {
      if ("why" in s) {
        problems.push({ at: { file: c.file, line: s.line, lines }, why: s.why });
        return null;
      }
      shapes.push(s.wire);
    }
    const part = { ...partOf(b), shapes };
    const last = rows.at(-1);
    if (beside && last !== undefined) last.parts.push(part);
    else rows.push({ parts: [part] });
  }
  if (rows.length === 0) return null;
  const count = blocks.reduce((n, b) => n + b.items.length, 0);
  return change(
    { file: c.file, line: blocks[0]?.line ?? null, lines },
    `${count} pieces composed on the slide`,
    "deck.shapes",
    { add: c.slide, rows },
    [c.slide],
    c.slide,
    c.after,
  );
}

/** A new table's `text N pt` as deck.table's size, {} with none; null for a fact that is no size, named. */
function sizeOf(c: BlockCtx, p: PieceNode, problems: Problem[]): { size?: number } | null {
  const fact = p.facts.find((f) => /^text \d/u.test(f));
  if (fact === undefined) return {};
  const pt = TEXT_SIZE.exec(fact)?.[1];
  if (pt !== undefined) return { size: Number(pt) };
  problems.push({
    at: { file: c.file, line: p.line },
    why: `${q(fact)} is no text size: write one size, as \`text 14 pt\``,
  });
  return null;
}

const boxOf = (p: PieceNode): Record<string, number> | null =>
  p.box === null ? null : { x: p.box.x, y: p.box.y, w: p.box.w, h: p.box.h };

/** One new block that is not a pieces block: a text box, a table or a chart. */
export function blockChange(c: BlockCtx, p: PieceNode, problems: Problem[]): Change | null {
  const at = { file: c.file, line: p.line, lines: blockLines([p]) };
  const box = boxOf(p);
  if (p.kind === "text box") {
    if (box === null) {
      problems.push({
        at,
        why: "a new text box gives its box: `text box · x 1.00 y 6.40 w 11.00 h 0.50: words`",
      });
      return null;
    }
    const size = p.facts.find((f) => /^text \d/u.test(f));
    if (size !== undefined)
      problems.push({
        at: { file: c.file, line: p.line },
        why: `${q(size)} waits: a new text box is made in the deck's look: once it is made, write it on its line again and save`,
      });
    const texts =
      p.text !== null ? [p.text, ...p.paras.map((x) => x.text)] : p.paras.map((x) => x.text);
    return change(
      at,
      `a text box added: ${q(texts.join(" / "))}`,
      "doc.insert",
      { anchor: c.slide, where: "end", blocks: texts.map((text) => ({ text })), box },
      [c.slide],
      c.slide,
      c.after,
    );
  }
  if (p.kind === "table") {
    const rows = p.rows.map((r) => r.cells.map((x) => x.text));
    if (rows.length === 0) {
      problems.push({ at, why: "a new table gives its rows under its line: `| Name | Cost |`" });
      return null;
    }
    const header = !p.facts.some((f) => /no header/u.test(f));
    const alt = p.alt === null || p.alt.text === "" ? {} : { alt: plainOf(p.alt.text) };
    const set = p.facts.map((f) => WIDTHS.exec(f)?.[1]).find((w) => w !== undefined);
    const widths = set === undefined ? {} : { widths: set.split(", ").map(Number) };
    const size = sizeOf(c, p, problems);
    if (size === null) return null;
    return change(
      at,
      `a table of ${rows.length} rows added${size.size === undefined ? "" : ` at ${size.size} pt`}`,
      "deck.table",
      {
        add: c.slide,
        rows,
        header,
        ...(box === null ? {} : { at: box }),
        ...widths,
        ...size,
        ...alt,
      },
      [c.slide],
      c.slide,
      c.after,
    );
  }
  if (p.kind === "chart") {
    const f = chartFill(p.label, p.chart);
    if ("why" in f) {
      problems.push({ at, why: f.why });
      return null;
    }
    chartUnsent(c.file, p.chart, problems);
    const { chart, ...rest } = f.fill;
    // With no box the engine takes the slide's empty content placeholder, else where its layout has one.
    const place = box ?? {};
    const alt = p.alt === null || p.alt.text === "" ? {} : { alt: plainOf(p.alt.text) };
    return change(
      at,
      `a ${String(chart)} chart added`,
      "deck.chart",
      { add: chart, slide: c.slide, ...place, ...rest, ...alt },
      [c.slide],
      c.slide,
      c.after,
    );
  }
  if (p.kind === "picture") return pictureChange(c, p, box, problems);
  problems.push({
    at,
    why: p.label.startsWith("- ")
      ? "a piece's `- ` item goes under its pieces block's line, indented two spaces (`  - heading: …`)"
      : `${q(p.label)} is no form a slide takes here: a new piece is a text box, a table, a chart, a picture or pieces (the guide's forms)`,
  });
  return null;
}

/** A new picture from an image file beside the deck: `picture · x … y … w … h …: <file>`, with its `alt:` under it. */
function pictureChange(
  c: BlockCtx,
  p: PieceNode,
  box: Record<string, number> | null,
  problems: Problem[],
): Change | null {
  const at = { file: c.file, line: p.line, lines: blockLines([p]) };
  const image = (p.text ?? "").trim();
  if (box === null || image === "") {
    problems.push({
      at,
      why: "a new picture gives its box and the image file beside the deck: `picture · x 1.00 y 2.00 w 3.00 h 2.00: photo.png`, then `alt:` under it",
    });
    return null;
  }
  const alt = plainOf(p.alt?.text ?? "");
  return change(
    at,
    `a picture added from ${image}`,
    "deck.picture",
    { slide: c.slide, image, alt, at: box },
    [c.slide],
    c.slide,
    c.after,
  );
}

/** The new blocks of a slide, in order: runs of pieces blocks as one deck.shapes op each. */
export function newBlocks(
  c: BlockCtx,
  blocks: readonly PieceNode[],
  problems: Problem[],
): Change[] {
  const out: Change[] = [];
  let run: PieceNode[] = [];
  const flush = (): void => {
    const s = shapesOp(c, run, problems);
    if (s !== null) out.push(s);
    run = [];
  };
  for (const b of blocks) {
    if (b.kind === "pieces") run.push(b);
    else {
      flush();
      const x = blockChange(c, b, problems);
      if (x !== null) out.push(x);
    }
  }
  flush();
  return out;
}
