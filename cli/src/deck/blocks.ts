// New pieces written as lines with no anchor: a text box (doc.insert with a box), a shape by its name (new-shape.ts), a
// table (deck.table add), a chart (deck.chart add), a picture from an image file (deck.picture add), a
// drawing (new-drawing.ts) and a block of composed pieces (deck.shapes), on a slide that exists or on a new slide once it
// is added. Each maps to the typed tool's own wire form.
import { plainOf, type ItemNode, type PieceNode } from "@agentic-office/service/ao/deck";
import { acrossSaid, centredSaid } from "./centred.ts";
import { change, q, type Change, type Problem } from "./change.ts";
import { BULLET, typedBullet } from "./diff-paras.ts";
import { TEXT_SIZE } from "./text-size.ts";
import { isMeasured, kindOf } from "./facts.ts";
import { newArrow } from "./new-arrow.ts";
import { newChart } from "./new-chart.ts";
import { drawingChange } from "./new-drawing.ts";
import { boxFacts, centredDown, newLink, pieceKey } from "./new-piece.ts";
import { newShape } from "./new-shape.ts";
import { tableColours, tableFacts } from "./new-table.ts";
import type { ShapeLooks } from "./shape-looks.ts";
import { clausesOf, strayWords } from "./stray.ts";
import { FIELD_WHY, typesNumber } from "./typed-field.ts";

/** Where the blocks go: a slide's anchor, or a new slide's file whose anchor the slide's add gives. */
export interface BlockCtx {
  readonly file: string;
  readonly slide: string;
  /** The new slide's file the slide anchor stands for, or null on a slide that exists. */
  readonly after: string | null;
  /** What deck.md says is behind a text piece with no fill of its own, which a new line's fill is told from. */
  readonly behind: string | null;
  /** The pieces on the slide's lines, new ones among them, which a new connector joins. */
  readonly pieces: readonly PieceNode[];
  /** What a new shape takes of its look, where its line does not say: from the slide's pieces, by name, and the deck's. */
  readonly names?: ReadonlyMap<string, string>;
  readonly looks?: ShapeLooks;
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
/** Words for a part of a card that its keys name otherwise. */
const MEANT: Readonly<Record<string, string>> = {
  when: "label",
  date: "label",
  title: "heading",
  value: "stat",
  figure: "stat",
  body: "text",
  description: "text",
};
/** The keys whose words a card draws as its paragraphs. */
const WORDS: readonly string[] = ["label", "heading", "stat", "text"];

/** Every line of these blocks: each one's own line and the lines under it. */
export const blockLines = (bs: readonly PieceNode[]): number[] =>
  bs.flatMap((b) => Array.from({ length: b.last - b.line + 1 }, (_, i) => b.line + i));

type Shape =
  | { readonly wire: Record<string, unknown> }
  | { readonly why: string; readonly line: number };

/**
 * One composed piece in deck.shapes' wire form, or why it cannot be, at the line that says it. Its words are read as
 * every line's are: ⍽ a no-break space, ↵ a line break, ⇥ a tab.
 */
function shapeOf(it: ItemNode): Shape {
  if (it.fields.length === 0)
    return {
      why: "a `-` with nothing under it: write the card's words, as `- heading: Words`, or delete the line",
      line: it.line,
    };
  const out: Record<string, unknown> = {};
  for (const k of KEYS) {
    const v = field(it, k);
    if (v !== undefined) out[k] = plainOf(v);
  }
  const texts = it.fields.filter((f) => f.key === "text").map((f) => plainOf(f.value));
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
    const b = barOf(plainOf(bar.value));
    if (b === null)
      return {
        why: `bar: ${q(bar.value)} is not values: write \`bar: 3 Now · 5 Target\` or \`bar: 42 of 120\``,
        line: bar.line,
      };
    out.bar = b;
  }
  const unknown = it.fields.find((f) => !["text", "bar", ...KEYS].includes(f.key));
  const meant = MEANT[unknown?.key ?? ""];
  if (unknown !== undefined)
    return {
      why: `\`${unknown.key}:\` is not a piece's key: ${meant === undefined ? "" : `write \`${meant}: ${unknown.value}\`; or `}use label, stat, heading, text, icon, number, badge, chip, tone or bar`,
      line: unknown.line,
    };
  return { wire: out };
}

const PIECES_TAKE =
  "it takes `row`, `column`, `grid 3` or `timeline`, `join arrow`, `share 2`, `beside` and `title Words`, a heading over them; a piece's own words go on its `- ` item under the line";

type Part = { readonly part: Record<string, unknown> } | { readonly why: string };

/** A pieces block's options, `pieces · timeline · join arrow · grid 3 · share 2 · title Words`, or why its line has another. */
function partOf(p: PieceNode): Part {
  const words = strayWords(p, "pieces");
  if (words !== null) return { why: words };
  const part: Record<string, unknown> = {};
  for (const o of clausesOf(p)) {
    const grid = /^grid(?: (\d+))?$/u.exec(o);
    if (grid !== null) {
      part.arrange = "grid";
      if (grid[1] !== undefined) part.columns = Number(grid[1]);
    } else if (o === "row" || o === "column" || o === "timeline") part.arrange = o;
    else if (o === "join arrow") part.join = "arrow";
    else if (o.startsWith("join ")) part.join = o.slice(5).split(/\s+/u);
    else if (/^share \d+(?:\.\d+)?$/u.test(o)) part.share = Number(o.slice(6));
    else if (o.startsWith("title ")) part.title = plainOf(o.slice(6));
    else if (o !== "beside" && !isMeasured(o))
      return { why: `${q(o)} is no fact a new pieces line takes: ${PIECES_TAKE}` };
  }
  return { part };
}

/** Why a pieces block with no item under its line is not written. */
const NO_ITEMS =
  "no item under this pieces block: write each piece as a `- ` item on the lines right under it, as `- heading: Words`";

/** Why a block marked `beside` with no new block above it in its run is not written. */
const BESIDE_NOTHING =
  "`· beside` puts a block beside the new pieces block written right above it, and there is none: drop `· beside` to draw it under the slide's pieces, or delete the lines of the pieces it goes beside and write them again as a pieces block right above it";

/**
 * What puts a new table or pieces whose line says `y middle` there once its add has made it: its rows or its words may
 * give it another height than the line asks. Nothing for any other line.
 */
const downToMiddle = (c: BlockCtx, p: PieceNode, at: Change["at"]): Change[] =>
  p.box?.centred?.y === true
    ? [centredDown({ ...c, line: p.line, key: pieceKey(c.file, p.line) }, at)]
    : [];

const isBeside = (b: PieceNode): boolean =>
  b.facts.includes("beside") || /\bbeside\b/u.test(b.label);

/**
 * Consecutive pieces blocks as one deck.shapes op each run that goes in one area: the slide's, or the box the run's
 * first block gives, which the blocks beside it share.
 */
export function shapesOps(
  c: BlockCtx,
  blocks: readonly PieceNode[],
  problems: Problem[],
): Change[] {
  const runs: PieceNode[][] = [];
  for (const b of blocks) {
    const run = runs.at(-1);
    const apart = b.box !== null || (run?.[0]?.box != null && !isBeside(b));
    if (run === undefined || apart) runs.push([b]);
    else run.push(b);
  }
  return runs.flatMap((run) => {
    const [add, first] = [shapesOp(c, run, problems), run[0]];
    if (add === null || first === undefined) return [];
    return [{ ...add, makes: pieceKey(c.file, first.line) }, ...downToMiddle(c, first, add.at)];
  });
}

/** One run of pieces blocks: each block a row, a block marked `beside` a part of the row above. */
function shapesOp(
  c: BlockCtx,
  blocks: readonly PieceNode[],
  problems: Problem[],
): Change | null {
  const rows: { parts: Record<string, unknown>[] }[] = [];
  // A block not written keeps all its lines, and those of the blocks it goes with.
  const lines = blockLines(blocks);
  for (const b of blocks) {
    const beside = isBeside(b);
    const own: Part =
      b.items.length === 0
        ? { why: NO_ITEMS }
        : beside && rows.length === 0
          ? { why: BESIDE_NOTHING }
          : partOf(b);
    if ("why" in own) {
      problems.push({ at: { file: c.file, line: b.line, lines }, why: own.why });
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
    const part = { ...own.part, shapes };
    const last = rows.at(-1);
    if (beside && last !== undefined) last.parts.push(part);
    else rows.push({ parts: [part] });
  }
  if (rows.length === 0) return null;
  const count = blocks.reduce((n, b) => n + b.items.length, 0);
  const at = blocks[0] === undefined ? null : boxOf(blocks[0]);
  const where = acrossSaid(blocks[0]?.box ?? null);
  return change(
    { file: c.file, line: blocks[0]?.line ?? null, lines },
    `${count} ${count === 1 ? "piece" : "pieces"} composed${where === "" ? " on the slide" : where}`,
    "deck.shapes",
    { add: c.slide, rows, ...(at === null ? {} : { at }) },
    [c.slide],
    c.slide,
    c.after,
  );
}

/** The size a line's `text N pt` names, in points; undefined where it names none a save writes. */
function sizeOf(p: PieceNode): number | undefined {
  const fact = p.facts.find((f) => /^text \d/u.test(f));
  const pt = fact === undefined ? undefined : TEXT_SIZE.exec(fact)?.[1];
  return pt === undefined ? undefined : Number(pt);
}

const boxOf = (p: PieceNode): Record<string, number> | null =>
  p.box === null ? null : { x: p.box.x, y: p.box.y, w: p.box.w, h: p.box.h };

/** One new block that is not a pieces block: a text box, a table or a chart, and what its add takes once made. */
export function blockChanges(c: BlockCtx, p: PieceNode, problems: Problem[]): Change[] {
  const at = { file: c.file, line: p.line, lines: blockLines([p]) };
  const box = boxOf(p);
  if (p.kind === "text box") {
    if (box === null) {
      problems.push({
        at,
        why: "a new text box gives its box: `text box · x 1.00 y 6.40 w 11.00 h 0.50: words`",
      });
      return [];
    }
    if (typesNumber(p, null)) {
      problems.push({ at, why: FIELD_WHY });
      return [];
    }
    const key = pieceKey(c.file, p.line);
    const lead = p.text === null ? null : typedBullet(p.text);
    const lines = [
      ...(lead === null ? [] : [{ text: lead.words, ...(lead.bullet ? { bullet: BULLET } : {}) }]),
      ...p.paras.map((x) => ({
        text: x.text,
        ...(x.level > 1 ? { level: x.level } : {}),
        ...(x.bulleted === true ? { bullet: BULLET } : {}),
      })),
    ];
    const pt = sizeOf(p);
    const add = change(
      at,
      `a text box added${centredSaid(p.box)}: ${q(lines.map((x) => x.text).join(" / "))}`,
      "doc.insert",
      {
        anchor: c.slide,
        where: "end",
        blocks: lines,
        box: pt === undefined ? box : { ...box, wordsPt: pt },
      },
      [c.slide],
      c.slide,
      c.after,
    );
    const facts = boxFacts({ ...c, line: p.line, key, lines: at.lines }, p, c.behind, problems);
    return facts === null ? [] : [{ ...add, makes: key }, ...facts];
  }
  if (p.kind === "table") {
    const rows = p.rows.map((r) => r.cells.map((x) => x.text));
    if (rows.length === 0) {
      problems.push({ at, why: "a new table gives its rows under its line: `| Name | Cost |`" });
      return [];
    }
    const alt = p.alt === null || p.alt.text === "" ? {} : { alt: plainOf(p.alt.text) };
    const facts = tableFacts(at, p, problems);
    if (facts === null) return [];
    const key = pieceKey(c.file, p.line);
    const colours = tableColours({ ...c, line: p.line, key }, at, p, problems);
    if (colours === null) return [];
    return [
      {
        ...change(
          at,
          `a table of ${rows.length} rows added${facts.size === undefined ? "" : ` at ${facts.size} pt`}${acrossSaid(p.box)}`,
          "deck.table",
          {
            add: c.slide,
            rows,
            header: true,
            ...(box === null ? {} : { at: box }),
            ...facts,
            ...alt,
          },
          [c.slide],
          c.slide,
          c.after,
        ),
        makes: key,
      },
      ...colours,
      ...downToMiddle(c, p, at),
    ];
  }
  if (p.kind === "shape") return newShape(c, at, p, problems);
  if (p.kind === "arrow") return newArrow(c, p, at, problems);
  if (p.kind === "chart") return newChart(c, at, p, box, problems);
  if (p.kind === "picture") return pictureChange(c, p, box, problems);
  if (p.kind === "drawing") return drawingChange(c, at, p, problems);
  problems.push({
    at,
    why: p.label.startsWith("- ")
      ? "a piece's `- ` item goes right under its pieces block's line: write `pieces · row`, and on the next line `- heading: Words`"
      : /^\|.*\|$/u.test(p.label)
        ? `${q(p.label)} is a table's row with no table above it: a row goes under its table's line, two spaces in, and a new table starts with a \`table\` line`
        : `${q(p.label)} is no form a slide takes here: a new piece is a text box, a table, a chart, a picture, a drawing or pieces (the guide's forms)`,
  });
  return [];
}

/** A new picture from an image file: `picture · x … y … w … h …: <file>`, with its `alt:` under it. */
function pictureChange(
  c: BlockCtx,
  p: PieceNode,
  box: Record<string, number> | null,
  problems: Problem[],
): Change[] {
  const at = { file: c.file, line: p.line, lines: blockLines([p]) };
  const image = (p.text ?? "").trim();
  if (box === null || image === "") {
    problems.push({
      at,
      why: "a new picture gives its box and the image file, by its path from the deck's folder: `picture · x 1.00 y 2.00 w 3.00 h 2.00: photo.png`, then `alt:` under it",
    });
    return [];
  }
  const other = p.facts.find((f) => !isMeasured(f) && kindOf(f) !== "link");
  if (other !== undefined) {
    problems.push({
      at,
      why: `${q(other)} is no fact a new picture's line takes: it takes its box, \`link https://…\` and, after a colon, the image file by its path from the deck's folder`,
    });
    return [];
  }
  const alt = plainOf(p.alt?.text ?? "").trim();
  if (alt === "") {
    problems.push({
      at,
      why: `a new picture says what it shows, for people who cannot see it: write \`alt: \` and a description on the line under it, two spaces in, as \`  alt: The orchard in May, seen from the gate\``,
    });
    return [];
  }
  const add = change(
    at,
    `a picture added from ${image}${centredSaid(p.box)}`,
    "deck.picture",
    { slide: c.slide, image, alt, at: box },
    [c.slide],
    c.slide,
    c.after,
  );
  const key = pieceKey(c.file, p.line);
  const link = newLink({ ...c, line: p.line, key }, at, p);
  return [{ ...add, makes: key }, ...link];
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
    out.push(...shapesOps(c, run, problems));
    run = [];
  };
  for (const b of blocks) {
    if (b.kind === "pieces") run.push(b);
    else {
      flush();
      out.push(...blockChanges(c, b, problems));
    }
  }
  flush();
  return out;
}
