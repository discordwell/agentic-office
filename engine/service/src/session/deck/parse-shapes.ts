// deck.shapes' input as add_shapes ops: each shape's kind as its preset geometry, its text as paragraphs with the
// look each asks for, and its own box when it sends all of x, y, w and h. Colours stay as sent: the core resolves
// them against the slide's theme. A composed op is parse-compose.ts's rows, and a connector an op of its own.
import type {
  DeckConnectorEnd,
  DeckConnectorInput,
  DeckPointInput,
  DeckShapeInput,
  DeckShapesInput,
} from "@agentic-office/contracts";
import type {
  Box,
  ConnectEnd,
  DeckOp,
  Emu,
  NewShape,
  ShapeGeometry,
  ShapeParagraph,
  ShapeWords,
  SlidePoint,
} from "@agentic-office/types";
import { composed, rowsOf, slotsOf, wordsIn } from "./parse-compose.ts";
import { anchorOf, issue, lengthAt, need, type ParseKit } from "./parse-kit.ts";

type Op = DeckShapesInput["ops"][number];

const GEOMETRY: Readonly<Record<NonNullable<DeckShapeInput["shape"]>, ShapeGeometry>> = {
  rectangle: "rect",
  rounded: "roundRect",
  ellipse: "ellipse",
  chevron: "chevron",
  line: "line",
  arrow: "arrow",
};

function sizeOf(n: number | undefined, path: string): number | null {
  if (n === undefined) return null;
  if (n < 6 || n > 120) throw issue(path, `${n} pt`, "a text size from 6 to 120 points");
  return n;
}

const POINT = /^[•●▪◦‣]\s+(?=\S)/u;
/** A line of a shape's words; one typed with a bullet before it is a point of a list, whose bullet is drawn. */
function lineIn(text: string, path: string): ShapeWords {
  const words = text.replace(POINT, "");
  return words === text ? wordsIn(text, path) : { ...wordsIn(words, path), bullet: true };
}

function paragraphsOf(s: DeckShapeInput, path: string): ShapeParagraph[] {
  const t = s.text;
  if (t === undefined) return [];
  const items = typeof t === "string" ? t.split(/\r?\n/u) : t;
  return items.map((x, k) =>
    typeof x === "string"
      ? { ...lineIn(x, `${path}.text[${k}]`), sizePt: null, bold: null, color: null }
      : {
          ...lineIn(x.text, `${path}.text[${k}]`),
          sizePt: sizeOf(x.size, `${path}.text[${k}].size`),
          bold: x.bold ?? null,
          color: x.color ?? null,
        },
  );
}

function boxOf(k: ParseKit, s: DeckShapeInput, path: string): Box | null {
  const sent = [s.x, s.y, s.w, s.h].filter((v) => v !== undefined).length;
  if (sent === 0) return null;
  if (sent < 4 || s.x === undefined || s.y === undefined || s.w === undefined || s.h === undefined)
    throw issue(
      path,
      "a shape's place needs x, y, w and h together",
      "all four in inches, or none and an arrange",
    );
  return {
    x: lengthAt(k, s.x, `${path}.x`),
    y: lengthAt(k, s.y, `${path}.y`),
    w: lengthAt(k, s.w, `${path}.w`),
    h: lengthAt(k, s.h, `${path}.h`),
  };
}

function shapeOf(k: ParseKit, s: DeckShapeInput, path: string, slots: boolean): NewShape {
  return {
    geometry: GEOMETRY[s.shape ?? "rounded"],
    ...(s.preset === undefined ? {} : { preset: s.preset }),
    paragraphs: paragraphsOf(s, path),
    fill: s.fill ?? null,
    line: s.line ?? null,
    color: s.color ?? null,
    sizePt: sizeOf(s.size, `${path}.size`),
    bold: s.bold ?? null,
    align: s.align ?? null,
    box: slots ? null : boxOf(k, s, path),
    slots: slots ? slotsOf(s, path) : null,
  };
}

const areaOf = (k: ParseKit, o: Op, i: number): Box | null => {
  const at = o.at;
  return at === undefined
    ? null
    : {
        x: lengthAt(k, at.x, `ops[${i}].at.x`),
        y: lengthAt(k, at.y, `ops[${i}].at.y`),
        w: lengthAt(k, at.w, `ops[${i}].at.w`),
        h: lengthAt(k, at.h, `ops[${i}].at.h`),
      };
};

/** A composed op: its pieces in order, with their named parts, and its rows. */
function composedOp(k: ParseKit, o: Op, i: number): DeckOp {
  const f = rowsOf(o, i);
  return {
    op: "add_shapes",
    anchor: anchorOf(k, o.add),
    shapes: f.pieces.map(({ s, path }) => shapeOf(k, s, path, true)),
    arrange: null,
    columns: null,
    area: areaOf(k, o, i),
    gap: o.gap === undefined ? null : lengthAt(k, o.gap, `ops[${i}].gap`),
    height: null,
    group: o.group ?? null,
    rows: f.rows,
  };
}

/** Each shape's height in a row, column or grid, or why it is refused. */
function heightOf(k: ParseKit, o: Op, i: number): Emu | null {
  if (o.height === undefined) return null;
  const path = `ops[${i}].height`;
  if (o.arrange === undefined || o.arrange === "timeline")
    throw issue(
      path,
      o.arrange === undefined ? "a height with no arrange" : "a height for a timeline",
      'arrange "row", "column" or "grid" with it, or each shape\'s own h',
    );
  const h = lengthAt(k, o.height, path);
  if (h < 91_440) throw issue(path, `${o.height}`, "a height of 0.1 in or more");
  return h;
}

/** A drawing: its SVG and the alt text it needs, with none of the fields that lay shapes out. */
function drawingOp(k: ParseKit, o: Op, i: number, svg: string): DeckOp {
  const other = (["shapes", "rows", "parts", "arrange", "columns", "join", "gap", "height"] as const).find((f) => o[f] !== undefined);
  if (other !== undefined)
    throw issue(`ops[${i}].${other}`, "beside an svg", "a drawing takes `add`, `at`, `svg`, `alt` and `group`");
  const alt = need(o.alt, `ops[${i}].alt`, "a description of the drawing for people who cannot see it");
  return { op: "add_drawing", anchor: anchorOf(k, o.add), svg, alt, name: o.group ?? null, area: areaOf(k, o, i) };
}

function shapesOp(k: ParseKit, o: Op, i: number): DeckOp {
  if (o.svg !== undefined) return drawingOp(k, o, i, o.svg);
  if (composed(o)) return composedOp(k, o, i);
  const shapes = o.shapes ?? [];
  if (shapes.length === 0 || shapes.length > 30)
    throw issue(`ops[${i}].shapes`, `${shapes.length} shapes`, "1 to 30 shapes");
  if (o.columns !== undefined && (o.columns < 1 || o.columns > 12))
    throw issue(`ops[${i}].columns`, `${o.columns} columns`, "1 to 12 columns, with arrange grid");
  const height = heightOf(k, o, i);
  return {
    op: "add_shapes",
    anchor: anchorOf(k, o.add),
    shapes: shapes.map((s, j) => shapeOf(k, s, `ops[${i}].shapes[${j}]`, false)),
    arrange: o.arrange ?? null,
    columns: o.columns ?? null,
    area: areaOf(k, o, i),
    gap: o.gap === undefined ? null : lengthAt(k, o.gap, `ops[${i}].gap`),
    height,
    group: o.group ?? null,
    rows: null,
  };
}

/** A connector between two pieces, or one that stands led to others; its line's width from a quarter point to 6 pt. */
function connectOp(k: ParseKit, slide: string, c: DeckConnectorInput, i: number): DeckOp {
  const end = (e: DeckConnectorEnd | undefined): ConnectEnd | null =>
    e === undefined ? null : { anchor: anchorOf(k, e.anchor), side: e.side ?? null };
  const path = `ops[${i}].connector`;
  if (c.width !== undefined && (c.width < 0.25 || c.width > 6))
    throw issue(`${path}.width`, `${c.width} pt`, "a line from 0.25 to 6 points wide");
  if (c.points !== undefined && (c.from !== undefined || c.to !== undefined))
    throw issue(`${path}.points`, "beside an end that joins a piece", "from and to, the two pieces it joins, or the two points alone");
  if (c.of === undefined && c.points === undefined && (c.from === undefined || c.to === undefined))
    throw issue(path, "a new connector with one end", "from and to, the two pieces it joins");
  const point = (p: DeckPointInput, name: string): SlidePoint => ({
    x: lengthAt(k, p.x, `${path}.points.${name}.x`),
    y: lengthAt(k, p.y, `${path}.points.${name}.y`),
  });
  return {
    op: "connect",
    slide: anchorOf(k, slide),
    connector: c.of === undefined ? null : { anchor: anchorOf(k, c.of.anchor), expect: c.of.expect },
    from: end(c.from),
    to: end(c.to),
    ...(c.points === undefined ? {} : { points: { from: point(c.points.from, "from"), to: point(c.points.to, "to") } }),
    run: c.run ?? null,
    heads: c.heads === undefined ? null : { from: c.heads === "both", to: c.heads !== "none" },
    color: c.color ?? null,
    widthPt: c.width ?? null,
    dash: c.dash ?? null,
    text: c.text ?? null,
  };
}

export const shapeOps = (k: ParseKit, input: DeckShapesInput): DeckOp[] =>
  input.ops.map((o, i) =>
    o.connector === undefined ? shapesOp(k, o, i) : connectOp(k, o.add, o.connector, i),
  );
