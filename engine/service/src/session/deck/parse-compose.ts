// deck.shapes' composed form as add_shapes' rows: `rows`, `parts`, or `shapes` with named parts or a `join`, flattened
// into the op's shapes in order, each part naming how many it takes. A composed piece is placed by its part, so it
// sends no x, y, w or h; its named parts become PieceSlots. A part holds pieces, or a table or a chart in their place.
import type {
  DeckBarInput,
  DeckPartInput,
  DeckRowInput,
  DeckShapeInput,
  DeckShapesInput,
} from "@agentic-office/contracts";
import type {
  PartTable,
  PieceBar,
  PieceJoin,
  PieceSlots,
  ShapePart,
  ShapeRow,
  ShapeWords,
} from "@agentic-office/types";
import { writtenOf } from "@agentic-office/contracts/marks";
import { issue, Refusal } from "./parse-kit.ts";

type Op = DeckShapesInput["ops"][number];

const SLOTS = [
  "label",
  "heading",
  "stat",
  "icon",
  "number",
  "badge",
  "chip",
  "tone",
  "bar",
] as const;
/** The most pieces one composed op lays out. */
export const MOST_PIECES = 40;

/**
 * True when the op asks for the composed layout: rows, parts, a join, a piece with a named part, or a timeline, whose
 * dates break unevenly when placed any other way.
 */
export function composed(o: Op): boolean {
  const pieces = [...(o.shapes ?? []), ...(o.parts ?? []).flatMap((p) => p.shapes ?? [])];
  return (
    o.rows !== undefined ||
    o.parts !== undefined ||
    o.join !== undefined ||
    o.arrange === "timeline" ||
    pieces.some((s) => SLOTS.some((k) => s[k] !== undefined))
  );
}

/** A new shape's words in the one notation: their marks as spans, ↵ a line break and ⇥ a tab; or the refusal of a mark left open or a link. */
export function wordsIn(text: string, path: string): ShapeWords {
  const r = writtenOf(text, path);
  if (!r.ok) throw new Refusal({ code: "invalid_input", issues: [r.issue] });
  const { marks, links } = r.value;
  if (links.length > 0)
    throw issue(path, "a link in a new shape's words", "the words alone; the link goes on them once the shape stands");
  const words = r.value.text.replaceAll("⇥", "\t").replaceAll("\n", "↵");
  return marks.length === 0 ? { text: words } : { text: words, marks };
}

const wordsOr = (text: string | undefined, path: string): ShapeWords | null =>
  text === undefined ? null : wordsIn(text, path);

function barOf(b: DeckBarInput | undefined, path: string): PieceBar | null {
  if (b === undefined) return null;
  if (b.values.length === 0 || b.values.length > 6 || b.values.some((v) => !(v >= 0)))
    throw issue(`${path}.values`, `${b.values.length} values`, "one to six values of 0 or more");
  if (b.of !== undefined && !(b.of > 0 && b.of >= Math.max(...b.values)))
    throw issue(`${path}.of`, `${b.of}`, "a whole above 0 and at least the largest value");
  return { values: b.values, of: b.of ?? null, labels: (b.labels ?? []).map((l, k) => wordsIn(l, `${path}.labels[${k}]`)) };
}

/** The order its words are drawn in, or the refusal of one that names words it does not send. */
function orderOf(s: DeckShapeInput, path: string): PieceSlots["order"] {
  const order = s.order ?? [];
  const t = s.text ?? [];
  const texts = typeof t === "string" ? t.split(/\r?\n/u).length : t.length;
  for (const part of ["label", "heading", "stat"] as const) {
    const n = order.filter((x) => x === part).length;
    const sent = s[part] !== undefined;
    if (n > (sent ? 1 : 0))
      throw issue(
        `${path}.order`,
        `${part} ${n} times`,
        sent ? `${part} once` : `no ${part}: it sends none`,
      );
  }
  const n = order.filter((x) => x === "text").length;
  if (n > texts)
    throw issue(
      `${path}.order`,
      `text ${n} times`,
      `text at most once a text paragraph (${texts})`,
    );
  return order;
}

/** A composed piece's named parts, or the refusal of a place it sends. */
export function slotsOf(s: DeckShapeInput, path: string): PieceSlots {
  const placed = [s.x, s.y, s.w, s.h].some((v) => v !== undefined);
  if (placed) throw issue(path, "x, y, w or h on a composed piece", "none: its part places it");
  return {
    order: orderOf(s, path),
    label: wordsOr(s.label, `${path}.label`),
    heading: wordsOr(s.heading, `${path}.heading`),
    stat: wordsOr(s.stat, `${path}.stat`),
    icon: s.icon ?? null,
    number: s.number === undefined ? null : String(s.number),
    badge: wordsOr(s.badge, `${path}.badge`),
    chip: wordsOr(s.chip, `${path}.chip`),
    tone: s.tone ?? null,
    bar: barOf(s.bar, `${path}.bar`),
  };
}

function joinOf(j: DeckPartInput["join"], n: number, path: string): PieceJoin | null {
  if (j === undefined) return null;
  if (j !== "arrow" && j.length !== n - 1)
    throw issue(path, `${j.length} joins for ${n} pieces`, `${n - 1}: one between each two pieces`);
  if (j !== "arrow" && j.some((x) => x.length === 0 || x.length > 3))
    throw issue(
      path,
      "a join of no or many characters",
      'one to three characters, such as "+", "=" or "−"',
    );
  return j;
}

interface Flat {
  readonly rows: ShapeRow[];
  readonly pieces: { readonly s: DeckShapeInput; readonly path: string }[];
}

/** A part's table: two rows or more, every row as long as the header, two columns or more. */
function tableOf(p: DeckPartInput, path: string): PartTable | null {
  const rows = p.table;
  if (rows === undefined) {
    if (p.emphasis !== undefined || p.badge !== undefined)
      throw issue(`${path}.emphasis`, "an emphasis with no table", "a table, or no emphasis");
    return null;
  }
  const n = rows[0]?.length ?? 0;
  if (rows.length < 2 || n < 2 || rows.some((r) => r.length !== n))
    throw issue(
      `${path}.table`,
      `${rows.length} rows of ${rows.map((r) => r.length).join(", ")} cells`,
      "a header row and one row or more, each with the header's cells, two or more",
    );
  return { rows, emphasis: p.emphasis ?? null, badge: p.badge ?? null };
}

function partOf(f: Flat, p: DeckPartInput, path: string): ShapePart {
  if (p.columns !== undefined && (p.columns < 1 || p.columns > 12))
    throw issue(`${path}.columns`, `${p.columns} columns`, "1 to 12 columns, with arrange grid");
  if (p.share !== undefined && !(p.share > 0))
    throw issue(`${path}.share`, `${p.share}`, "a share above 0");
  const held = [p.shapes, p.table, p.chart].filter((x) => x !== undefined).length;
  if (held !== 1)
    throw issue(
      path,
      held === 0 ? "no shapes" : "more than one of shapes, table and chart",
      "one of them",
    );
  const shapes = p.shapes ?? [];
  shapes.forEach((s, j) => f.pieces.push({ s, path: `${path}.shapes[${j}]` }));
  return {
    share: p.share ?? null,
    title: wordsOr(p.title, `${path}.title`),
    arrange: p.arrange ?? null,
    columns: p.columns ?? null,
    join: joinOf(p.join, shapes.length, `${path}.join`),
    count: shapes.length,
    table: tableOf(p, path),
    chart: p.chart ?? null,
  };
}

function rowOf(f: Flat, r: DeckRowInput, path: string): ShapeRow {
  if (r.share !== undefined && !(r.share > 0))
    throw issue(`${path}.share`, `${r.share}`, "a share above 0");
  const own = r.shapes !== undefined || r.table !== undefined || r.chart !== undefined;
  if ((r.parts === undefined) !== own)
    throw issue(
      path,
      r.parts === undefined ? "no parts and no shapes" : "both parts and shapes",
      "parts, or shapes, a table or a chart",
    );
  const parts =
    r.parts === undefined
      ? [partOf(f, r, path)]
      : r.parts.map((p, k) => partOf(f, p, `${path}.parts[${k}]`));
  return { share: r.share ?? null, title: r.parts === undefined ? null : wordsOr(r.title, `${path}.title`), parts };
}

/** The op's rows and its pieces in order, each with its path, or the refusal. */
export function rowsOf(o: Op, i: number): Flat {
  const f: Flat = { rows: [], pieces: [] };
  const at = `ops[${i}]`;
  const sent = [o.rows, o.parts, o.shapes].filter((x) => x !== undefined).length;
  if (sent !== 1)
    throw issue(
      at,
      sent === 0 ? "no shapes" : "more than one of rows, parts and shapes",
      "one of rows, parts or shapes",
    );
  if (o.height !== undefined)
    throw issue(`${at}.height`, "a height on a composed op", "none: the pieces fill their part");
  if (o.rows !== undefined) o.rows.forEach((r, k) => f.rows.push(rowOf(f, r, `${at}.rows[${k}]`)));
  else if (o.parts !== undefined) f.rows.push(rowOf(f, { parts: o.parts }, at));
  else {
    const one: DeckRowInput = {
      shapes: o.shapes ?? [],
      ...(o.arrange === undefined ? {} : { arrange: o.arrange }),
      ...(o.columns === undefined ? {} : { columns: o.columns }),
      ...(o.join === undefined ? {} : { join: o.join }),
    };
    f.rows.push(rowOf(f, one, at));
  }
  const frames = f.rows.some((r) => r.parts.some((p) => p.table !== null || p.chart !== null));
  if ((f.pieces.length === 0 && !frames) || f.pieces.length > MOST_PIECES)
    throw issue(
      at,
      `${f.pieces.length} pieces`,
      `1 to ${MOST_PIECES} pieces, or a table or a chart`,
    );
  return f;
}
