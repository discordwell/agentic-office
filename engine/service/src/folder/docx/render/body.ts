// The body as units of lines: a text block with its `more` and ↳ lines, a whole table, or one fixed line. A unit is
// never cut across files. Each unit records where every block it shows sits, so the base map gives each anchor its
// line, and a row its cells' anchors by grid place.
import type {
  OpaqueBlock,
  ProjectedBlock,
  RowBlock,
  SectionMark,
  TableBlock,
  TextBlock,
} from "@agentic-office/contracts";
import type { LineFaces } from "@agentic-office/contracts/folder";
import type { AnchorId, RevisionKey } from "@agentic-office/types";
import { TOKENS } from "@agentic-office/contracts/marks";
import type { Steps } from "@agentic-office/contracts/turns";
import { joined, keptWith } from "../../../core/kept.ts";
import { endAttach, fixedAttach, rowAttach, rowKeys, textAttach } from "./attach.ts";
import { ownWords } from "./faces.ts";
import { END_LINE } from "../parse/line.ts";
import {
  anchoredLines,
  blockContent,
  fixedContent,
  INDENT,
  rowContent,
  type LineContext,
} from "./lines.ts";
import type { Stretch } from "./stretch.ts";

export interface Placed {
  readonly anchor: AnchorId;
  /** The line of the unit that shows it, from 0. */
  readonly offset: number;
  readonly block: ProjectedBlock;
  readonly cells: readonly (readonly AnchorId[])[] | null;
}
export interface Unit {
  readonly lines: string[];
  readonly placed: Placed[];
  /** A heading line's level and its words as README.md names it. */
  readonly heading: {
    readonly level: number;
    readonly title: string;
    readonly words: string;
  } | null;
  readonly table: boolean;
}

/**
 * The tables in a cell of a table of the body's own, or of a header's or footer's, and their rows: each has a line of
 * its own, indented under the row whose cell holds it, its rows' lines after it. A table in one of their cells stays a
 * part of its row's line.
 */
export function nestedTables(blocks: readonly ProjectedBlock[]): Set<AnchorId> {
  const tables = new Set(blocks.flatMap((b) => (b.kind === "table" ? [b.anchor] : [])));
  const inCells = new Set(
    blocks.flatMap((b) => (b.kind === "row" ? b.cells.flat().filter((a) => tables.has(a)) : [])),
  );
  const out = new Set<AnchorId>();
  for (const b of blocks)
    if (b.kind === "row" && !inCells.has(b.table))
      for (const a of b.cells.flat()) if (tables.has(a)) out.add(a);
  for (const b of blocks) if (b.kind === "row" && out.has(b.table)) out.add(b.anchor);
  return out;
}

/**
 * Every block a row line shows or holds, row by row: its cells' blocks and, in a table in a cell, all of that table's;
 * but a table `nested` names, and its rows, have lines of their own.
 */
export function enclosed(
  blocks: readonly ProjectedBlock[],
  nested: ReadonlySet<AnchorId>,
): Map<AnchorId, AnchorId> {
  const rowsOf = new Map<AnchorId, RowBlock[]>();
  for (const b of blocks)
    if (b.kind === "row") rowsOf.set(b.table, [...(rowsOf.get(b.table) ?? []), b]);
  const out = new Map<AnchorId, AnchorId>();
  const hold = (row: RowBlock, line: AnchorId): void => {
    for (const a of row.cells.flat()) {
      if (nested.has(a)) continue;
      out.set(a, line);
      for (const inner of rowsOf.get(a) ?? []) {
        out.set(inner.anchor, line);
        hold(inner, line);
      }
    }
  };
  for (const b of blocks) if (b.kind === "row" && !out.has(b.anchor)) hold(b, b.anchor);
  return out;
}

function headingOf(b: TextBlock): Unit["heading"] {
  if (b.kind !== "heading") return null;
  const label = b.list?.label ?? null;
  const words = b.text.replace(TOKENS, "").trim();
  return {
    level: b.headingLevel ?? 1,
    title: label === null ? b.text : `${label} ${b.text}`,
    words,
  };
}

/** What one stretch of the body's blocks makes: the rows of a table that began before it, and its units. */
interface Cut {
  readonly rows: Unit | null;
  readonly units: readonly Unit[];
}
const cutBy = keptWith<Cut>();
const wholeBy = keptWith<Unit>();

/** Every change the rows of a stretch list, and those its texts have. */
const rowKeysBy = keptWith<readonly RevisionKey[]>();
const textKeysBy = keptWith<readonly RevisionKey[]>();

/** A stretch of the body with what its lines need of the rest of it. */
export interface Beside {
  readonly stretch: Stretch;
  /** The faces its lines show, by the lines they were read of. */
  readonly faces: readonly ReadonlyMap<AnchorId, LineFaces>[];
}

/** The body's blocks as units, in order. */
export function* bodyUnits(body: readonly Beside[], ctx: LineContext): Steps<Unit[]> {
  const listed = new Set(body.flatMap(({ stretch: { blocks } }) => rowKeysBy(blocks, [], () => [...rowKeys(blocks)])));
  const defaults = JSON.stringify([[...ctx.defaults], [...(ctx.cellDefaults ?? [])]]);
  const units: Unit[] = [];
  let going: Unit[] = [];
  const end = (): void => {
    const [head, ...rows] = going;
    if (head !== undefined && rows.length > 0) units.splice(-1, 1, wholeBy(head, rows, () => withRows(head, rows)));
  };
  for (const { stretch, faces } of body) {
    yield;
    const { blocks } = stretch;
    const own = textKeysBy(blocks, [], () => blocks.flatMap((b) => ("text" in b ? b.pending.map((p) => p.key) : [])));
    const sections = blocks.flatMap((b) => (b.kind === "section_mark" ? [JSON.stringify(ctx.sections?.marks.get(b.anchor))] : []));
    const by = [ctx.faces === undefined, defaults, own.filter((k) => listed.has(k)).join(), ...sections, ...faces];
    const cut = cutBy(stretch, by, () => cutOf(blocks, lineContext(stretch, faces, ctx), listed));
    if (cut.rows !== null) going.push(cut.rows);
    if (cut.units.length === 0) continue;
    end();
    for (const u of cut.units) units.push(u);
    const last = cut.units.at(-1);
    going = last?.table === true ? [last] : [];
  }
  end();
  return [...units, ...endUnits(ctx)];
}

/** The context of a stretch's lines: what it and the lines' faces say of them. */
const lineContext = (s: Stretch, faces: Beside["faces"], ctx: LineContext): LineContext => ({
  styleMarks: s.styleMarks,
  defaults: ctx.defaults,
  byAnchor: new Map(s.blocks.map((b) => [b.anchor, b])),
  tableLooks: s.tableLooks,
  rowHeights: s.rowHeights,
  nested: nestedTables(s.blocks),
  ...(ctx.sections === undefined ? {} : { sections: ctx.sections }),
  ...(ctx.faces === undefined
    ? {}
    : { faces: joined(faces), paraLooks: s.paraLooks, cellFills: s.cellFills, cellDefaults: ctx.cellDefaults ?? new Map() }),
});

/** A table's unit with the rows that later stretches hold of it. */
function withRows(head: Unit, rows: readonly Unit[]): Unit {
  const [lines, placed] = [[...head.lines], [...head.placed]];
  for (const r of rows) {
    const at = lines.length;
    for (const p of r.placed) placed.push({ ...p, offset: p.offset + at });
    for (const l of r.lines) lines.push(l);
  }
  return { ...head, lines, placed };
}

/** A stretch's blocks as units, in order. */
function cutOf(body: readonly ProjectedBlock[], ctx: LineContext, listed: ReadonlySet<RevisionKey>): Cut {
  const nested = ctx.nested ?? new Set<AnchorId>();
  const inRow = enclosed(body, nested);
  const units: Unit[] = [];
  const rows: Unit | null = body[0]?.kind === "row" ? { lines: [], placed: [], heading: null, table: true } : null;
  let table = rows;
  for (const b of body) {
    const line = inRow.get(b.anchor);
    if (line !== undefined) {
      const holder = table?.placed.findLast((p) => p.anchor === line);
      table?.placed.push({ anchor: b.anchor, offset: holder?.offset ?? 0, block: b, cells: null });
      continue;
    }
    const indent = nested.has(b.anchor) ? INDENT : "";
    if (b.kind === "row" && table !== null) {
      const { content, cells } = rowContent(b, ctx);
      table.placed.push({ anchor: b.anchor, offset: table.lines.length, block: b, cells });
      table.lines.push(
        ...anchoredLines(b.anchor, content, indent),
        ...rowAttach(b, ctx.byAnchor, listed),
      );
      continue;
    }
    if (b.kind === "table" && table !== null && indent !== "") {
      table.placed.push({ anchor: b.anchor, offset: table.lines.length, block: b, cells: null });
      table.lines.push(`{${b.anchor}} ${indent}${tableHead(b, ctx)}`, ...fixedAttach(b));
      continue;
    }
    table = null;
    if (b.kind === "table") {
      table = {
        lines: [`{${b.anchor}} ${tableHead(b, ctx)}`, ...fixedAttach(b)],
        placed: [],
        heading: null,
        table: true,
      };
      table.placed.push({ anchor: b.anchor, offset: 0, block: b, cells: null });
      units.push(table);
    } else if ("text" in b) {
      const lines = [...anchoredLines(b.anchor, blockContent(b, ctx)), ...textAttach(b, listed)];
      units.push({
        lines,
        placed: [{ anchor: b.anchor, offset: 0, block: b, cells: null }],
        heading: headingOf(b),
        table: false,
      });
    } else if (b.kind === "opaque" || b.kind === "section_mark") {
      units.push({
        lines: [fixedLine(b, ctx), ...fixedAttach(b)],
        placed: [{ anchor: b.anchor, offset: 0, block: b, cells: null }],
        heading: null,
        table: false,
      });
    }
  }
  return { rows, units };
}

/** A table's line after its anchor: its look words in [ ], then its ⟦table · …⟧. */
function tableHead(b: TableBlock, ctx: LineContext): string {
  const faces = ctx.faces?.get(b.anchor);
  const look = [...(ctx.tableLooks?.get(b.anchor) ?? []), ...(faces ? ownWords(faces) : [])];
  return `${look.length === 0 ? "" : `[${look.join(" · ")}] `}${fixedContent(b)}`;
}

/** An object's or a section break's line: a break's with its section's page setup in [ ] (sections.ts). */
function fixedLine(b: OpaqueBlock | SectionMark, ctx: LineContext): string {
  const section = b.kind === "section_mark" ? ctx.sections?.marks.get(b.anchor) : undefined;
  return section === undefined
    ? `{${b.anchor}} ${fixedContent(b)}`
    : `{${b.anchor}} [${section.words.join(" · ")}] ⟦section break · ${section.start}⟧`;
}

/** The last section ends with the body: its page setup goes on a line that holds no block, its changes under it. */
function endUnits(ctx: LineContext): Unit[] {
  const last = ctx.sections?.last;
  const lines = [
    ...(last === undefined ? [] : [`[${last.words.join(" · ")}] ${END_LINE}`]),
    ...endAttach(ctx.end ?? [], ctx.many ?? []),
  ];
  return lines.length === 0 ? [] : [{ lines, placed: [], heading: null, table: false }];
}
