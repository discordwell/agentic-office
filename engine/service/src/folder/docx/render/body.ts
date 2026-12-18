// The body as units of lines: a text block with its `more` and ↳ lines, a whole table, or one fixed line. A unit is
// never cut across files. Each unit records where every block it shows sits, so the base map gives each anchor its
// line, and a row its cells' anchors by grid place.
import type {
  OpaqueBlock,
  ProjectedBlock,
  RowBlock,
  SectionMark,
  TextBlock,
} from "@agentic-office/contracts";
import type { AnchorId } from "@agentic-office/types";
import { rowAttach, rowKeys, textAttach } from "./attach.ts";
import { ownWords } from "./faces.ts";
import { END_LINE } from "../parse/line.ts";
import {
  anchoredLines,
  blockContent,
  fixedContent,
  markerKey,
  rowContent,
  type LineContext,
} from "./lines.ts";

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

/** The style most of the body's table cell paragraphs of each marker key have: it needs no tag in a cell. */
export const cellDefaults = (blocks: readonly ProjectedBlock[]): Map<string, string> =>
  markerDefaults(blocks, true);

/** Each style's count per marker key, and the one most body lines of that key have: it needs no tag. */
export function markerDefaults(
  blocks: readonly ProjectedBlock[],
  cells = false,
): Map<string, string> {
  const counts = new Map<string, Map<string, number>>();
  for (const b of blocks) {
    if (!("text" in b) || (b.inCell !== null) !== cells || b.scope !== "body") continue;
    const key = markerKey(b);
    const per = counts.get(key) ?? new Map<string, number>();
    per.set(b.style, (per.get(b.style) ?? 0) + 1);
    counts.set(key, per);
  }
  const out = new Map<string, string>();
  for (const [key, per] of counts) {
    let best: [string, number] | null = null;
    // A tie goes to Normal, Word's own paragraph style (a new file's few lines, ao new).
    for (const entry of per)
      if (best === null || entry[1] > best[1] || (entry[1] === best[1] && entry[0] === "Normal"))
        best = entry;
    // A plain line's style is the default only when two lines share it, so a new file's one title line does not make
    // every line written after it a title.
    if (best !== null) out.set(key, key === "" && best[1] < 2 ? "Normal" : best[0]);
  }
  return out;
}

/** Every block a row line shows or holds, row by row: its cells' blocks and, in a nested table, all of that table's. */
function enclosed(blocks: readonly ProjectedBlock[]): Map<AnchorId, AnchorId> {
  const rowsOf = new Map<AnchorId, RowBlock[]>();
  for (const b of blocks)
    if (b.kind === "row") rowsOf.set(b.table, [...(rowsOf.get(b.table) ?? []), b]);
  const out = new Map<AnchorId, AnchorId>();
  const hold = (row: RowBlock, line: AnchorId): void => {
    for (const a of row.cells.flat()) {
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
  const words = b.text.replace(/⟦[^⟧]*⟧/gu, "").trim();
  return {
    level: b.headingLevel ?? 1,
    title: label === null ? b.text : `${label} ${b.text}`,
    words,
  };
}

/** The body's blocks as units, in order. */
export function bodyUnits(blocks: readonly ProjectedBlock[], ctx: LineContext): Unit[] {
  const body = blocks.filter((b) => b.scope === "body");
  const inRow = enclosed(body);
  const listed = rowKeys(body);
  const units: Unit[] = [];
  let table: Unit | null = null;
  for (const b of body) {
    const line = inRow.get(b.anchor);
    if (line !== undefined) {
      const holder = table?.placed.find((p) => p.anchor === line);
      table?.placed.push({ anchor: b.anchor, offset: holder?.offset ?? 0, block: b, cells: null });
      continue;
    }
    if (b.kind === "row" && table !== null) {
      const { content, cells } = rowContent(b, ctx);
      table.placed.push({ anchor: b.anchor, offset: table.lines.length, block: b, cells });
      table.lines.push(...anchoredLines(b.anchor, content), ...rowAttach(b, ctx.byAnchor, listed));
      continue;
    }
    table = null;
    if (b.kind === "table") {
      const faces = ctx.faces?.get(b.anchor);
      const look = [...(ctx.tableLooks?.get(b.anchor) ?? []), ...(faces ? ownWords(faces) : [])];
      const words = look.length === 0 ? "" : `[${look.join(" · ")}] `;
      table = {
        lines: [`{${b.anchor}} ${words}${fixedContent(b)}`],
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
        lines: [fixedLine(b, ctx)],
        placed: [{ anchor: b.anchor, offset: 0, block: b, cells: null }],
        heading: null,
        table: false,
      });
    }
  }
  return [...units, ...endUnits(ctx)];
}

/** An object's or a section break's line: a break's with its section's page setup in [ ] (sections.ts). */
function fixedLine(b: OpaqueBlock | SectionMark, ctx: LineContext): string {
  const section = b.kind === "section_mark" ? ctx.sections?.marks.get(b.anchor) : undefined;
  return section === undefined
    ? `{${b.anchor}} ${fixedContent(b)}`
    : `{${b.anchor}} [${section.words.join(" · ")}] ⟦section break · ${section.start}⟧`;
}

/** The last section ends with the body: its page setup goes on a line that holds no block. */
function endUnits(ctx: LineContext): Unit[] {
  const last = ctx.sections?.last;
  return last === undefined
    ? []
    : [
        {
          lines: [`[${last.words.join(" · ")}] ${END_LINE}`],
          placed: [],
          heading: null,
          table: false,
        },
      ];
}
