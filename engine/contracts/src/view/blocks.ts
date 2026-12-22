// The body of a read: one line per block, metadata before text. A table is one line and each row one more; a
// cell's paragraphs are on their row's line, and a nested table follows its row, indented. With `grid`, a row line
// names its cells (grid.ts), and its row and cell changes are listed under it and nowhere else. In either read a
// row the accepted view leaves out has a line of its own at its place (grid.ts, leftOutLines).
import { altLabel } from "../marks/alt.ts";
import { lineText } from "../marks/line.ts";
import type {
  OpaqueBlock,
  ProjectedBlock,
  RowBlock,
  SectionMark,
  TableBlock,
  TextBlock,
} from "../projection.ts";
import { gridPending, gridRowLines, leftOutLines } from "./grid.ts";
import { metaItems, plural, textLine, underLines } from "./lines.ts";

export function tableLine(t: TableBlock): string {
  const merged = t.merged ? " · merged cells" : "";
  const header = `header row: ${t.headerRow ? "yes" : "no"}`;
  return `{${t.anchor}} table · ${plural(t.rows, "row")} × ${plural(t.columns, "column")} · ${header}${merged} [${t.style}]`;
}

export function opaqueLine(o: OpaqueBlock): string {
  const alt =
    o.alt !== undefined
      ? ` · ${altLabel(o.alt)}`
      : o.altText === "n/a"
        ? ""
        : o.altText === "present"
          ? " · alt text present"
          : " · no alt text";
  return `{${o.anchor}} opaque · ${o.description}${alt} · not editable in this version`;
}

export function sectionLine(s: SectionMark): string {
  return `{${s.anchor}} section break · ${s.facts} · not editable in this version`;
}

function cellItem(b: ProjectedBlock): string {
  if (b.kind === "table") return `{${b.anchor}} nested table`;
  if (b.kind === "opaque") return `{${b.anchor}} opaque: ${b.description}`;
  if (b.kind === "row" || b.kind === "cell" || b.kind === "section_mark") return `{${b.anchor}}`;
  const meta = metaItems(b, false);
  return meta.length === 0
    ? `{${b.anchor}} ${lineText(b)}`
    : `{${b.anchor}} [${meta.join(" · ")}] ${lineText(b)}`;
}

interface Layout {
  readonly grid: boolean;
  readonly byAnchor: ReadonlyMap<string, ProjectedBlock>;
  /** Blocks shown on some row's line, not on lines of their own. */
  readonly inRow: ReadonlySet<string>;
  /** How many rows enclose each table. */
  readonly depth: Map<string, number>;
  /** The number each row has in its table, from 1, as its cells' paragraphs carry it and search names it. */
  readonly rowNumbers: Map<string, number>;
}

/** On the grid a row's and its cells' changes are listed under the row, so its blocks do not list them again. */
function withoutGridChanges(blocks: readonly ProjectedBlock[]): ProjectedBlock[] {
  const keys = new Set(
    blocks.flatMap((b) => (b.kind === "row" ? gridPending(b).map((p) => p.key) : [])),
  );
  return blocks.map((b) =>
    "text" in b && b.pending.some((p) => keys.has(p.key))
      ? { ...b, pending: b.pending.filter((p) => !keys.has(p.key)) }
      : b,
  );
}

function layout(blocks: readonly ProjectedBlock[], grid: boolean): Layout {
  const byAnchor = new Map<string, ProjectedBlock>(blocks.map((b) => [b.anchor, b]));
  const inRow = new Set<string>();
  const depth = new Map<string, number>();
  const rowNumbers = new Map<string, number>();
  const seen = new Map<string, number>();
  for (const b of blocks) {
    if (b.kind !== "row") continue;
    const n = (seen.get(b.table) ?? 0) + 1;
    seen.set(b.table, n);
    const para = b.cells
      .flat()
      .map((a) => byAnchor.get(a))
      .find((x): x is TextBlock => x !== undefined && "text" in x && x.inCell?.table === b.table);
    rowNumbers.set(b.anchor, para?.inCell?.row ?? n);
    for (const cell of b.cells)
      for (const a of cell) {
        const inner = byAnchor.get(a);
        if (inner?.kind === "table") depth.set(a, (depth.get(b.table) ?? 0) + 1);
        else inRow.add(a);
      }
  }
  return { grid, byAnchor, inRow, depth, rowNumbers };
}

function rowLines(row: RowBlock, l: Layout): string[] {
  const indent = " ".repeat(2 + 4 * (l.depth.get(row.table) ?? 0));
  const number = l.rowNumbers.get(row.anchor) ?? 1;
  const cells = row.cells.map((cell) =>
    cell
      .map((a) => l.byAnchor.get(a))
      .filter((b): b is ProjectedBlock => b !== undefined)
      .map(cellItem)
      .join(" "),
  );
  const line = `${indent}{${row.anchor}} row ${number} | ${cells.map((c) => `${c} |`).join(" ")}`;
  const head = l.grid ? gridRowLines(row, number, indent, cells) : [line];
  const under = row.cells
    .flat()
    .map((a) => l.byAnchor.get(a))
    .filter((b): b is TextBlock => b !== undefined && b.kind !== "table" && "text" in b)
    .flatMap((b) => underLines(b).map((u) => `${indent}  ${u.replace("↳ ", `↳ {${b.anchor}} `)}`));
  return [
    ...leftOutLines(row.pending, indent),
    ...head,
    ...under,
    ...leftOutLines(row.after ?? [], indent),
  ];
}

/** The lines of a window's blocks, in order; `grid`: rows as grids. */
export function blockLines(blocks: readonly ProjectedBlock[], grid = false): string[] {
  const shown = grid ? withoutGridChanges(blocks) : blocks;
  const l = layout(shown, grid);
  const out: string[] = [];
  for (const b of shown) {
    if (l.inRow.has(b.anchor)) continue;
    switch (b.kind) {
      case "table":
        out.push(`${" ".repeat(4 * (l.depth.get(b.anchor) ?? 0))}${tableLine(b)}`);
        break;
      case "row":
        out.push(...rowLines(b, l));
        break;
      case "opaque":
        out.push(opaqueLine(b));
        break;
      case "section_mark":
        out.push(sectionLine(b));
        break;
      case "cell":
        break;
      case "heading":
      case "paragraph":
      case "list_item":
        out.push(textLine(b), ...underLines(b).map((u) => `  ${u}`));
    }
  }
  return out;
}
