// A new row copies the row the diff chose (diff/row-model.ts); a column goes in beside the first row's cell,
// as doc.insert adds one; a deletion names each block by its first three words.
import type { GridCell, PendingChange, RowBlock } from "@agentic-office/contracts";
import { keptWith } from "../../../core/kept.ts";
import type { FolderBase, FolderChange } from "@agentic-office/contracts/folder";
import type { AnchorId, DocOp, OpId } from "@agentic-office/types";
import { isCounted, tokenize } from "../../../core/ops/diff.ts";
import { shownGrid } from "../render/lines.ts";
import { pendingIn } from "./pending.ts";

/** What earlier saves of the turn did, for a saved line put back. */
export interface Saved {
  /** A block's match text when the turn opened, for each block this turn's saves changed. */
  readonly start: ReadonlyMap<AnchorId, string>;
  /** The operations this turn's saves made on each block. */
  readonly ops: ReadonlyMap<AnchorId, readonly OpId[]>;
}

/** The first three words of a text, with its own spacing, or the whole text when it is shorter. */
export function firstWords(text: string): string {
  const words = tokenize(text.trimStart()).filter((t) => isCounted(t.text));
  const third = words[2];
  return third === undefined
    ? text.trim()
    : text.trimStart().slice(0, third.at + third.text.length);
}

/** The columns a save deletes of each table before it deletes the table's rows, by their places from 0. */
export type Gone = ReadonlyMap<AnchorId, ReadonlySet<number>>;
const NONE: Gone = new Map();

/** A row's cells but those in the columns `gone`. */
function cellsBut(row: RowBlock, gone: Gone): readonly (readonly AnchorId[])[] {
  const places = gone.get(row.table);
  if (places === undefined) return row.cells;
  const out = new Set(shownGrid(row).flatMap((g) => (places.has(g.column - 1) ? [g.anchor] : [])));
  return row.cells.filter((_, k) => !out.has(row.grid[k]?.anchor as AnchorId));
}

/** A row's paragraphs' texts in order, a table in a cell's among them, as the core reads a row (table-view.ts). */
const cellTexts = (base: FolderBase, row: RowBlock, gone: Gone = NONE): string[] =>
  cellsBut(row, gone)
    .flat()
    .flatMap((a) => {
      const b = base.blocks.get(a)?.block;
      if (b?.kind === "table") return rowsOfTable(base, a).flatMap((r) => cellTexts(base, r));
      return b !== undefined && "text" in b && b.text.trim() !== "" ? [b.text] : [];
    });

const rowsBy = keptWith<ReadonlyMap<AnchorId, readonly RowBlock[]>>();
const NO_ROWS: readonly RowBlock[] = [];

export function rowsOfTable(base: FolderBase, table: AnchorId): readonly RowBlock[] {
  const by = rowsBy(base.blocks, [], () =>
    Map.groupBy([...base.blocks.values()].flatMap(({ block }) => (block.kind === "row" ? [block] : [])), (row) => row.table),
  );
  return by.get(table) ?? NO_ROWS;
}

/** A block's words as the folder's base has them. */
function textIn(base: FolderBase, anchor: AnchorId | undefined): string {
  const b = anchor === undefined ? undefined : base.blocks.get(anchor)?.block;
  return b !== undefined && "text" in b ? b.text : "";
}

/**
 * What delete_blocks expects of a block: a paragraph's first words; a row's or a table's cells' first words, a row's
 * without those of the columns `gone` before it.
 */
export function expectOf(base: FolderBase, anchor: AnchorId, gone: Gone = NONE): string {
  const b = base.blocks.get(anchor)?.block;
  if (b === undefined) return "";
  if ("text" in b) return firstWords(b.text);
  if (b.kind === "row") return firstWords(cellTexts(base, b, gone).join(" "));
  if (b.kind === "table")
    return firstWords(
      rowsOfTable(base, anchor)
        .flatMap((r) => cellTexts(base, r))
        .join(" "),
    );
  return "";
}

/** The cell of a row that covers grid place `place` of its line, from 0 (render/lines.ts shownGrid). */
const cellAt = (row: RowBlock | undefined, place: number): GridCell | undefined =>
  (row === undefined ? [] : shownGrid(row)).find(
    (g) => g.column <= place + 1 && place + 1 < g.column + g.span,
  );

/**
 * The cell that names the column at grid place `place`: the first that covers it alone, since a cell merged across
 * columns names them all.
 */
const columnCell = (rows: readonly RowBlock[], place: number): GridCell | undefined =>
  rows.map((r) => cellAt(r, place)).find((g) => g?.span === 1) ?? cellAt(rows[0], place);

/**
 * `kept`: a new row the engine keeps with the row after it (diff/table-keep.ts). A new row's formats follow its
 * insert, by their pending anchors (pending.ts).
 */
function rowsOps(
  base: FolderBase,
  c: Extract<FolderChange, { c: "rows" | "column" }>,
  kept: boolean,
  index: number,
): DocOp[] {
  const rows = rowsOfTable(base, c.table);
  if (c.c === "rows") {
    const like = c.like ?? c.model?.row;
    const block = {
      cells: c.cells,
      ...(like === undefined ? {} : { like }),
      ...(c.model?.body === true ? { body: true as const } : {}),
      ...(c.marks === undefined ? {} : { cellMarks: c.marks }),
      ...(c.fills === undefined ? {} : { fills: c.fills }),
      ...(c.cellsLike === undefined ? {} : { cellsLike: c.cellsLike }),
      ...(c.covered === undefined ? {} : { covered: c.covered }),
      ...(c.merges === undefined ? {} : { merges: c.merges }),
      ...(c.heights === undefined ? {} : { heights: c.heights }),
      ...(c.fields === undefined ? {} : { fields: c.fields }),
      ...(kept ? { kept: true as const } : {}),
    };
    const at = c.index === 0 ? rows[0] : rows[c.index - 1];
    if (at === undefined) return [];
    return [
      {
        op: "insert_blocks",
        where: c.index === 0 ? "before" : "after",
        anchor: at.anchor,
        blocks: [block],
      },
      ...(c.formats ?? []).map((op) => pendingIn(op, index)),
    ];
  }
  if (c.change === "deleted") {
    const cell = columnCell(rows, c.index);
    return cell === undefined
      ? []
      : [
          {
            op: "delete_blocks",
            targets: [{ anchor: cell.anchor, expect: firstWords(c.cells.join(" ")) }],
          },
        ];
  }
  const beside = c.beside ?? {
    base: c.index === 0 ? 0 : c.index - 1,
    where: c.index === 0 ? ("before" as const) : ("after" as const),
  };
  const cell = columnCell(rows, beside.base);
  if (cell === undefined) return [];
  return [
    {
      op: "insert_blocks",
      where: beside.where,
      anchor: cell.anchor,
      blocks: [
        {
          cells: c.cells,
          ...(c.marks === undefined ? {} : { cellMarks: c.marks }),
          ...(c.fills === undefined ? {} : { fills: c.fills }),
          ...(c.cellsLike === undefined ? {} : { cellsLike: c.cellsLike }),
          ...(c.covered === undefined ? {} : { covered: c.covered }),
          ...(c.merges === undefined ? {} : { merges: c.merges }),
          ...(c.fields === undefined ? {} : { fields: c.fields }),
        },
      ],
    },
  ];
}

/**
 * A header or footer a section is given (diff/made.ts): set_section makes it, its paragraph "@k.0" (pending.ts) takes
 * the first line's words, the other lines go in after it as "@k.0.N", and each line's formats follow, "@j" named so.
 */
function madeOps(
  c: Extract<FolderChange, { c: "inserted" }>,
  into: NonNullable<Extract<FolderChange, { c: "inserted" }>["into"]>,
  index: number,
): DocOp[] {
  const self = `@${index}.0` as AnchorId;
  const named = (j: number): AnchorId => (j === 0 ? self : (`${self}.${j - 1}` as AnchorId));
  const [first, ...rest] = c.blocks;
  const words = first?.text ?? "";
  return [
    {
      op: "set_section",
      anchor: into.section,
      ...(into.next === undefined ? {} : { after: into.next }),
      make: [into.story],
    },
    ...(words === ""
      ? []
      : [
          {
            op: "replace_text" as const,
            anchor: self,
            expect: "",
            replace: words,
            ...(first?.marks === undefined ? {} : { marks: first.marks }),
            ...(first?.fields === undefined ? {} : { fields: first.fields }),
          },
        ]),
    ...(rest.length === 0
      ? []
      : [{ op: "insert_blocks" as const, where: "after" as const, anchor: self, blocks: rest }]),
    ...(c.formats ?? []).map((op) =>
      "anchor" in op && /^@\d+$/u.test(op.anchor)
        ? ({ ...op, anchor: named(Number(op.anchor.slice(1))) } as DocOp)
        : op,
    ),
  ];
}

/** The review that accepts the pending deletions `struck`. */
const acceptOf = (struck: readonly PendingChange[]): DocOp => ({
  op: "review_revisions",
  choice: "accept",
  select: { by: "keys", keys: struck.flatMap((p) => [p.key, ...(p.parts ?? [])]) },
});

/**
 * One change's operations, in the order its batches take them. `kept`: a new row written kept with the next; `gone`:
 * the columns deleted before a row's deletion.
 */
export function opsOf(
  base: FolderBase,
  c: FolderChange,
  saved: Saved | null,
  revertable: boolean,
  index = 0,
  kept = false,
  gone: Gone = NONE,
): DocOp[] {
  switch (c.c) {
    case "text": {
      const earlier = saved?.ops.get(c.anchor) ?? [];
      if (revertable && earlier.length > 0 && saved?.start.get(c.anchor) === c.after)
        return [{ op: "revert_ops", ops: earlier }];
      return [
        {
          op: "replace_text",
          anchor: c.anchor,
          expect: c.before,
          replace: c.after,
          exact: c.exact,
          ...(c.marks === undefined ? {} : { marks: c.marks }),
          ...(c.fields === undefined ? {} : { fields: c.fields }),
          ...(c.words === undefined ? {} : { words: c.words }),
        },
      ];
    }
    case "inserted": {
      if (c.into !== undefined) return madeOps(c, c.into, index);
      const anchor = c.after ?? c.before;
      if (anchor === null) return [];
      return [
        {
          op: "insert_blocks",
          where: c.after === null ? "before" : "after",
          anchor,
          // A moved paragraph goes in with the words it has; its line's edits follow, by its pending anchor.
          blocks: c.blocks.map((b) => (b.moved === true ? { ...b, text: textIn(base, b.like) } : b)),
        },
        ...(c.formats ?? []).map((op) => pendingIn(op, index)),
      ];
    }
    case "deleted":
      return [
        ...(c.struck === undefined ? [] : [acceptOf(c.struck)]),
        {
          op: "delete_blocks",
          targets: c.anchors.map((anchor) => ({ anchor, expect: expectOf(base, anchor, gone) })),
        },
      ];
    case "rows":
    case "column":
      return rowsOps(base, c, kept, index);
    case "format":
      return [...c.ops];
    case "moved": {
      const anchor = c.after ?? c.before;
      if (anchor === null) return [];
      const apart = c.apart === undefined ? {} : { apart: c.apart };
      const gone = { anchor: c.anchor, expect: expectOf(base, c.anchor) };
      return [
        {
          op: "insert_blocks",
          where: c.after === null ? "before" : "after",
          anchor,
          blocks: [{ like: c.anchor, moved: true, ...apart }],
        },
        ...(c.copied === true ? [{ op: "delete_blocks" as const, targets: [gone] }] : []),
      ];
    }
  }
}

/** `ops` with each change of a section's page told the new tables whose lines write their widths, which stay so. */
export function widthsKept(ops: readonly DocOp[], changes: readonly FolderChange[]): DocOp[] {
  const tables = changes.flatMap((c, k) =>
    c.c === "inserted"
      ? c.blocks.flatMap((b, j) =>
          b.lined?.widths === undefined ? [] : [`@${k}.${j}` as AnchorId],
        )
      : [],
  );
  return ops.map((op) =>
    op.op === "set_section" &&
    tables.length > 0 &&
    (op.paper ?? op.orientation ?? op.margins) !== undefined
      ? { ...op, keepWidths: tables }
      : op,
  );
}
