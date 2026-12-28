// The tables of a deck as their rows are drawn: the one fill of a row, and the colour most of its letters have, by the
// cells' own look, the table's style, one that PowerPoint knows by its id alone too, and the slide's theme.
import { bodyWords } from "@agentic-office/service/ao/check";
import { coverOf, drawColor, drawnFill, effectiveRun, withBuiltInStyles, type ColorContext, type DeckModel, type PieceModel, type SlideModel } from "@agentic-office/service/core/pml";
import { colorsOf } from "@agentic-office/deck/departs";

export interface RowRead {
  /** The colour all its cells are filled with, "none" where the slide shows through; null where they differ or it is not known. */
  readonly fill: string | null;
  readonly ink: string | null;
  readonly words: readonly string[];
}
export interface TableRead {
  /** Its slide's number. */
  readonly slide: number;
  readonly piece: PieceModel;
  readonly rows: readonly RowRead[];
}

type Table = NonNullable<PieceModel["table"]>;

/** The one of `xs` that all are; null where they differ or there are none. */
const one = <T>(xs: readonly (T | null)[]): T | null => (xs.length > 0 && xs.every((x) => x === xs[0]) ? (xs[0] ?? null) : null);

function rowFill(deck: DeckModel, colors: ColorContext, table: Table, r: number): string | null {
  const cells = table.rows[r]?.cells ?? [];
  return one(
    cells.flatMap((c, i): (string | null)[] => {
      if (c.hMerge) return [];
      const fill = c.vMerge ? null : drawnFill(deck, table, r, i);
      if (fill === null || typeof fill === "string") return [fill === "none" ? fill : null];
      return [coverOf(fill) === 1 ? drawColor(fill, colors).rgb : null];
    }),
  );
}

function rowInk(deck: DeckModel, s: SlideModel, path: readonly number[], table: Table, r: number): string | null {
  const letters = new Map<string, number>();
  (table.rows[r]?.cells ?? []).forEach((c, i) =>
    c.text.paragraphs.forEach((p, n) =>
      p.runs.forEach((run, j) => {
        if (run.kind !== "text" || run.text.trim() === "" || run.props.link !== undefined) return;
        const { rgb } = effectiveRun(deck, s, { piece: path, cell: [r, i] }, n, j).color;
        letters.set(rgb, (letters.get(rgb) ?? 0) + run.text.length);
      }),
    ),
  );
  return [...letters].toSorted((a, b) => b[1] - a[1])[0]?.[0] ?? null;
}

const withPaths = (ps: readonly PieceModel[], path: readonly number[] = []): (readonly [PieceModel, readonly number[]])[] =>
  ps.flatMap((p, i) => [[p, [...path, i]] as const, ...withPaths(p.children, [...path, i])]);

/** The tables on the slides a viewer sees. */
export function tablesOf(held: DeckModel): TableRead[] {
  const deck = withBuiltInStyles(held);
  return deck.slides.flatMap((s, i) => {
    const colors = colorsOf(deck, i);
    if (colors === null || s.hidden) return [];
    return withPaths(s.pieces).flatMap(([piece, path]) => {
      const { table } = piece;
      if (table === null || piece.hidden) return [];
      return [{ slide: i + 1, piece, rows: table.rows.map((row, r) => ({ fill: rowFill(deck, colors, table, r), ink: rowInk(deck, s, path, table, r), words: row.cells.map((c) => bodyWords(c.text)) })) }];
    });
  });
}

/** A table as a person points to it: by the words of its first row. */
export const nameOf = (t: TableRead): string => t.rows[0]?.words.filter((w) => w !== "").join(" | ") ?? "";
