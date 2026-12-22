// A table typed again whole, no cell of it with its anchor: each row is read as the base's row it stands for, under
// that row's anchors, so its cells are edited where they are and keep their looks, and no row is taken for deleted. A
// row stands for the one of its words, else the one of its first cell's, else the one it shares most cells with, else
// the one at its place beside a row that is found; any other is new. With more or fewer columns the headings say which
// each is, and where they do not, no row is read so and the table's rows are not written (diff-table.ts). Where some
// rows keep their anchors, a row without any stands for one that is gone by its words or its first cell's alone.
import { allPieces, parseSlide, type PieceNode, type RowNode, type SlideDoc } from "@agentic-office/service/ao/deck";
import type { Noted, Problem } from "./change.ts";
import { knownOf, type DeckBase } from "./folder.ts";

/** A cell's words without their bold marks and case, a symbol with them: a row with another symbol is another row. */
const plainOf = (text: string): string => text.replace(/\*+/gu, "").trim().toLowerCase();
const words = (r: RowNode): string[] => r.cells.map((x) => plainOf(x.text));

/** The base's column each column now is, by its place, null for a new one; null where the headings do not say. */
function columnsNow(base: readonly RowNode[], now: readonly RowNode[]): (number | null)[] | null {
  const [was, is] = [base[0] === undefined ? [] : words(base[0]), now[0] === undefined ? [] : words(now[0])];
  if (now.some((r) => r.cells.length !== is.length)) return null;
  if (was.length === is.length) return is.map((_, k) => k);
  let from = 0;
  const at = is.map((w) => {
    const k = w === "" ? -1 : was.indexOf(w, from);
    if (k >= 0) from = k + 1;
    return k < 0 ? null : k;
  });
  return at.filter((k) => k !== null).length === Math.min(was.length, is.length) ? at : null;
}

/** For each row now, the index of the base's row it stands for; null for a new one. `whole`: no row has an anchor. */
function standsFor(
  base: readonly (readonly string[])[],
  now: readonly (readonly string[])[],
  whole: boolean,
): (number | null)[] {
  const out: (number | null)[] = now.map(() => null);
  const free = new Set(base.keys());
  const pair = (j: number, i: number): void => {
    out[j] = i;
    free.delete(i);
  };
  const shared = (i: number, j: number): number => (now[j] ?? []).filter((w, k) => w !== "" && w === base[i]?.[k]).length;
  const alike = (least: (i: number, j: number) => boolean): void =>
    now.forEach((_, j) => {
      if (out[j] !== null) return;
      const [best] = [...free].filter((i) => least(i, j)).sort((a, b) => shared(b, j) - shared(a, j));
      if (best !== undefined) pair(j, best);
    });
  alike((i, j) => (now[j] ?? []).every((w, k) => w === base[i]?.[k]));
  alike((i, j) => (now[j]?.[0] ?? "") !== "" && now[j]?.[0] === base[i]?.[0]);
  if (!whole) return out;
  alike((i, j) => shared(i, j) > 0);
  const beside = (j: number, step: 1 | -1): void => {
    if (out[j] !== null) return;
    const edge = step === 1 ? -1 : base.length;
    const by = j - step < 0 || j - step >= now.length ? edge : (out[j - step] ?? null);
    if (by !== null && free.has(by + step)) pair(j, by + step);
  };
  for (let j = 0; j < now.length; j++) beside(j, 1);
  for (let j = now.length - 1; j >= 0; j--) beside(j, -1);
  return out;
}

/** A row's line with an anchor before each cell that has one. */
function rowWith(line: string, anchors: readonly (string | null)[]): string {
  let k = -1;
  return line.replace(/\\\||\| ?/gu, (m) => {
    if (m === "\\|") return m;
    const a = anchors[++k] ?? null;
    return a === null ? m : `| {${a}} `;
  });
}

const anchorsIn = (rows: readonly RowNode[]): string[] =>
  rows.flatMap((r) => r.cells.flatMap((x) => (x.anchor === null ? [] : [x.anchor])));

/**
 * The refusal of a table's rows none of which is one of its own: a save would delete each and add none, as a new row
 * is put beside one that stays.
 */
export function rowsUnnamed(
  c: { readonly file: string; readonly table: string },
  base: readonly RowNode[],
  now: readonly RowNode[],
): Problem[] {
  const own = new Set(anchorsIn(base));
  if (now.length === 0 || anchorsIn(now).some((a) => own.has(a))) return [];
  const why = `no row of {${c.table}} keeps its cells' anchors, so a save cannot tell which row is which: leave its rows' lines with their anchors, and write a new row on a line beside them, a new column as a new cell in every row`;
  return [{ at: { file: c.file, line: now[0]?.line ?? null, lines: now.map((r) => r.line) }, why }];
}

/** The anchors of each row line of a table typed again without any, by its line; none for a row that stands for none. */
function named(was: PieceNode, now: PieceNode, elsewhere: ReadonlySet<string>): Map<number, (string | null)[]> {
  const out = new Map<number, (string | null)[]>();
  const whole = anchorsIn(now.rows).length === 0;
  const [gone, typed] = [
    was.rows.filter((r) => !anchorsIn([r]).some((a) => elsewhere.has(a))),
    now.rows.filter((r) => anchorsIn([r]).length === 0),
  ];
  if (gone.length === 0 || typed.length === 0 || (whole && gone.length < was.rows.length)) return out;
  const columns = columnsNow(was.rows, whole ? now.rows : [...now.rows, ...was.rows]);
  if (columns === null) return out;
  const old = gone.map((r) => columns.map((k) => (k === null ? "" : plainOf(r.cells[k]?.text ?? ""))));
  const is = typed.map((r) => words(r).map((w, k) => (columns[k] === null ? "" : w)));
  standsFor(old, is, whole).forEach((i, j) => {
    const row = i === null ? undefined : gone[i];
    const line = typed[j]?.line;
    if (row !== undefined && line !== undefined)
      out.set(line, columns.map((k) => (k === null ? null : (row.cells[k]?.anchor ?? null))));
  });
  return out;
}

/** The agent's files with each table's rows typed again under the anchors of the rows they stand for. */
export function rowsAgain(
  base: DeckBase,
  files: ReadonlyMap<string, string>,
  refused: ReadonlySet<string>,
): { readonly files: ReadonlyMap<string, string>; readonly noted: readonly Noted[] } {
  const known = knownOf(base);
  const read = (text: string): SlideDoc => parseSlide(text, known, base.layouts);
  const docs = new Map(
    [...files].filter(([f]) => f.startsWith("slides/") && !refused.has(f)).map(([f, text]) => [f, read(text)] as const),
  );
  const held = new Set([...docs.values()].flatMap((d) => allPieces(d.pieces).flatMap((p) => anchorsIn(p.rows))));
  const out = new Map(files);
  const noted: Noted[] = [];
  for (const s of base.slides) {
    const file = [...docs].find(([, d]) => d.head?.anchor === s.anchor)?.[0];
    const doc = file === undefined ? undefined : docs.get(file);
    if (file === undefined || doc === undefined || files.get(file) === base.files[s.file]) continue;
    const were = new Map(allPieces(read(base.files[s.file] ?? "").pieces).map((p) => [p.anchor, p] as const));
    const lines = (files.get(file) ?? "").split("\n");
    for (const p of allPieces(doc.pieces)) {
      const was = p.anchor === null ? undefined : were.get(p.anchor);
      const rows = was === undefined ? new Map<number, (string | null)[]>() : named(was, p, held);
      for (const [line, anchors] of rows) lines[line - 1] = rowWith(lines[line - 1] ?? "", anchors);
      if (rows.size > 0)
        noted.push({
          at: { file, line: Math.min(...rows.keys()) },
          note: `${rows.size === p.rows.length ? "the" : rows.size} row${rows.size === 1 ? "" : "s"} of {${p.anchor ?? ""}}, typed again without ${rows.size === 1 ? "its anchors, is read as the row it stands for, whose looks it keeps" : "their anchors, are read as the rows they stand for, whose looks they keep"}`,
        });
    }
    out.set(file, lines.join("\n"));
  }
  return { files: out, noted };
}
