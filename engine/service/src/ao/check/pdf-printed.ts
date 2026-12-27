// What the pages of a PDF print, as places: its headings, paragraphs and lists, each whole though it runs over several
// lines, and the rows of its tables cell by cell, a cell under its column though the row leaves others empty. By these
// the check holds a file against the one before as it does a text or a slide.
import { tableCells, type PageModel, type TextLine } from "../../core/pdf/read/index.ts";
import { pairedPlaces } from "../stale/paired.ts";
import type { Place } from "../stale/places.ts";
import { edgeReached, runsPast } from "./pdf-past-edge.ts";
import { pageName, type PdfRead } from "./pdf-things.ts";

interface Cell {
  readonly text: string;
  readonly x0: number;
  readonly x1: number;
}
const textOf = (all: readonly TextLine[], lines: readonly number[]): string => lines.map((k) => all[k]?.text.trim() ?? "").filter((t) => t !== "").join(" ");
const cellOf = (all: readonly TextLine[], lines: readonly number[]): Cell => {
  const rects = lines.flatMap((k) => all[k]?.rect ?? []);
  return { text: textOf(all, lines), x0: Math.min(...rects.map((r) => r.x0)), x1: Math.max(...rects.map((r) => r.x1)) };
};

/** The rows of a table with an empty cell where a row leaves a column out; null where its columns run into one another. */
function gridOf(all: readonly TextLine[], lines: readonly number[]): string[][] | null {
  const rows = tableCells(all, lines).map((row) => row.map((cell) => cellOf(all, cell)));
  const most = Math.max(...rows.map((r) => r.length));
  if (most < 2) return null;
  const full = rows.filter((r) => r.length === most);
  const columns = Array.from({ length: most }, (_, k) => ({ x0: Math.min(...full.map((r) => r[k]?.x0 ?? 0)), x1: Math.max(...full.map((r) => r[k]?.x1 ?? 0)) }));
  if (columns.some((c, k) => k > 0 && c.x0 < (columns[k - 1]?.x1 ?? 0))) return null;
  const out: string[][] = [];
  for (const row of rows) {
    const cells = Array.from({ length: most }, () => "");
    for (const c of row) {
      const under = columns.flatMap((col, k) => (c.x0 < col.x1 && c.x1 > col.x0 ? [k] : []));
      const [k] = under;
      if (k === undefined || under.length > 1 || cells[k] !== "") {
        // A row that runs over several columns, as a heading in the table, says no more than its words.
        cells.fill("");
        cells[0] = row.map((x) => x.text).join(" ");
        break;
      }
      cells[k] = c.text;
    }
    out.push(cells);
  }
  return out;
}

const KINDS: Readonly<Record<string, Place["kind"]>> = { heading: "head", caption: "aside" };
function placesOn(page: PageModel, at: string, n: number): Place[] {
  return page.blocks.flatMap((b, k): Place[] => {
    const id = `page ${n} ${k}`;
    if (b.kind === "header" || b.kind === "footer" || b.kind === "page_number") return b.kind === "page_number" ? [] : [{ id, at, text: b.text, kind: "running", flat: true }];
    const grid = b.kind === "table" ? gridOf(page.lines, b.lines) : null;
    if (grid === null) return [{ id, at, text: b.text, kind: KINDS[b.kind] ?? "line", flat: true }];
    const under = (grid[0] ?? []).join(" | ");
    return grid.map((cells, r): Place => ({ id: `${id} ${r}`, at, text: cells.join(" | "), kind: "row", table: id, under, cells, flat: true }));
  });
}

const SAID: ReadonlySet<string> = new Set(["heading", "paragraph", "list_item", "caption"]);
/** The words of each page, a block each, but for its tables', what stands on every page and lines that the page's edge cuts in a word. */
export const printedTexts = ({ model }: PdfRead): { readonly at: string; readonly texts: string[] }[] =>
  model.pages.map((p) => {
    const sideOf = edgeReached(p);
    const isCut = (k: number): boolean => { const l = p.lines[k]; return l !== undefined && sideOf(l) !== null; };
    const runsOn = p.pastEdge.length > 0 && runsPast(p);
    return { at: pageName(model, p), texts: p.blocks.flatMap((b) => (SAID.has(b.kind) && !(runsOn && b.lines.some(isCut)) ? [b.text] : [])) };
  });

/** Each table that begins and ends on a page and has nothing withheld, its cells row by row; `all`: those too whose first row may be no heads, as "2030" and "2031". */
export function printedTables({ model }: PdfRead, all = false): { readonly at: string; readonly rows: string[][] }[] {
  const own = model.pages.map((p) => p.blocks.filter((b) => b.kind !== "header" && b.kind !== "footer" && b.kind !== "page_number"));
  return model.pages.flatMap((p, n) =>
    (own[n] ?? []).flatMap((b, k) => {
      // One that goes on from the page before has rows there too, and prints its heads again.
      const goesOn = k === 0 && own[n - 1]?.at(-1)?.kind === "table";
      const rows = b.kind !== "table" || goesOn || p.darkBoxes.length > 0 ? null : gridOf(p.lines, b.lines);
      const isHeaded = (rows?.[0] ?? []).every((c, i) => i === 0 || (c !== "" && !/\d/u.test(c)));
      return rows === null || !(all || isHeaded) ? [] : [{ at: pageName(model, p), rows }];
    }),
  );
}

const printedOn = ({ model }: PdfRead): Place[] => model.pages.flatMap((p, k) => placesOn(p, pageName(model, p), k));

const wordsOf = (text: string): string[] => text.match(/[\p{L}\p{N}][^\s|]*/gu) ?? [];
/** Whether a line lost words and gained none, as one does that a black box lies over: what it says was withheld, not changed. */
function isWithheld(was: string, now: string): boolean {
  const [had, has] = [wordsOf(was), wordsOf(now)];
  let k = 0;
  for (const w of has) {
    k = had.indexOf(w, k) + 1;
    if (k === 0) return false;
  }
  return has.length < had.length;
}

const boxesIn = ({ model }: PdfRead): number => model.pages.reduce((n, p) => n + p.darkBoxes.length, 0);
/** `after` with each place that is gone set back behind the one it stood behind. */
function withGone(before: readonly Place[], after: readonly Place[]): Place[] {
  const out = [...after];
  let last = -1;
  for (const p of before) {
    const at = out.findIndex((x) => x.id === p.id);
    if (at < 0) out.splice(last + 1, 0, p);
    last = at < 0 ? last + 1 : at;
  }
  return out;
}

/** The words of two versions of a PDF, each of the new one under the name it had; null where the pages print the same. */
export function printedPair(was: PdfRead, now: PdfRead): { readonly before: Place[]; readonly after: Place[] } | null {
  const [before, prints] = [printedOn(was), printedOn(now)];
  if (before.length === prints.length && before.every((p, k) => p.text === prints[k]?.text)) return null;
  const olds = new Map(before.map((p) => [p.id, p]));
  const after = pairedPlaces(before, prints).map((p) => {
    const old = olds.get(p.id);
    return old === undefined || old.text === p.text || !isWithheld(old.text, p.text) ? p : { ...p, text: old.text, ...(old.cells === undefined ? {} : { cells: old.cells }) };
  });
  return { before, after: boxesIn(now) > boxesIn(was) ? withGone(before, after) : after };
}
