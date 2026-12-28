// The workbook behind a chart that takes other names: a cell beside the figures or on another sheet that says only such a
// name, a client's in a list, gets the new one too, as whoever opens the chart's data reads it there. Not the head of a
// table or of what a pivot table counts, nor one that a formula names or reads otherwise than by looking for the same
// words: another name there would change figures. A name that has to stay in one cell stays in all of them.
import type { OpenDocument } from "@agentic-office/contracts";
import { formatA1, type PartName } from "@agentic-office/types";
import { packagePart, packageParts, replaceParts, type PartEdit } from "../opc/index.ts";
import { chartWords, openEmbedded, writtenBook, type BookCell, type ChartTextItem } from "../charts/index.ts";
import { readOf, refsIn } from "../sheet-ops/sort/reads.ts";
import type { CellModel, SheetModel, WorkbookModel } from "../sml/index.ts";
import { areasDrawn, chartBookOf, type Drawn } from "./drawn.ts";

const LETTER = /\p{L}/u;

/** The names that are out of a chart, each with the one that stands in its place; one whose place is not certain is left out. */
export function renamedIn(old: readonly ChartTextItem[], now: readonly ChartTextItem[]): ReadonlyMap<string, string> {
  const texts = (all: readonly ChartTextItem[]): Set<string> => new Set(all.map((x) => x.text.trim()));
  const [had, has] = [texts(old), texts(now)];
  const gone = [...had].filter((t) => !has.has(t) && LETTER.test(t));
  const came = [...has].filter((t) => !had.has(t) && t !== "");
  // Places are the same ones only where as many of a kind are there: a category put in moves the others.
  const kindOf = (x: ChartTextItem): string => x.place.replace(/\d+/gu, "");
  const count = (all: readonly ChartTextItem[], kind: string): number => all.filter((x) => kindOf(x) === kind).length;
  const at = new Map(now.map((x) => [x.place, x.text.trim()] as const));
  const out = new Map<string, string>();
  for (const g of gone) {
    const there = new Set(old.flatMap((x) => (x.text.trim() === g && count(old, kindOf(x)) === count(now, kindOf(x)) ? [at.get(x.place) ?? ""] : [])).filter((t) => came.includes(t)));
    const [one] = there.size === 1 ? there : gone.length === 1 && came.length === 1 ? came : [];
    if (one !== undefined) out.set(g, one);
  }
  return out;
}

const textOf = (c: CellModel): string | null => (c.formula === null && c.input.kind === "text" ? c.input.s.trim() : null);
const cellsOf = (sheet: SheetModel): CellModel[] => sheet.cells.rowNumbers().flatMap((r) => [...sheet.cells.row(r)]);

/** Functions that read words otherwise than whole and for being the same. */
const PARTS_OF_WORDS = /\b(?:LOOKUP|LEFT|RIGHT|MID|LEN|FIND|SEARCH|SUBSTITUTE|REPLACE|CODE|SORT|SORTBY|INDIRECT|OFFSET|TEXTBEFORE|TEXTAFTER|TEXTSPLIT)\s*\(/iu;
/** One that goes to the nearest unless it is told to find the same. */
const NEAREST = /\b(?:MATCH|VLOOKUP|HLOOKUP)\s*\((?![^]*,\s*(?:0|FALSE(?:\(\))?)\s*\))/iu;

/** The cells that say only one of these names and may say the other one. `drawn`: what charts are drawn from. */
function cellsToo(model: WorkbookModel, renamed: ReadonlyMap<string, string>, drawn: (sheet: SheetModel, row: number, col: number) => boolean): BookCell[] {
  const formulas = model.sheets.flatMap((sheet) => cellsOf(sheet).flatMap((c) => (c.formula === null ? [] : [{ sheet, text: c.formula.stored, refs: refsIn(c.formula.stored) }])));
  const literals = formulas.flatMap((f) => [...f.text.matchAll(/"((?:[^"]|"")*)"/gu)].map((m) => (m[1] ?? "").toLowerCase()));
  const heads = new Set(model.sheets.flatMap((sheet) => sheet.tables.flatMap((t) => (t.header ? Array.from({ length: t.range.right - t.range.left + 1 }, (_, k) => `${sheet.key} ${t.range.top} ${t.range.left + k}`) : []))));
  return [...renamed].flatMap(([name, other]): BookCell[] => {
    if (literals.some((l) => l.includes(name.toLowerCase()))) return [];
    const all = model.sheets.flatMap((sheet) => cellsOf(sheet).flatMap((c) => (textOf(c) === name ? [{ sheet, row: c.at.row, col: c.at.col }] : [])));
    const found = all.filter((x) => !drawn(x.sheet, x.row, x.col));
    if (found.length === 0 || found.length < all.length) return [];
    const readers = formulas.filter((f) => f.refs.some((ref) => found.some((x) => readOf(ref, { sheet: x.sheet, top: x.row, bottom: x.row, left: x.col, right: x.col }, f.sheet.key) !== null)));
    if (readers.some((f) => PARTS_OF_WORDS.test(f.text) || NEAREST.test(f.text))) return [];
    // Where a formula looks for the same words, all that say them have to say the others, and nothing else may yet.
    const isLookedFor = readers.some((f) => !/^=?\s*[^()"&,;+*/^<>-]+$/u.test(f.text));
    const stands = model.sheets.some((sheet) => cellsOf(sheet).some((c) => textOf(c) === other && !drawn(sheet, c.at.row, c.at.col)));
    const free = found.filter((x) => !heads.has(`${x.sheet.key} ${x.row} ${x.col}`));
    if (isLookedFor && (stands || free.length < found.length)) return [];
    return free.map((x) => ({ ref: formatA1({ top: x.row, bottom: x.row, left: x.col, right: x.col }, x.sheet.name), index: 0, value: other }));
  });
}

/** The file `now` with the names that charts of `was` say otherwise there in the other cells of their workbooks as well. */
export function chartBooksFollowed(was: OpenDocument, now: OpenDocument): OpenDocument {
  const edits = new Map<PartName, PartEdit>();
  const parts = packageParts(now);
  for (const { name } of parts) {
    if (!/\/charts?\/[^/]*\.xml$/iu.test(name) || packagePart(was, name) === undefined || packagePart(was, name) === packagePart(now, name)) continue;
    const renamed = renamedIn(chartWords(was, name), chartWords(now, name));
    const part = renamed.size === 0 ? null : chartBookOf(now, name);
    const book = part === null ? "none" : openEmbedded(now, part);
    if (part === null || typeof book === "string") continue;
    // Another chart may be drawn from the same workbook, and says what it did.
    const others: Drawn[] = parts.flatMap((p) => (/\/charts?\/[^/]*\.xml$/iu.test(p.name) && chartBookOf(now, p.name) === part ? areasDrawn(now, p.name).areas : []));
    const isDrawn = (sheet: SheetModel, row: number, col: number): boolean => others.some((a) => a.sheet === sheet.name.toLowerCase() && row >= a.area.top && row <= a.area.bottom && col >= a.area.left && col <= a.area.right);
    const cells = cellsToo(book.model, renamed, isDrawn);
    const wrote = cells.length === 0 ? null : writtenBook(book, cells);
    if (wrote?.ok === true) edits.set(part, { part, bytes: wrote.bytes });
  }
  const made = edits.size === 0 ? null : replaceParts(now, [...edits.values()]);
  return made?.ok === true ? made.doc : now;
}
