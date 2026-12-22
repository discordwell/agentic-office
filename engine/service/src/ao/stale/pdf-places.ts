// The places of a PDF's words, read from its folder: each field of its form under its label, the notes ao wrote, and
// what its pages print, where a raised digit is set like any other: a line each, or as headings, rows and what the
// pages repeat.
import type { Place } from "./places.ts";

export interface PdfWords {
  readonly fields: readonly { readonly anchor: string; readonly name: string; readonly value: string }[];
  readonly notes: readonly { readonly anchor: string; readonly text: string; readonly mine: boolean }[];
  /** The folder's files, by path. */
  readonly files: Readonly<Record<string, string>>;
}

const lineOf = (text: string, anchor: string): number => text.split("\n").findIndex((l) => l.includes(`{${anchor}}`)) + 1;

export function pdfPlaces({ fields, notes, files }: PdfWords): Place[] {
  const [form = "", noted = ""] = [files["fields.md"], files["notes.md"]];
  return [
    ...fields.flatMap(({ anchor, name, value }): Place[] =>
      value === "" ? [] : [{ id: anchor, at: `fields.md line ${lineOf(form, anchor)}`, text: value, kind: "line", label: name }],
    ),
    ...notes.flatMap(({ anchor, text, mine }): Place[] =>
      mine ? [{ id: anchor, at: `notes.md line ${lineOf(noted, anchor)}`, text, kind: "aside" }] : [],
    ),
  ];
}

/** What the pages print, a line each. */
export const printedPlaces = (files: PdfWords["files"]): Place[] =>
  Object.entries(files)
    .filter(([path]) => path.startsWith("pages/"))
    .flatMap(([path, text]) =>
      text.split("\n").map((line, k): Place => ({ id: `${path} ${k}`, at: `${path} line ${k + 1}`, text: line, kind: "line", flat: true })),
    );

const ROW = " · ";
const CELL = " | ";
/** The lines at a page's top and at its foot, past ao's own line at the top, among which what the pages repeat stands. */
const EDGE = 2;

const numberless = (line: string): string => line.replace(/\d+/gu, "#");

/**
 * The lines that stand at the top or the foot of more pages than one, less their numbers: false for one that has other
 * numbers on another page, as a page's number has.
 */
function repeatedIn(pages: readonly (readonly string[])[]): ReadonlyMap<string, boolean> {
  const by = Map.groupBy(
    pages.flatMap((lines) => [...new Set([...lines.slice(0, EDGE), ...lines.slice(-EDGE)])]),
    numberless,
  );
  return new Map([...by].flatMap(([line, all]) => (all.length > 1 ? [[line, new Set(all).size === 1] as const] : [])));
}

/** What the pages print by the kind of each line of their files, a table's rows one by one, less the pages' numbers: what a save compares. */
export function pagePlaces(files: PdfWords["files"]): Place[] {
  const pages = Object.entries(files)
    .filter(([path]) => path.startsWith("pages/"))
    .map(([path, text]) => ({ path, lines: text.trimEnd().split("\n").slice(1) }));
  const repeated = repeatedIn(pages.map((p) => p.lines));
  return pages.flatMap(({ path, lines }) =>
    lines.flatMap((text, k): Place[] => {
      const place = { id: `${path} ${k}`, at: `${path} line ${k + 2}`, text, flat: true } as const;
      const same = repeated.get(numberless(text));
      if (same !== undefined) return same ? [{ ...place, kind: "running" }] : [];
      if (text.startsWith("# ")) return [{ ...place, text: text.slice(2), kind: "head" }];
      const rows = text.split(ROW);
      if (rows.length < 2 || !rows.every((r) => r.includes(CELL))) return [{ ...place, kind: "line" }];
      return rows.map((row, n): Place => ({
        ...{ ...place, id: `${place.id} ${n}`, text: row, kind: "row", table: place.id, under: rows[0] ?? "" },
        cells: row.split(CELL),
      }));
    }),
  );
}
