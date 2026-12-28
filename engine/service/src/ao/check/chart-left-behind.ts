// The names a chart of a Word file no longer shows and its own workbook still holds. A script that cuts a chart's data
// down, or gives a person another name in it, writes the chart's part; the workbook beside it, which Word opens on "Edit
// Data", keeps each row. Certain, since the cell the old chart read the name from still holds it.
import type { OpenDocument } from "@agentic-office/contracts";
import { formatA1, parseA1, type Area, type PartName } from "@agentic-office/types";
import { namedPart, packageParts, partKey, usedParts } from "../../core/index.ts";
import { cellPoint, chartSource, openEmbedded, readChart, refCells, type ChartRead } from "../../core/charts/index.ts";
import { chartBookOf, leftInChartBook, placesSaid } from "../../core/chart-book/index.ts";
import type { SheetModel } from "../../core/sml/index.ts";
import { every, slideName, type DeckRead } from "./deck-things.ts";
import { cut, some, type Finding } from "./things.ts";

const CHART_PART = /\/charts\/[^/]+\.xml$/iu;
/** A name has letters; figures, dates and quarters are values that another takes the place of. */
const NAME = /\p{L}{3}/u;

interface Label {
  readonly text: string;
  readonly ref: string;
  /** Which cell of `ref` it was read from. */
  readonly at: number;
  readonly series: boolean;
}

const chartAt = (doc: OpenDocument, part: PartName): ChartRead | null => {
  const n = namedPart(doc, part);
  const read = n === null ? null : readChart(n.t);
  return read === null || read.ex ? null : read;
};

/** The names of the chart's series and the words of its categories, each with the cell it was read from. */
function labelsOf(chart: ChartRead): Label[] {
  const names = chart.series.flatMap(({ name }): Label[] => (name?.ref == null ? [] : [{ text: name.text.trim(), ref: name.ref, at: 0, series: true }]));
  const words = chart.series.flatMap(({ categories: c }): Label[] =>
    c.ref === null || c.kind !== "text" ? [] : c.points.flatMap((p, at) => (typeof p === "string" ? [{ text: p.trim(), ref: c.ref ?? "", at, series: false }] : [])),
  );
  return [...new Map([...names, ...words].map((l) => [`${l.ref} ${l.at}`, l])).values()];
}

/** The filled cells of a category's row or a series' column, or of the row where the categories stand in one. */
function lineOf(sheet: SheetModel, row: number, col: number, across: boolean): Area {
  const filled = (r: number, c: number): boolean => (cellPoint(sheet.cells.get(r, c)) ?? "") !== "";
  let end = across ? col : row;
  while (across ? filled(row, end + 1) : filled(end + 1, col)) end++;
  return across ? { top: row, bottom: row, left: col, right: end } : { top: row, bottom: end, left: col, right: col };
}

interface Kept {
  readonly text: string;
  readonly sheet: string;
  readonly cells: Area;
  /** What the chart shows from that cell now; null where it reads it no more. */
  readonly now: string | null;
}

function keptOf(old: ChartRead, now: ChartRead, sheetOf: (ref: string) => ReturnType<typeof refCells>, shown: string): Kept[] {
  const labels = labelsOf(now);
  const drawn = new Set(labels.map((l) => l.text));
  const place = (ref: string, at: number): string => {
    const r = sheetOf(ref);
    const c = r?.cells[at];
    return r === null || c === undefined ? "" : `${r.sheet.name}!${c.row}:${c.col}`;
  };
  const nowAt = new Map(labels.map((l) => [place(l.ref, l.at), l.text]));
  return labelsOf(old).flatMap((l): Kept[] => {
    const r = sheetOf(l.ref);
    const c = r?.cells[l.at];
    if (r === null || c === undefined || !NAME.test(l.text) || drawn.has(l.text) || shown.includes(l.text)) return [];
    if (String(cellPoint(r.sheet.cells.get(c.row, c.col)) ?? "").trim() !== l.text) return [];
    const other = nowAt.get(place(l.ref, l.at)) ?? null;
    if (other !== null && /\d/u.test(l.text)) return [];
    // A table's heading cannot stand empty.
    if (other === null && l.series && r.sheet.tables.length > 0) return [];
    const down = l.series ? r.area.top < r.area.bottom : r.area.left < r.area.right;
    const cells = other === null ? lineOf(r.sheet, c.row, c.col, l.series ? down : !down) : { top: c.row, bottom: c.row, left: c.col, right: c.col };
    return [{ text: l.text, sheet: r.sheet.name, cells, now: other }];
  });
}

function said(chart: ChartRead, book: PartName, kept: readonly Kept[]): Finding {
  const title = chart.title?.text.replace(/\s+/gu, " ").trim() ?? "";
  const name = title === "" ? "a chart" : `the chart "${cut(title)}"`;
  const names = some([...new Set(kept.map((k) => `"${cut(k.text, 40)}"`))]);
  const sheets = [...Map.groupBy(kept, (k) => k.sheet)];
  const calls = sheets.flatMap(([sheet, ks]) => {
    const empty = ks.filter((k) => k.now === null).map((k) => `"${formatA1(k.cells, null)}"`);
    return [
      ...(empty.length === 0 ? [] : [`\`for c in [c for r in (${empty.join(", ")}${empty.length === 1 ? "," : ""}) for row in wb["${sheet}"][r] for c in row]: c.value = None\``]),
      ...ks.flatMap((k) => (k.now === null ? [] : [`\`wb["${sheet}"]["${formatA1(k.cells, null)}"] = ${JSON.stringify(k.now)}\``])),
    ];
  });
  return {
    key: `left behind chart ${book}`,
    at: name,
    seen: `its own workbook still holds ${names}, which the chart no longer shows: anybody who opens its data in Word sees ${kept.length === 1 ? "it" : "them"}`,
    fix: `Make that workbook's cells what the chart shows (python-docx and openpyxl: \`p = next(p for p in doc.part.package.iter_parts() if p.partname == "${book}")\`, \`wb = load_workbook(BytesIO(p.blob))\`, ${calls.join(", ")}, \`b = BytesIO()\`, \`wb.save(b)\`, \`p._blob = b.getvalue()\`, then save)`,
    rank: 2,
  };
}

/** Words that the chart said and that stand anywhere else in its workbook, beside its figures or on another sheet. */
function wordsLeft(chart: ChartRead, part: PartName, book: PartName, was: OpenDocument, now: OpenDocument, own: readonly Kept[], slide: string): Finding[] {
  const all = leftInChartBook(was, now, part);
  const isKnown = (sheet: string, cell: string): boolean => {
    const at = parseA1(cell);
    return at.ok && own.some((k) => k.sheet === sheet && at.range.top >= k.cells.top && at.range.top <= k.cells.bottom && at.range.left >= k.cells.left && at.range.left <= k.cells.right);
  };
  const cells = (all?.cells ?? []).map((s) => ({ ...s, cells: s.cells.filter((c) => !isKnown(s.sheet, c)) })).filter((s) => s.cells.length > 0);
  if (all === null || (cells.length === 0 && all.beside.length === 0)) return [];
  const title = chart.title?.text.replace(/\s+/gu, " ").trim() ?? "";
  return [{
    key: `left behind chart words ${book}`,
    at: `${slide}${title === "" ? "a chart" : `the chart "${cut(title)}"`}`,
    seen: `its own workbook still says ${some(all.words.map((w) => `"${cut(w, 40)}"`))}, which the chart no longer does (${placesSaid({ ...all, cells })}): anybody who opens its data reads ${all.words.length === 1 ? "it" : "them"}`,
    fix: `Write there what the chart says now, or take out of ${book} what the chart does not draw (openpyxl)`,
    rank: 2,
  }];
}

/** The same of a deck's charts, each with its slide. */
export const chartWordsBehind = (was: DeckRead, now: DeckRead): Finding[] =>
  now.deck.slides.flatMap((s) =>
    every(s.pieces).flatMap((p) => {
      const part = p.kind === "chart" ? p.kept?.parts[0] : undefined;
      const chart = part === undefined ? null : chartAt(now.doc, part);
      const book = part === undefined ? null : chartBookOf(now.doc, part);
      return part === undefined || chart === null || book === null ? [] : wordsLeft(chart, part, book, was.doc, now.doc, [], `${slideName(now.deck, s)}, `);
    }),
  );

/** `shown`: the words of the new file's text. */
export function chartRowsLeft(was: OpenDocument, now: OpenDocument, shown: string): Finding[] {
  const used = usedParts(now);
  return packageParts(now).flatMap(({ name }): Finding[] => {
    if (!CHART_PART.test(name) || !used.has(partKey(name))) return [];
    const [old, chart] = [chartAt(was, name), chartAt(now, name)];
    const source = chart === null ? null : chartSource(now, name, chart);
    if (old === null || chart === null || source?.kind !== "embedded") return [];
    const book = openEmbedded(now, source.part);
    if (typeof book === "string") return [];
    const kept = keptOf(old, chart, (ref) => refCells(book.model, ref), shown);
    return [...(kept.length === 0 ? [] : [said(chart, source.part, kept)]), ...wordsLeft(chart, name, source.part, was, now, kept, "")];
  });
}
