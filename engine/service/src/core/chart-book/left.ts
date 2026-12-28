// Where the workbook behind a chart still has words that the chart says no more: whoever gets the file opens it with
// "Edit Data" and reads them.
import type { OpenDocument } from "@agentic-office/contracts";
import { formatA1, type PartName } from "@agentic-office/types";
import { cellPoint, chartWords, goneWords, openEmbedded, stretchesLeft, type EmbeddedBook } from "../charts/index.ts";
import { packagePart, packageParts, partXml } from "../opc/index.ts";
import { decodeText } from "../xml/escape.ts";
import { chartBookOf } from "./drawn.ts";

export interface BookWords {
  /** The words, as they stand there. */
  readonly words: readonly string[];
  readonly cells: readonly { readonly sheet: string; readonly cells: readonly string[] }[];
  /** Where else, in words: "the name of a sheet", "a comment". */
  readonly beside: readonly string[];
}

const BESIDE: readonly (readonly [part: RegExp, where: string])[] = [
  [/\/(?:comments|threadedComment)\d*\.xml$|\/persons\//u, "a comment"],
  [/\/pivot(?:Cache|Tables)\//u, "a pivot table"],
  [/^\/docProps\/|\/customXml\//u, "its properties"],
  [/\/externalLinks\//u, "a link to another workbook"],
  [/\/(?:drawings|charts)\//u, "a drawing"],
  [/\/tables\//u, "a table's heads"],
];

/** Where these words stand in a workbook; null where they do nowhere. */
export function wordsInBook({ doc, model }: EmbeddedBook, gone: ReadonlySet<string>): BookWords | null {
  const words = new Set<string>();
  const says = (text: string): boolean => {
    const own = stretchesLeft(text, gone);
    for (const w of own) words.add(w);
    return own.length > 0;
  };
  const cells = model.sheets.flatMap((s) => {
    const own = s.cells.rowNumbers().flatMap((r) => s.cells.row(r).filter((c) => says(`${cellPoint(c) ?? ""}`) || (c.formula !== null && says(c.formula.stored))).map((c) => formatA1({ top: r, bottom: r, left: c.at.col, right: c.at.col }, null)));
    return own.length === 0 ? [] : [{ sheet: s.name, cells: own }];
  });
  const beside = new Set<string>();
  if (model.sheets.map((s) => says(s.name)).includes(true)) beside.add("the name of a sheet");
  if (model.names.map((n) => says(n.name.replaceAll("_", " ")) || says(n.formula)).includes(true)) beside.add("a name for cells");
  for (const { name, xml } of packageParts(doc)) {
    const where = xml === null || name.endsWith(".rels") ? undefined : BESIDE.find(([part]) => part.test(name))?.[1];
    // Its words, and those that it keeps in attributes, as a pivot table does.
    if (where !== undefined && says(decodeText((xml?.text ?? "").replace(/<[^>]*>/gu, (tag) => ` ${[...tag.matchAll(/\s(?:v|name|displayName|caption)="([^"]*)"/gu)].map((m) => m[1]).join(" | ")} `)))) beside.add(where);
  }
  for (const s of model.sheets) {
    const x = s.part === null ? undefined : partXml(doc, s.part);
    if (says(decodeText([...(x?.ok === true ? x.xml.text : "").matchAll(/<(?:\w+:)?(?:odd|even|first)(?:Header|Footer)>([^<]*)</gu)].map((m) => m[1]).join(" ")))) beside.add("the head or foot of a sheet");
  }
  return words.size === 0 ? null : { words: [...words], cells, beside: [...beside] };
}

/** What the workbook of a chart still has of the words that the chart had in `was` and has no more in `now`; null for nothing. */
export function leftInChartBook(was: OpenDocument, now: OpenDocument, chart: PartName): BookWords | null {
  if (packagePart(was, chart) === undefined || packagePart(was, chart) === packagePart(now, chart)) return null;
  const gone = goneWords(chartWords(was, chart).map((x) => x.text), chartWords(now, chart).map((x) => x.text));
  const part = gone.size === 0 ? null : chartBookOf(now, chart);
  const book = part === null ? "none" : openEmbedded(now, part);
  return typeof book === "string" ? null : wordsInBook(book, gone);
}

/** "All!A2, B7 and in a comment", at most so many cells of a sheet. */
export function placesSaid({ cells, beside }: BookWords, most = 6): string {
  const quoted = (name: string): string => (/^[\p{L}_][\p{L}\p{N}_.]*$/u.test(name) ? name : `'${name.replaceAll("'", "''")}'`);
  const on = cells.map((s) => `${quoted(s.sheet)}!${s.cells.slice(0, most).join(", ")}${s.cells.length > most ? ` and ${s.cells.length - most} more` : ""}`);
  return [...on, ...beside.map((b) => `in ${b}`)].join("; ");
}
