// A chart whose figures come from a workbook outside the file: which one, by the name the file has for it, and the
// figures that workbook has now in the cells the chart names, written to the chart's caches, which every viewer draws.
import type { OpenDocument } from "@agentic-office/contracts";
import type { PartName } from "@agentic-office/types";
import { DEFAULT_LIMITS, openPackage, partXml, replaceParts } from "../opc/index.ts";
import { readWorkbook, type WorkbookModel } from "../sml/index.ts";
import { spliceXml } from "../xml/patch.ts";
import { paletteOf } from "./colours.ts";
import { cellPoint, chartSource, refCells } from "./data.ts";
import { kindKept } from "./figures.ts";
import type { ChartRead } from "./model.ts";
import { readChart } from "./read.ts";
import { byX } from "./shown.ts";
import { dataSplices, type SeriesOut } from "./write.ts";

export interface LinkedBook {
  /** "file:///C:/fees/2027.xlsx", without the signs a link writes for others. */
  readonly workbook: string;
  /** The cells each series' values come from, in the chart's order. */
  readonly cells: readonly string[];
}

/** A reference without the name or number of the workbook it is in: `'[1]Fees 2027'!$B$2` is `'Fees 2027'!$B$2`. */
const inBook = (ref: string): string => ref.replace(/^('?)\[[^\]]*\]/u, "$1");

function plainName(target: string): string {
  try {
    return decodeURI(target);
  } catch {
    return target;
  }
}

/** The workbook a chart's figures come from; null for one packed in the file, or none. */
export function linkedBook(doc: OpenDocument, part: PartName, read: ChartRead): LinkedBook | null {
  const src = chartSource(doc, part, read);
  return src.kind !== "linked" ? null : { workbook: plainName(src.target), cells: read.series.flatMap((s) => (s.values.ref === null ? [] : [inBook(s.values.ref)])) };
}

export type FromBook =
  | { readonly ok: true; readonly doc: OpenDocument }
  /** `detail`: the sheet it lacks, or why. */
  | { readonly ok: false; readonly why: "not_linked" | "workbook_unread" | "sheet_missing" | "kind"; readonly detail: string };

type Points = (string | number | null)[];

export function chartFromBook(doc: OpenDocument, part: PartName, bytes: Uint8Array): FromBook {
  const x = partXml(doc, part);
  if (x?.ok !== true) return { ok: false, why: "kind", detail: "its part does not read as a chart" };
  const { tokens } = x.xml;
  const read = readChart(tokens);
  if (linkedBook(doc, part, read) === null) return { ok: false, why: "not_linked", detail: "" };
  const fixed = kindKept(tokens, read);
  if (fixed !== null) return { ok: false, why: "kind", detail: fixed.detail };
  if (byX(read)) return { ok: false, why: "kind", detail: `it is a ${read.plots[0]?.words ?? "scatter"} chart` };
  const opened = openPackage(bytes, DEFAULT_LIMITS, ["spreadsheet"]);
  const book = opened.ok ? readWorkbook(opened.doc) : null;
  if (book?.ok !== true) return { ok: false, why: "workbook_unread", detail: opened.ok ? "" : opened.refusal.detail };
  const missing: string[] = [];
  const pointsAt = (ref: string | null): Points | null => (ref === null ? null : cellsOf(book.model, inBook(ref), missing));
  const [first] = read.series;
  const categories = first === undefined || first.categories.kind === "multi" ? null : pointsAt(first.categories.ref);
  const series = read.series.map((s, from): SeriesOut => {
    const name = s.name?.from === "cell" ? pointsAt(s.name.ref) : null;
    const values = pointsAt(s.values.ref)?.map((v) => (typeof v === "number" ? v : null));
    const kept = s.values.points.map((v) => (typeof v === "number" ? v : null));
    return {
      from,
      name: name === null ? (s.name?.text ?? null) : name.filter((v) => v !== null).join(" "),
      nameRef: s.name?.from === "cell" ? s.name.ref : null,
      values: values ?? kept,
      ...(values === undefined ? { stays: true as const } : {}),
      valuesRef: s.values.ref,
    };
  });
  if (missing[0] !== undefined) return { ok: false, why: "sheet_missing", detail: missing[0] };
  const isNumbers = (list: Points): list is number[] => list.every((v) => typeof v === "number");
  const splices = dataSplices(
    tokens,
    read,
    {
      categories: categories === null ? null : isNumbers(categories) && first?.categories.kind === "number" ? categories : categories.map((v) => String(v ?? "")),
      categoriesRef: first?.categories.ref ?? null,
      series,
      colours: "position",
      labelFormat: undefined,
    },
    paletteOf(doc, part, tokens),
    null,
  );
  if (typeof splices === "string") return { ok: false, why: "kind", detail: splices };
  const made = replaceParts(doc, [{ part, text: spliceXml(tokens.source, splices) }]);
  return made.ok ? { ok: true, doc: made.doc } : { ok: false, why: "kind", detail: made.refusal.detail };
}

/** The cells a reference names as a chart caches them; one on a sheet the book lacks is put in `missing`. */
function cellsOf(book: WorkbookModel, ref: string, missing: string[]): Points | null {
  const r = refCells(book, ref);
  if (r === null) missing.push(ref);
  return r === null ? null : r.cells.map((c) => cellPoint(r.sheet.cells.get(c.row, c.col)));
}
