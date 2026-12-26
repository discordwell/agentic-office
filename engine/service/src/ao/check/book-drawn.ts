// The pictures, shapes, text boxes and slicers of a sheet's drawing, read from its anchors (ECMA-376 Part 1, 20.5): the
// workbook model reads its charts alone.
import type { OpenDocument } from "@agentic-office/contracts";
import { formatA1, type PartName } from "@agentic-office/types";
import { packagePart } from "../../core/index.ts";
import type { SheetModel, WorkbookModel } from "../../core/sml/index.ts";
import { decodeAttribute } from "../../core/xml/index.ts";
import { mediaSign, partAt } from "./media.ts";
import type { Thing } from "./things.ts";

const ANCHOR = /<(?:\w+:)?(twoCellAnchor|oneCellAnchor|absoluteAnchor)\b[\s\S]*?<\/(?:\w+:)?\1>/gu;
const FROM = /<(?:\w+:)?from>\s*<(?:\w+:)?col>(\d+)<[\s\S]*?<(?:\w+:)?row>(\d+)</u;
const WORDS = /<a:t>([^<]*)<\/a:t>/gu;

const attr = (xml: string, name: string): string =>
  decodeAttribute(new RegExp(`\\s${name}="([^"]*)"`, "u").exec(xml)?.[1] ?? "");

function anchored(doc: OpenDocument, part: PartName, xml: string, home: string): Thing | null {
  const at = FROM.exec(xml);
  const cell = at === null ? null : { row: Number(at[2]) + 1, col: Number(at[1]) + 1 };
  const place = cell === null ? "" : `at ${formatA1({ top: cell.row, bottom: cell.row, left: cell.col, right: cell.col }, null)}`;
  const thing = { home, place, beside: [], ...(cell === null ? {} : { seat: { edges: [cell.col, cell.row] } }) };
  if (/<(?:\w+:)?slicer\b/u.test(xml)) return { ...thing, kind: "slicer", same: attr(xml, "name"), words: attr(xml, "name") };
  // A chart is the model's to tell, a control's shape its control's.
  if (/<c:chart\b|<cx:chart\b/u.test(xml) || /macro="[^"]+"[^>]*>\s*<(?:\w+:)?nvSpPr>\s*<(?:\w+:)?cNvPr[^>]*hidden="1"/u.test(xml)) return null;
  if (/<(?:\w+:)?pic\b/u.test(xml)) {
    const media = mediaSign(doc, partAt(doc, part, attr(xml, "\\w+:embed")));
    return { ...thing, kind: "picture", same: media || attr(xml, "name"), words: attr(xml, "descr") };
  }
  const words = [...xml.matchAll(WORDS)].map((m) => decodeAttribute(m[1] ?? "")).join("").trim();
  return { ...thing, kind: words === "" ? "shape" : "text box", same: words || attr(xml, "name"), words };
}

/** Each anchor of the sheets' drawings, with its sheet and the part it stands in. */
export function anchorsOf(doc: OpenDocument, model: WorkbookModel): { readonly sheet: SheetModel; readonly part: PartName; readonly xml: string }[] {
  return model.kept.flatMap((k) => {
    const sheet = k.kind === "drawing" ? model.sheets.find((s) => s.key === k.sheet) : undefined;
    const xml = sheet === undefined ? undefined : packagePart(doc, k.part)?.xml?.text;
    if (sheet === undefined || xml === undefined) return [];
    return [...xml.matchAll(ANCHOR)].map((m) => ({ sheet, part: k.part, xml: m[0] }));
  });
}

/** What each sheet's drawing holds beside its charts, on the sheet's home. */
export const drawnThings = (doc: OpenDocument, model: WorkbookModel, homeOf: (s: SheetModel) => string): Thing[] =>
  anchorsOf(doc, model).flatMap(({ sheet, part, xml }) => anchored(doc, part, xml, homeOf(sheet)) ?? []);

/** A picture by its own bytes and the cell it hangs on. */
export interface Hung {
  readonly same: string;
  readonly row: number;
  readonly col: number;
  /** Whether it lies in that cell's row, or reaches no further than into the next. */
  readonly inRow: boolean;
}
const TO_ROW = /<(?:\w+:)?to>[\s\S]*?<(?:\w+:)?row>(\d+)</u;
const DOWN = /<(?:\w+:)?rowOff>(-?\d+)</u;
const HIGH = /<(?:\w+:)?ext\s[^>]*?\bcy="(\d+)"/u;
/** A point in the drawing's units, and the height in points of a row that states none. */
const [POINT, ROW] = [12700, 15];

/** The pictures that hang on each sheet's cells. */
export function hungPictures(doc: OpenDocument, model: WorkbookModel): ReadonlyMap<SheetModel, readonly Hung[]> {
  const hung = anchorsOf(doc, model).flatMap(({ sheet, part, xml }) => {
    const [thing, end] = [anchored(doc, part, xml, ""), TO_ROW.exec(xml)?.[1]];
    if (thing?.kind !== "picture" || thing.seat === undefined) return [];
    const [col = 0, row = 0] = thing.seat.edges;
    const middle = Number(DOWN.exec(xml)?.[1] ?? 0) + Number(HIGH.exec(xml)?.[1] ?? Infinity) / 2;
    const inRow = end === undefined ? middle <= (sheet.rows.get(row)?.size ?? sheet.defaultHeight ?? ROW) * POINT : Number(end) <= row;
    return [{ sheet, picture: { same: thing.same, row, col, inRow } }];
  });
  return new Map([...Map.groupBy(hung, (h) => h.sheet)].map(([sheet, all]) => [sheet, all.map((h) => h.picture)]));
}
