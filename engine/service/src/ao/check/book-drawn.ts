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

/** What each sheet's drawing holds beside its charts, on the sheet's home. */
export function drawnThings(doc: OpenDocument, model: WorkbookModel, homeOf: (s: SheetModel) => string): Thing[] {
  return model.kept.flatMap((k) => {
    const sheet = k.kind === "drawing" ? model.sheets.find((s) => s.key === k.sheet) : undefined;
    const xml = sheet === undefined ? undefined : packagePart(doc, k.part)?.xml?.text;
    if (sheet === undefined || xml === undefined) return [];
    return [...xml.matchAll(ANCHOR)].flatMap((m) => anchored(doc, k.part, m[0], homeOf(sheet)) ?? []);
  });
}
