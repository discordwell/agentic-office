// Whole rows' and columns' looks in a worksheet part, as Excel writes them (ECMA-376 Part 1, 18.3.1.13 col and
// 18.3.1.73 row): a column's xf as its <col>'s style, with the sheet's default width where the entry gives none, as
// Excel writes a column given a look and no width; a row's as its <row>'s s with customFormat="1", a row the part
// lacks placed in row order with no cells. Every other character of the part is kept.
import type { OpenDocument } from "@agentic-office/contracts";
import type { XfIndex } from "@agentic-office/types";
import type { PartEdit } from "../opc/index.ts";
import { attrAt, attrSplice, rowsOf, sheetDataOf, tokensOf } from "../refs/sheet-xml.ts";
import type { LineWrite } from "../sheet-ops/context.ts";
import type { SheetModel, WorkbookModel } from "../sml/index.ts";
import {
  elementRange,
  spliceXml,
  tagName,
  TOKEN,
  type XmlSplice,
  type XmlTokens,
} from "../xml/index.ts";
import { colsSplice } from "./layout.ts";
import { cellPrefix } from "./rows.ts";

type Row = ReturnType<typeof rowsOf>[number];

/** Each held row's s and customFormat set on its <row>. */
function heldSplices(t: XmlTokens, held: readonly Row[], rows: ReadonlyMap<number, XfIndex>) {
  return held.flatMap((r): XmlSplice[] => {
    const xf = rows.get(r.row);
    if (xf === undefined) return [];
    const s = attrSplice(t, r.el, "s", String(xf));
    const custom = attrAt(t, r.el, "customFormat")?.value;
    if (custom === "1" || custom === "true") return [s];
    if (custom !== undefined) return [s, attrSplice(t, r.el, "customFormat", "1")];
    // Both new: one insert at the same place, as two splices there may not share it.
    return [{ ...s, text: `${s.text} customFormat="1"` }];
  });
}

/** A <row> with no cells for each row the part lacks, before the first row below it. */
function freshSplices(
  t: XmlTokens,
  data: number,
  held: readonly Row[],
  fresh: readonly (readonly [number, XfIndex])[],
  p: string,
): XmlSplice[] {
  const text = (n: number, xf: XfIndex): string => `<${p}row r="${n}" s="${xf}" customFormat="1"/>`;
  if (t.kind[data] === TOKEN.empty) {
    const name = tagName(t, data);
    const body = fresh.map(([n, xf]) => text(n, xf)).join("");
    return [{ ...elementRange(t, data), text: `<${name}>${body}</${name}>` }];
  }
  const end = t.start[t.pair[data] ?? data] ?? 0;
  const byOffset = new Map<number, string[]>();
  let k = 0;
  for (const [n, xf] of fresh) {
    while (k < held.length && (held[k]?.row ?? 0) < n) k++;
    const next = held[k];
    const at = next === undefined ? end : (t.start[next.el] ?? end);
    const texts = byOffset.get(at);
    if (texts === undefined) byOffset.set(at, [text(n, xf)]);
    else texts.push(text(n, xf));
  }
  return [...byOffset].map(([at, texts]) => ({ from: at, to: at, text: texts.join("") }));
}

/** Each row's s and customFormat set on its <row>, and a <row> with no cells for a row the part lacks. */
function rowSplices(t: XmlTokens, rows: ReadonlyMap<number, XfIndex>, p: string): XmlSplice[] {
  const data = sheetDataOf(t);
  const held = rowsOf(t, data);
  const there = new Set(held.map((r) => r.row));
  const fresh = [...rows].filter(([n]) => !there.has(n)).toSorted(([a], [b]) => a - b);
  return [
    ...heldSplices(t, held, rows),
    ...(fresh.length === 0 ? [] : freshSplices(t, data, held, fresh, p)),
  ];
}

/** A column's style set on its <col>, which takes the sheet's default width when it gives none. */
function colSets(
  sheet: SheetModel,
  cols: ReadonlyMap<number, XfIndex>,
): Map<number, (attrs: Map<string, string>) => void> {
  return new Map(
    [...cols].map(([col, xf]) => [
      col,
      (attrs: Map<string, string>) => {
        attrs.set("style", String(xf));
        // Unrounded: the column keeps the very width it had.
        if (!attrs.has("width")) attrs.set("width", String(sheet.defaultWidth));
      },
    ]),
  );
}

/** Each sheet's part with the looks `lines` give its whole rows and columns. */
export function lineLooksEdits(
  doc: OpenDocument,
  model: WorkbookModel,
  lines: readonly LineWrite[],
): PartEdit[] {
  const edits: PartEdit[] = [];
  for (const sheet of model.sheets) {
    const mine = lines.filter((l) => l.line.sheet === sheet.key);
    if (mine.length === 0) continue;
    if (sheet.part === null) throw new RangeError(`sheet ${sheet.name} has no part to write`);
    const of = (axis: LineWrite["line"]["axis"]): Map<number, XfIndex> =>
      new Map(mine.filter((l) => l.line.axis === axis).map((l) => [l.line.n, l.xf]));
    const [rows, cols] = [of("rows"), of("cols")];
    const t = tokensOf(doc, sheet.part);
    const p = cellPrefix(t);
    const splices = [
      ...(cols.size === 0 ? [] : [colsSplice(t, colSets(sheet, cols), p)]),
      ...rowSplices(t, rows, p),
    ];
    edits.push({ part: sheet.part, text: spliceXml(t.source, splices) });
  }
  return edits;
}
