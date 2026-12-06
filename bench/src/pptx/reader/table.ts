// Tables in a graphic frame (ECMA-376 Part 1) and the table styles part: cell text, spans, merges, insets, and each
// style part's text look, which the resolver applies by the table's band flags.
import type { FontRef } from "@agentic-office/contracts";
import { elements } from "../../reference/xml.ts";
import { colorIn } from "./color.ts";
import type { CellRead, ColorRead, TableBand, TableRead, TableStyleRead } from "./model.ts";
import { textBody } from "./text.ts";
import { at, flag, int, kid, kids, NS, textOf, type XElement } from "./xml.ts";

const A = NS.a;
const BANDS: readonly TableBand[] = [
  "firstRow",
  "firstCol",
  "lastRow",
  "lastCol",
  "bandRow",
  "bandCol",
];

function cell(tc: XElement): CellRead {
  const pr = kid(tc, A, "tcPr");
  const inset = (n: string): Partial<Record<string, number>> => {
    const v = int(at(pr, n));
    return v === undefined ? {} : { [n.slice(3).toLowerCase()]: v };
  };
  return {
    text: textBody(kid(tc, A, "txBody")),
    gridSpan: int(at(tc, "gridSpan")) ?? 1,
    rowSpan: int(at(tc, "rowSpan")) ?? 1,
    hMerge: flag(at(tc, "hMerge")) ?? false,
    vMerge: flag(at(tc, "vMerge")) ?? false,
    insets: { ...inset("marL"), ...inset("marR"), ...inset("marT"), ...inset("marB") },
    anchor: at(pr, "anchor") ?? null,
  };
}

/** a:graphicData holding a:tbl. */
export function readTable(data: XElement): TableRead | null {
  const tbl = kid(data, A, "tbl");
  if (tbl === undefined) return null;
  const pr = kid(tbl, A, "tblPr");
  const styleId = kid(pr, A, "tableStyleId");
  return {
    cols: kids(kid(tbl, A, "tblGrid") ?? tbl, A, "gridCol").map((c) => int(at(c, "w")) ?? 0),
    rows: kids(tbl, A, "tr").map((tr) => ({
      h: int(at(tr, "h")) ?? 0,
      cells: kids(tr, A, "tc").map(cell),
    })),
    style: styleId === undefined ? null : textOf(styleId).trim(),
    bands: Object.fromEntries(BANDS.map((b) => [b, flag(at(pr, b)) ?? false])) as Record<
      TableBand,
      boolean
    >,
  };
}

function fontOf(tx: XElement): FontRef | undefined {
  const ref = kid(tx, A, "fontRef");
  if (ref !== undefined) {
    const idx = at(ref, "idx");
    if (idx === "major" || idx === "minor") return { theme: idx, script: "lt" };
  }
  const latin = at(kid(kid(tx, A, "font"), A, "latin"), "typeface");
  return latin === undefined ? undefined : { name: latin };
}

/** a:tcTxStyle's colour: a colour child of its own, else the colour inside a:fontRef. */
function colorOf(tx: XElement): ColorRead | undefined {
  return colorIn(tx) ?? colorIn(kid(tx, A, "fontRef")) ?? undefined;
}

/** b and i are ST_OnOffStyleType: "on", "off" or "def", where "def" states nothing. */
const onOff = (v: string | undefined): boolean | undefined =>
  v === "on" ? true : v === "off" ? false : undefined;

/** ppt/tableStyles.xml's styles by styleId. */
export function readTableStyles(root: XElement | undefined): Map<string, TableStyleRead> {
  const out = new Map<string, TableStyleRead>();
  for (const s of root === undefined ? [] : kids(root, A, "tblStyle")) {
    const id = at(s, "styleId") ?? "";
    const parts = new Map<string, NonNullable<ReturnType<TableStyleRead["parts"]["get"]>>>();
    for (const part of elements(s)) {
      const tx = kid(part, A, "tcTxStyle");
      if (tx === undefined) continue;
      const look: Record<string, unknown> = {
        bold: onOff(at(tx, "b")),
        italic: onOff(at(tx, "i")),
        font: fontOf(tx),
        color: colorOf(tx),
      };
      parts.set(
        part.local,
        Object.fromEntries(Object.entries(look).filter(([, v]) => v !== undefined)),
      );
    }
    out.set(id, { id, parts });
  }
  return out;
}
