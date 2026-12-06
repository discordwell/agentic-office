// `<sheetData>` (ECMA-376 Part 1): rows and cells as stored. A row or cell with no `r` takes the place after the
// one before it, as Excel reads it. Values are typed by `t`; a number compares as a double, so "1.0" and "1E0" are
// one value.
import type { XElement } from "../../reference/xml.ts";
import { cellOf } from "./a1.ts";
import type { Cell, CellValue, RichText, RowFacts, StoredFormula } from "./model.ts";
import { richText, unescapeXstring } from "./strings.ts";
import { at, bool, elements, is, kid, NS, num, textOf } from "./xml.ts";

const FORMULA_KINDS = new Set(["normal", "shared", "array", "dataTable"]);

function formulaOf(f: XElement | undefined): StoredFormula | null {
  if (f === undefined) return null;
  const t = at(f, "t") ?? "normal";
  const si = at(f, "si");
  return {
    kind: (FORMULA_KINDS.has(t) ? t : "normal") as StoredFormula["kind"],
    text: unescapeXstring(textOf(f)),
    ref: at(f, "ref") ?? null,
    si: si === undefined ? null : num(si, -1),
    r1: at(f, "r1") ?? null,
    r2: at(f, "r2") ?? null,
    dt2D: bool(at(f, "dt2D")),
    dtr: bool(at(f, "dtr")),
    aca: bool(at(f, "aca")),
    ca: bool(at(f, "ca")),
  };
}

function valueOf(
  type: string,
  raw: string | null,
  inline: XElement | undefined,
  strings: readonly RichText[],
): CellValue | null {
  if (type === "inlineStr")
    return inline === undefined ? null : { kind: "text", value: richText(inline) };
  if (raw === null) return null;
  switch (type) {
    case "s": {
      const s = strings[num(raw, -1)];
      return s === undefined ? null : { kind: "text", value: s };
    }
    case "str":
      return { kind: "text", value: { text: raw, runs: null, phonetic: false } };
    case "b":
      return { kind: "bool", value: raw.trim() === "1" || raw.trim() === "true" };
    case "e":
      return { kind: "error", value: raw.trim() };
    case "d":
      return { kind: "date", value: raw.trim() };
    default: {
      const n = raw.trim() === "" ? Number.NaN : Number(raw);
      return Number.isFinite(n) ? { kind: "number", value: n } : null;
    }
  }
}

export interface SheetData {
  readonly cells: readonly Cell[];
  readonly rows: readonly RowFacts[];
}

export function readSheetData(
  sheetData: XElement | undefined,
  strings: readonly RichText[],
): SheetData {
  const cells: Cell[] = [];
  const rows: RowFacts[] = [];
  let rowNumber = 0;
  for (const row of sheetData === undefined ? [] : elements(sheetData)) {
    if (!is(row, NS.main, "row")) continue;
    rowNumber = num(at(row, "r"), rowNumber + 1);
    const ht = at(row, "ht");
    rows.push({
      row: rowNumber,
      hidden: bool(at(row, "hidden")),
      height: ht === undefined ? null : num(ht, 0),
      outline: num(at(row, "outlineLevel"), 0),
      xf: bool(at(row, "customFormat")) ? num(at(row, "s"), 0) : null,
    });
    let col = 0;
    for (const c of elements(row)) {
      if (!is(c, NS.main, "c")) continue;
      const r = at(c, "r");
      const place = r === undefined ? null : cellOf(r);
      col = place?.col ?? col + 1;
      const type = at(c, "t") ?? "n";
      const v = kid(c, NS.main, "v");
      const raw = v === undefined ? null : unescapeXstring(textOf(v));
      const cm = at(c, "cm");
      const vm = at(c, "vm");
      cells.push({
        row: place?.row ?? rowNumber,
        col,
        type,
        value: valueOf(type, raw, kid(c, NS.main, "is"), strings),
        raw,
        formula: formulaOf(kid(c, NS.main, "f")),
        xf: num(at(c, "s"), 0),
        cm: cm === undefined ? null : num(cm, 0),
        vm: vm === undefined ? null : num(vm, 0),
      });
    }
  }
  return { cells, rows };
}
