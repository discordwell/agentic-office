// The rows of a workbook that are out of view: hidden by hand, or by a filter, whose range and criteria the sheet's part
// or a table's holds. A file marks both alike, hidden="1", so a hidden row in the range of a filter with a criterion is
// one the filter hides, as Excel takes it on opening the file.
import type { OpenDocument } from "@agentic-office/contracts";
import type { PartName, RangeAt, SheetKey } from "@agentic-office/types";
import { partXml } from "../opc/index.ts";
import type { SheetModel, WorkbookModel } from "../sml/index.ts";
import { childElements, localName, tagName, type XmlTokens } from "../xml/index.ts";

type Rows = readonly [first: number, last: number, left: number, right: number];

const named = (t: XmlTokens, el: number, name: string): number[] =>
  childElements(t, el).filter((k) => localName(tagName(t, k)) === name);

/** Whether a part's own filter holds a criterion: a filter column with any child, as filters or top10. */
function filters(doc: OpenDocument, part: PartName | null): boolean {
  const read = part === null ? undefined : partXml(doc, part);
  if (read?.ok !== true) return false;
  const t = read.xml.tokens;
  const columns = named(t, t.root, "autoFilter").flatMap((f) => named(t, f, "filterColumn"));
  return columns.some((c) => childElements(t, c).length > 0);
}

interface OutOfView {
  readonly rows: readonly number[];
  /** The rows under each filter's header, and its columns. */
  readonly filters: readonly Rows[];
}

export class HiddenRows {
  readonly #doc: OpenDocument;
  readonly #sheets: ReadonlyMap<SheetKey, SheetModel>;
  readonly #seen = new Map<SheetKey, OutOfView>();

  constructor(doc: OpenDocument, model: WorkbookModel) {
    this.#doc = doc;
    const hides = (s: SheetModel): boolean => [...s.rows.values()].some((p) => p.hidden);
    this.#sheets = new Map(model.sheets.filter(hides).map((s) => [s.key, s]));
  }

  /** Whether a sheet hides any row. */
  on(sheet: SheetKey): boolean {
    return this.#sheets.has(sheet);
  }

  /** Whether any sheet does. */
  get any(): boolean {
    return this.#sheets.size > 0;
  }

  /** The hidden rows of a range in order: all of them, or those a filter hides. */
  of(r: RangeAt, which: "hidden" | "filtered"): readonly number[] {
    const { rows, filters: ranges } = this.#outOfView(r.sheet);
    const over = ranges.filter(([, , left, right]) => left <= r.right && right >= r.left);
    const filtered = (n: number): boolean => over.some(([first, last]) => n >= first && n <= last);
    return rows.filter((n) => n >= r.top && n <= r.bottom && (which === "hidden" || filtered(n)));
  }

  #outOfView(key: SheetKey): OutOfView {
    const known = this.#seen.get(key);
    if (known !== undefined) return known;
    const s = this.#sheets.get(key);
    const out = s === undefined ? { rows: [], filters: [] } : this.#read(s);
    this.#seen.set(key, out);
    return out;
  }

  #read(s: SheetModel): OutOfView {
    const rows = [...s.rows].filter(([, p]) => p.hidden).map(([n]) => n);
    const own: Rows[] =
      s.autoFilter !== null && filters(this.#doc, s.part)
        ? [[s.autoFilter.top + 1, s.autoFilter.bottom, s.autoFilter.left, s.autoFilter.right]]
        : [];
    const tables = s.tables
      .filter((t) => filters(this.#doc, t.part))
      .map((t): Rows => [t.range.top + 1, t.range.bottom - (t.totals ? 1 : 0), t.range.left, t.range.right]);
    return { rows: rows.sort((a, b) => a - b), filters: [...own, ...tables] };
  }
}
