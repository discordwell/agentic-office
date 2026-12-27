// A filter whose rows no longer fit it. A file holds what a filter is set to show and, apart from that, which rows are
// hidden, and Excel looks at the first only when somebody applies the filter again. So a script that sorts a filtered list
// leaves the hidden rows on their numbers, with other records in them, and one that writes a filter with openpyxl hides
// nothing. Read where a filter is set to words of its columns alone.
import type { Finding } from "@agentic-office/service/ao/check";
import { isTotal, sheetsNow } from "@agentic-office/service/ao/check";
import { shownText } from "@agentic-office/service/core/regions";
import { partXml } from "@agentic-office/service/core/opc";
import type { CellModel, SheetModel, WorkbookModel } from "@agentic-office/service/core/sml";
import { attribute, childElements, localName, tagName, type XmlTokens } from "@agentic-office/service/core/xml";
import type { Area, PartName } from "@agentic-office/types";
import { listed, rowsListed } from "./book-places.ts";
import type { BookLook } from "./parts.ts";

type Read = BookLook["now"];
/** Words of a filter named one by one. */
const NAMED = 3;

interface Column {
  readonly col: number;
  readonly head: string;
  readonly words: readonly string[];
  readonly blank: boolean;
}
interface Filter {
  /** What it is set to, by its columns' headings and by their places: a column may be named anew, or be moved. */
  readonly signs: readonly [byHead: string, byPlace: string];
  readonly set: readonly Column[];
  /** Rows that it is set to show and that are hidden, and the other way round. */
  readonly hidden: readonly number[];
  readonly shown: readonly number[];
  /** Whether it hides any row at all. */
  readonly hides: boolean;
}

const named = (t: XmlTokens, at: number, name: string): number[] => childElements(t, at).filter((k) => localName(tagName(t, k)) === name);

/** What the filter of a part is set to, by column; null where it holds none, or one that asks for more than words. */
function setIn({ doc }: Read, part: PartName | null, left: number, headOf: (col: number) => string): Column[] | null {
  const read = part === null ? undefined : partXml(doc, part);
  if (read?.ok !== true) return null;
  const t = read.xml.tokens;
  const columns = named(t, t.root, "autoFilter").flatMap((f) => named(t, f, "filterColumn")).filter((c) => childElements(t, c).length > 0);
  const out = columns.flatMap((c): Column[] => {
    const [own, ...more] = childElements(t, c);
    const col = left + Number(attribute(t, c, "colId") ?? Number.NaN);
    if (own === undefined || more.length > 0 || localName(tagName(t, own)) !== "filters" || !Number.isInteger(col)) return [];
    const held = childElements(t, own);
    if (held.some((k) => localName(tagName(t, k)) !== "filter")) return [];
    return [{ col, head: headOf(col), words: held.map((k) => (attribute(t, k, "val") ?? "").trim()), blank: /^(?:1|true)$/u.test(attribute(t, own, "blank") ?? "") }];
  });
  return out.length === 0 || out.length < columns.length ? null : out;
}

const same = (a: string, b: string): boolean => a.toLowerCase() === b.toLowerCase();
/** Whether a cell is one of what the column is set to show; null where its value is not known. */
function fits(model: WorkbookModel, c: CellModel | undefined, { words, blank }: Column): boolean | null {
  if (c?.formula != null && c.cached === null) return null;
  const { shown, rendered } = c === undefined ? { shown: "", rendered: true } : shownText(c, model);
  if (!rendered) return null;
  const raw = c?.input.kind === "number" ? `${c.input.n}` : shown;
  return shown.trim() === "" ? blank : words.some((w) => same(w, shown.trim()) || same(w, raw));
}

function filterOf(read: Read, sheet: SheetModel, part: PartName | null, { top, bottom, left }: Area): Filter[] {
  const { model } = read;
  const set = setIn(read, part, left, (col) => {
    const c = sheet.cells.get(top, col);
    return c === undefined ? "" : shownText(c, model).shown.trim();
  });
  if (set === null) return [];
  const [hidden, shown]: [number[], number[]] = [[], []];
  let hides = false;
  for (let row = top + 1; row <= bottom; row++) {
    const all = set.map((c) => fits(model, sheet.cells.get(row, c.col), c));
    if (all.includes(null)) return [];
    const isHidden = sheet.rows.get(row)?.hidden === true;
    hides ||= isHidden;
    // A total within a filter's range is no record that it is to hide.
    if (all.every((x) => x === true) === isHidden && (isHidden || !isTotal(sheet, row))) (isHidden ? hidden : shown).push(row);
  }
  const signBy = (at: (c: Column) => string | number): string => set.map((c) => [at(c), ...c.words, c.blank].join("|").toLowerCase()).join("||");
  return [{ signs: [signBy((c) => c.head), signBy((c) => c.col)], set, hidden, shown, hides }];
}
const filtersOf = (read: Read, sheet: SheetModel): Filter[] => [
  ...(sheet.autoFilter === null ? [] : filterOf(read, sheet, sheet.part, sheet.autoFilter)),
  ...sheet.tables.flatMap((t) => filterOf(read, sheet, t.part, { ...t.range, bottom: t.range.bottom - (t.totals ? 1 : 0) })),
];

const setTo = (set: readonly Column[]): string =>
  listed(
    set.map(({ head, words, blank }) => {
      const all = [...words.map((w) => `"${w}"`), ...(blank ? ["blank"] : [])];
      return `${head === "" ? "" : `${head} `}${all.length > NAMED ? `${all.slice(0, NAMED).join(", ")} and ${all.length - NAMED} more` : listed(all)}`;
    }),
  );

export function filterBehind({ was, now }: BookLook): Finding[] {
  const from = new Map(was === null ? [] : [...sheetsNow(was.model, now.model)].map(([a, b]) => [b, a] as const));
  return now.model.sheets.flatMap((sheet) => {
    const old = from.get(sheet);
    const had = was === null || old === undefined ? [] : filtersOf(was, old);
    return filtersOf(now, sheet).flatMap((f): Finding[] => {
      const before = had.find((o) => o.signs.some((s, k) => s === f.signs[k]));
      const isLeft = before !== undefined && before.hidden.length === 0 && f.hidden.length > 0;
      const isBare = before === undefined && f.shown.length > 0 && (!f.hides || was !== null);
      if (!isLeft && !isBare) return [];
      const at = `sheet "${sheet.name}", ${rowsListed(isLeft ? f.hidden : f.shown)}`;
      const one = (isLeft ? f.hidden : f.shown).length === 1;
      const [holds, is, does] = one ? ["it holds", "is", "it does"] : ["they hold", "are", "they do"];
      const others = f.shown.length === 0 ? "" : `, and ${rowsListed(f.shown)}, which ${f.shown.length === 1 ? "does" : "do"} not, ${f.shown.length === 1 ? "is" : "are"} shown`;
      return [
        isLeft
          ? {
              key: `filter behind ${sheet.name}`,
              at,
              seen: `${holds} what the filter is set to show, ${setTo(f.set)}, and ${is} hidden${others}: the hidden rows stayed on their numbers, and Excel looks at the filter again only when somebody applies it`,
              fix: "Show the rows that fit the filter and hide the others (openpyxl: sheet.row_dimensions[row].hidden)",
              rank: 1,
            }
          : {
              key: `filter bare ${sheet.name}`,
              at,
              seen: `the filter is set to show ${setTo(f.set)}, which ${does} not hold, and ${is} shown all the same: Excel hides rows only when somebody applies the filter`,
              fix: `Hide ${one ? "it" : "them"} (openpyxl: sheet.row_dimensions[row].hidden = True), or leave the filter's buttons without what it is set to`,
              rank: 1,
            },
      ];
    });
  });
}
