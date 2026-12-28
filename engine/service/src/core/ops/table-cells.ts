// What a new column's cell takes from its row: the style, spacing, alignment and keep with next of the row's cells'
// paragraphs and the font, bold, italics, colour, size and language of their first text runs, each only where every other cell
// of the row agrees, so a new header cell beside bold ones is bold too, and a table kept on one page stays so; a body
// row whose cells are aligned left and right gives none. Never numbering or breaks. And the keep with next a new
// paragraph in a cell takes from its row.
import { NOT_COPIED_LOOK, type CellLook, type RunItem } from "../revisions/write/index.ts";
import { wAt } from "../revisions/write/xml.ts";
import { styledProps, type StyleSheet } from "../styles/index.ts";
import { child, children, wVal, type Named, type WPara } from "../wml/index.ts";
import { toggleOn } from "../wml/names.ts";
import { elementRange, TOKEN } from "../xml/index.ts";
import type { GridRow, GridSlot } from "./table-grid.ts";
import type { PlannedRow } from "./table-rows.ts";
import { firstRun } from "./usual.ts";

/** In CT_RPr's order. */
const RUN = ["w:rFonts", "w:b", "w:bCs", "w:i", "w:iCs", "w:color", "w:sz", "w:szCs", "w:lang"];

const source = (n: Named, el: number): string => {
  const r = elementRange(n.t, el);
  return n.t.source.slice(r.from, r.to);
};

/** Each named child of `el` as markup, "" where it has none. */
const childrenOf = (n: Named, el: number, names: readonly string[]): string[] =>
  names.map((name) => {
    const c = el < 0 ? -1 : child(n, el, name);
    return c < 0 ? "" : source(n, c);
  });

/** The one value every entry holds, else "". */
const agreed = (values: readonly string[]): string =>
  values.length > 0 && values.every((v) => v === values[0]) ? (values[0] ?? "") : "";

/** A new cell's typeface, size and language are those most of its row's words have: words the save has just typed in one may have none yet. */
const SHARED = new Set(["w:rFonts", "w:sz", "w:szCs", "w:lang"]);
const mostOf = (values: readonly string[]): string =>
  values.find((v) => values.filter((x) => x === v).length * 2 > values.length) ?? "";

const NOT_PARA = new Set(["w:rPr", "w:sectPr", "w:pPrChange"]);
const NOT_RUN = new Set(["w:ins", "w:del", "w:moveFrom", "w:moveTo", "w:rPrChange"]);

/** A row's marks, which a new row's text takes whole. */
const ROW_MARKS = new Set(["w:b", "w:bCs", "w:i", "w:iCs", "w:u", "w:strike", "w:dstrike"]);

/** A properties element's children as run items, its revision records and the look new text never copies left out. */
const itemsOf = (n: Named, rPr: number, taken: (el: number) => boolean): RunItem[] =>
  rPr < 0
    ? []
    : children(n, rPr)
        .filter((c) => {
          const name = n.name[c] ?? "";
          const copied = !NOT_RUN.has(name) && (ROW_MARKS.has(name) || !NOT_COPIED_LOOK.has(name));
          return copied && taken(c);
        })
        .map((c) => ({ name: n.name[c] ?? "", xml: source(n, c) }));

/** What sets a header row's words apart, which a body row made from one leaves out (NewBlock.body). */
const HEAD_RUN = new Set(["w:b", "w:bCs", "w:color"]);
/** Whether a paragraph or character style gives its words a header's look: bold, or a colour of its own. */
function headStyle(sheet: StyleSheet, p: string | null, r: string | null): boolean {
  const { defaultParagraph } = sheet;
  const own = styledProps(sheet, p ?? defaultParagraph, r);
  const plain = styledProps(sheet, defaultParagraph, null);
  return (own.b === true && plain.b !== true) || own.color !== plain.color;
}

/**
 * What each cell of a new row takes from the cell of row `tr` in its place: the first paragraph's properties whole,
 * its mark's run properties, and its first text run's look for the text, bold and italics included, as Word's
 * Insert Row copies a row's look. `keep`: each paragraph keeps with the next too, after its style (CT_PPrBase's order).
 * `body`: the document's styles, for a body row made from a header row: its bold, colour and shading left out, by its
 * own properties or by a style that gives them.
 */
export function cellLooks(
  n: Named,
  tr: number,
  keep = false,
  body: StyleSheet | null = null,
): CellLook[] {
  const taken = (el: number): boolean => {
    if (body === null) return true;
    const [name, val] = [n.name[el] ?? "", wVal(n, el) ?? null];
    if (name === "w:pStyle") return !headStyle(body, val, null);
    if (name === "w:rStyle") return !headStyle(body, null, val);
    return !HEAD_RUN.has(name) && name !== "w:shd";
  };
  const keepNext = `<${wAt(n.t, tr).el("keepNext")}/>`;
  return children(n, tr)
    .filter((c) => n.name[c] === "w:tc")
    .map((tc) => {
      const p = children(n, tc).find((c) => n.name[c] === "w:p");
      const pPr = p === undefined ? -1 : child(n, p, "w:pPr");
      const kept =
        pPr < 0
          ? []
          : children(n, pPr).filter((c) => !NOT_PARA.has(n.name[c] ?? "") && taken(c));
      const mark = itemsOf(n, pPr < 0 ? -1 : child(n, pPr, "w:rPr"), taken);
      const run = p === undefined ? -1 : firstRun(n, p);
      // A link's run carries the link's character style, which new words that are no link do not take.
      const linked = run >= 0 && n.name[n.t.parent[run] ?? -1] === "w:hyperlink";
      const words = itemsOf(n, run < 0 ? -1 : child(n, run, "w:rPr"), taken);
      const own = kept.map((c) => source(n, c));
      if (keep && !kept.some((c) => n.name[c] === "w:keepNext"))
        own.splice(n.name[kept[0] ?? -1] === "w:pStyle" ? 1 : 0, 0, keepNext);
      return {
        style: null,
        run: run < 0 ? mark : words.filter((i) => !(linked && i.name === "w:rStyle")),
        mark,
        flush: false,
        pPr: own.join(""),
      };
    });
}

/**
 * A new row's cells' looks `own`, each cell whose words take another cell's look with that of row `cellsLike` names in
 * its place, or of the copied row less its bold and colour for "plain"; its paragraph stays as the copied row has it.
 */
export function wordsLike(
  n: Named,
  own: readonly CellLook[],
  row: Pick<PlannedRow, "like" | "cellsLike" | "made">,
  sheet: StyleSheet,
): readonly CellLook[] {
  const { cellsLike } = row;
  if (cellsLike === undefined) return own;
  const looks = new Map<GridRow | "plain", CellLook[]>();
  const of = (like: GridRow | "plain"): CellLook[] => {
    const had = looks.get(like);
    if (had !== undefined) return had;
    const made = like === "plain" ? cellLooks(n, row.like.w.at, false, sheet) : cellLooks(n, like.w.at);
    looks.set(like, made);
    return made;
  };
  return own.map((look, k) => {
    const like = cellsLike[k] ?? null;
    const { run, mark } = (like === null ? undefined : of(like)[row.made?.[k]?.like ?? k]) ?? look;
    return { ...look, run, ...(mark === undefined ? {} : { mark }) };
  });
}

/** The words' look a new cell beside `cell` of `row` takes: that of the cell in its place of `like`, or a plain one. */
export function wordsIn(
  n: Named,
  row: GridRow,
  cell: GridSlot,
  like: GridRow | "plain",
  sheet: StyleSheet,
): Pick<CellLook, "run" | "mark"> {
  const from = like === "plain" ? row : like;
  const k = from.cells.findIndex((s) => s.column === cell.column);
  const { run, mark } = cellLooks(n, from.w.at, false, like === "plain" ? sheet : null)[k] ?? { run: [] };
  return { run, ...(mark === undefined ? {} : { mark }) };
}

/** Paragraph `p`'s own w:keepNext where it keeps it with the next, else -1. */
function keepOf(n: Named, p: number): number {
  const pPr = child(n, p, "w:pPr");
  const keep = pPr < 0 ? -1 : child(n, pPr, "w:keepNext");
  return keep >= 0 && toggleOn(n, keep) ? keep : -1;
}

/**
 * The w:keepNext a new paragraph beside paragraph `p` takes, as markup: that of `p` in a row whose every paragraph
 * keeps with the next, since one that does not lets the page break under the row; "" elsewhere.
 */
export function rowKeep(n: Named, p: number): string {
  let tr = n.t.parent[p] ?? -1;
  while (tr >= 0 && n.name[tr] !== "w:tr") tr = n.t.parent[tr] ?? -1;
  if (tr < 0) return "";
  for (let el = tr; el < (n.t.pair[tr] ?? tr); el++)
    if (n.name[el] === "w:p" && n.t.kind[el] !== TOKEN.end && keepOf(n, el) < 0) return "";
  return source(n, keepOf(n, p));
}

export function rowCellLook(n: Named, cells: readonly GridSlot[]): CellLook {
  const paras = cells.flatMap((s) => {
    const p = s.w.blocks.find((b): b is WPara => b.k === "p");
    return p === undefined ? [] : [p];
  });
  const pPrs = paras.map((p) => childrenOf(n, child(n, p.at, "w:pPr"), ["w:spacing", "w:jc"]));
  const runs = paras.flatMap((p) => {
    const r = firstRun(n, p.at);
    return r < 0 ? [] : [childrenOf(n, child(n, r, "w:rPr"), RUN)];
  });
  const style = agreed(paras.map((p) => p.styleId ?? ""));
  return {
    style: style === "" ? null : style,
    run: RUN.flatMap((name, k) => {
      const xml = (SHARED.has(name) ? mostOf : agreed)(runs.map((r) => r[k] ?? ""));
      return xml === "" ? [] : [{ name, xml }];
    }),
    flush: false,
    keepNext: paras.length > 0 && paras.every((p) => keepOf(n, p.at) >= 0),
    para: {
      spacing: agreed(pPrs.map((p) => p[0] ?? "")),
      jc: agreed(pPrs.map((p) => p[1] ?? "")),
    },
  };
}
