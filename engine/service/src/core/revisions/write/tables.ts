// Table structure as tracked revisions: a row inserted or deleted is marked in its w:trPr, a cell inserted or deleted
// in its w:tcPr, and the text they bring or take is tracked as well, since a row's mark "shall not imply any revision
// state about the table cells in this row or their contents". A vertical merge records the cell's earlier merge in
// w:cellMerge. The row and cell edits of core/ops call these.
import type { RowHeight, TurnStamp } from "@agentic-office/types";
import type { Named } from "../../wml/index.ts";
import { child, children, partsOf } from "../../wml/index.ts";
import { attr } from "../../wml/names.ts";
import { elementRange, escapeAttribute, TOKEN, type XmlSplice } from "../../xml/index.ts";
import { withCopies, type FieldCopy } from "../../ops/field-copy.ts";
import { markSplice, type MarkedPieces } from "./blocks.ts";
import { withFormat } from "./format.ts";
import { deletedParagraph } from "./runs.ts";
import type { RevisionIds } from "./ids.ts";
import {
  cellGone,
  closeRevision,
  insertedControl,
  markRevision,
  openRevision,
  runContent,
  wAt,
} from "./xml.ts";

const CELL_MARKS = new Set(["w:cellIns", "w:cellDel", "w:cellMerge", "w:tcPrChange"]);
const ROW_MARKS = new Set(["w:ins", "w:del", "w:trPrChange"]);
/** The run properties a word's marks set (ops/marked.ts formatFor). */
export const MARK_ITEMS: ReadonlySet<string> = new Set(["w:b", "w:bCs", "w:i", "w:iCs", "w:u", "w:strike", "w:dstrike"]);

const source = (n: Named, el: number): string => {
  const r = elementRange(n.t, el);
  return n.t.source.slice(r.from, r.to);
};

/** A cell's properties with its revision marks left out, as markup. */
export function cellProps(n: Named, tc: number): string {
  const tcPr = children(n, tc).find((c) => n.name[c] === "w:tcPr");
  if (tcPr === undefined) return "";
  return children(n, tcPr)
    .filter((c) => !CELL_MARKS.has(n.name[c] ?? ""))
    .map((c) => source(n, c))
    .join("");
}

/** A run property element, by name, as markup. */
export interface RunItem {
  readonly name: string;
  readonly xml: string;
}

/** Run properties with bold on, in the schema's place for it: after the style and the fonts (CT_RPr). */
export function bolded(w: ReturnType<typeof wAt>, run: readonly RunItem[]): RunItem[] {
  const rest = run.filter((x) => x.name !== "w:b");
  const at = rest.findLastIndex((x) => x.name === "w:rStyle" || x.name === "w:rFonts") + 1;
  return [...rest.slice(0, at), { name: "w:b", xml: `<${w.el("b")}/>` }, ...rest.slice(at)];
}

/** What each new cell's paragraph of a new table takes: a style (null: the default), run properties, no indent. */
export interface CellLook {
  readonly style: string | null;
  /** Elements every run and the paragraph mark start from: the face and size of the document's table cells. */
  readonly run: readonly RunItem[];
  /** The style indents: the paragraph sets its indent to 0. */
  readonly flush: boolean;
  /** Kept with the next paragraph: a kept table's row but its last (NewBlock.kept). */
  readonly keepNext?: boolean;
  /** Its space before and after, in twentieths of a point (NewBlock.cellSpaceBefore, cellSpaceAfter). */
  readonly before?: number;
  readonly after?: number;
  /** Paragraph properties a new column's cell takes from its row (ops/table-cells.ts), as markup. */
  readonly para?: { readonly spacing: string; readonly jc: string };
  /** A new row's cell: the copied cell paragraph's properties whole, in place of the fields above (ops/table-cells.ts). */
  readonly pPr?: string;
  /** The copied paragraph mark's run properties, where they are not `run`'s. */
  readonly mark?: readonly RunItem[];
}

const PLAIN: CellLook = { style: null, run: [], flush: false };

/**
 * One new cell: the properties given, a mark, and one paragraph whose text and mark are tracked insertions. `pieces`:
 * the text as the pieces the agent marked, each a run with what its format sets; `copies`: fields its text names by
 * their tokens (ops/field-copy.ts).
 */
export function newCell(
  n: Named,
  at: number,
  props: string,
  mark: string,
  text: string,
  ids: RevisionIds,
  stamp: TurnStamp,
  pieces: MarkedPieces = [{ text, format: null }],
  look: CellLook = PLAIN,
  copies?: ReadonlyMap<string, FieldCopy>,
): string {
  const w = wAt(n.t, at);
  const pStyle =
    look.style === null
      ? ""
      : `<${w.el("pStyle")} ${w.el("val")}="${escapeAttribute(look.style)}"/>`;
  const ind = look.flush
    ? `<${w.el("ind")} ${w.el("left")}="0" ${w.el("right")}="0" ${w.el("firstLine")}="0"/>`
    : "";
  const keep = look.keepNext === true ? `<${w.el("keepNext")}/>` : "";
  // w:spacing's attributes in the schema's order (ECMA-376 17.3.1.33): before, then after.
  const sides = [
    ...(look.before === undefined ? [] : [`${w.el("before")}="${look.before}"`]),
    ...(look.after === undefined ? [] : [`${w.el("after")}="${look.after}"`]),
  ];
  const spacing =
    sides.length === 0 ? (look.para?.spacing ?? "") : `<${w.el("spacing")} ${sides.join(" ")}/>`;
  // Words the agent marked say their marks themselves: a new row's cell of them starts every run from its copied
  // paragraph mark's look, its marks off, so the bold or size of the copied first run reaches no other word.
  const marked = pieces.some((p) => p.format !== null) && look.mark !== undefined;
  const base = marked ? (look.mark ?? []).filter((x) => !MARK_ITEMS.has(x.name)) : look.run;
  const runs = pieces.map((p) => {
    const inner =
      p.format === null && base.length === 0 ? "" : withFormat(w, base, p.format ?? {});
    const rPr = inner === "" ? "" : `<${w.el("rPr")}>${inner}</${w.el("rPr")}>`;
    return withCopies(
      p.text,
      copies,
      (words) => `<${w.el("r")}>${rPr}${runContent(w, words)}</${w.el("r")}>`,
      insertedControl(w, ids, stamp),
    );
  });
  const run =
    text === ""
      ? ""
      : `${openRevision(w, "ins", ids, stamp)}${runs.join("")}${closeRevision(w, "ins")}`;
  const markRun = `${markRevision(w, "ins", ids, stamp)}${(look.mark ?? look.run).map((x) => x.xml).join("")}`;
  const jc = look.para?.jc ?? "";
  const own = look.pPr ?? `${pStyle}${keep}${spacing}${ind}${jc}`;
  const pPr = `<${w.el("pPr")}>${own}<${w.el("rPr")}>${markRun}</${w.el("rPr")}></${w.el("pPr")}>`;
  return `<${w.el("tc")}><${w.el("tcPr")}>${props}${mark}</${w.el("tcPr")}><${w.el("p")}>${pPr}${run}</${w.el("p")}></${w.el("tc")}>`;
}

/** How a new row differs from the row it copies: another row's shape, its header flag, its merges. */
export interface RowOptions {
  /** The w:tr whose properties and cells the new row copies. Default: the row it goes beside. */
  readonly like?: number;
  /** Whether the new row repeats as a header row. Default: as the copied row. */
  readonly header?: boolean;
  /** Each new cell's vertical merge, by cell. Default: as the copied cell. */
  readonly merges?: readonly ("restart" | "continue" | null)[];
  /** Each new cell's marked pieces, by cell. Default: its text unmarked. */
  readonly marked?: readonly (MarkedPieces | undefined)[];
  /** Each new cell's look, by cell (ops/table-cells.ts cellLooks). Default: plain. */
  readonly looks?: readonly CellLook[];
  /** Each new cell's fill, six hex digits or "none", by cell; null or absent: the copied cell's. */
  readonly fills?: readonly (string | null)[];
  /** The fields the cells' texts name by their tokens (ops/field-copy.ts). */
  readonly copies?: ReadonlyMap<string, FieldCopy>;
  /** Its height; null: none, as high as its words; absent: the copied row's. */
  readonly height?: RowHeight | null;
  /** Whether each cell goes with its column, which a pending change deletes. Default: none does. */
  readonly gone?: readonly boolean[];
  /** Its cells, each by the copied row's cell it is shaped like, from 0, with its properties; default: one for each. */
  readonly from?: readonly number[];
  readonly props?: readonly string[];
}

/**
 * A cell's properties with its vertical merge set to `merge` and, when given, its fill: vMerge goes after gridSpan
 * and hMerge, and w:shd after w:tcBorders (CT_TcPr).
 */
function withMerge(
  n: Named,
  tc: number,
  merge: "restart" | "continue" | null,
  fill: string | null = null,
): string {
  const w = wAt(n.t, tc);
  const tcPr = children(n, tc).find((c) => n.name[c] === "w:tcPr");
  const dropped = new Set(["w:vMerge", ...(fill === null ? [] : ["w:shd"])]);
  const kids =
    tcPr === undefined
      ? []
      : children(n, tcPr).filter(
          (c) => !CELL_MARKS.has(n.name[c] ?? "") && !dropped.has(n.name[c] ?? ""),
        );
  const early = new Set(["w:cnfStyle", "w:tcW", "w:gridSpan", "w:hMerge"]);
  const vMerge =
    merge === null
      ? ""
      : merge === "restart"
        ? `<${w.el("vMerge")} ${w.el("val")}="restart"/>`
        : `<${w.el("vMerge")}/>`;
  const later = kids.filter((c) => !early.has(n.name[c] ?? "")).map((c) => source(n, c));
  const bordered = kids.some((c) => n.name[c] === "w:tcBorders") ? 1 : 0;
  return [
    ...kids.filter((c) => early.has(n.name[c] ?? "")).map((c) => source(n, c)),
    vMerge,
    ...later.slice(0, bordered),
    shdMarkup(n, tc, fill),
    ...later.slice(bordered),
  ].join("");
}

/** A cell's w:shd for `fill`, a clear pattern over it, as Word writes a cell's shading; "" for none or null. */
export function shdMarkup(n: Named, el: number, fill: string | null | undefined): string {
  if (fill === null || fill === undefined || fill === "none") return "";
  const w = wAt(n.t, el);
  return `<${w.el("shd")} ${w.el("val")}="clear" ${w.el("color")}="auto" ${w.el("fill")}="${escapeAttribute(fill.toUpperCase())}"/>`;
}

/** A row's w:trHeight element (ECMA-376 17.4.81), its w:val in twentieths of a point and its w:hRule written. */
export function heightXml(w: { readonly el: (local: string) => string }, h: RowHeight): string {
  return `<${w.el("trHeight")} ${w.el("val")}="${Math.round(h.points * 20)}" ${w.el("hRule")}="${h.rule}"/>`;
}

/** The row properties a new row copies, its marks left out and its header flag and height as asked. */
export function rowProps(
  n: Named,
  tr: number,
  header?: boolean,
  height?: RowHeight | null,
): string {
  const trPr = children(n, tr).find((c) => n.name[c] === "w:trPr");
  const kept =
    trPr === undefined
      ? []
      : children(n, trPr).filter(
          (c) =>
            !ROW_MARKS.has(n.name[c] ?? "") &&
            (header === undefined || n.name[c] !== "w:tblHeader") &&
            (height === undefined || n.name[c] !== "w:trHeight"),
        );
  const w = wAt(n.t, tr);
  const high = height === undefined || height === null ? "" : heightXml(w, height);
  return `${kept.map((c) => source(n, c)).join("")}${high}${header === true ? `<${w.el("tblHeader")}/>` : ""}`;
}

/**
 * A new row beside row `tr`, its cells shaped like that row's (or `opts.like`'s) and holding `texts`, one per cell,
 * every part of it a tracked insertion. Returns null when the texts do not match the row's cells.
 */
export function rowInsertion(
  n: Named,
  tr: number,
  where: "before" | "after",
  texts: readonly string[],
  ids: RevisionIds,
  stamp: TurnStamp,
  opts: RowOptions = {},
): XmlSplice | null {
  const shape = opts.like ?? tr;
  const theirs = partsOf(n, shape, "w:tc");
  const cells = opts.from === undefined ? theirs : opts.from.flatMap((k) => theirs[k] ?? []);
  if (cells.length !== texts.length) return null;
  const w = wAt(n.t, tr);
  const kept = rowProps(n, shape, opts.header, opts.height);
  const mark = markRevision(w, "ins", ids, stamp);
  const body = cells
    .map((c, k) => {
      const merge = opts.merges?.[k];
      const fill = opts.fills?.[k] ?? null;
      const props =
        opts.props?.[k] ??
        (merge === undefined && fill === null
          ? cellProps(n, c)
          : withMerge(n, c, merge === undefined ? vMergeOf(n, c) : merge, fill));
      const look = opts.looks?.[k];
      const text = texts[k] ?? "";
      const gone = opts.gone?.[k] === true ? cellGone(w, ids, stamp) : "";
      return newCell(n, tr, props, gone, text, ids, stamp, opts.marked?.[k], look, opts.copies);
    })
    .join("");
  const row = `<${w.el("tr")}><${w.el("trPr")}>${kept}${mark}</${w.el("trPr")}>${body}</${w.el("tr")}>`;
  const at = where === "before" ? (n.t.start[tr] ?? 0) : elementRange(n.t, tr).to;
  return { from: at, to: at, text: row };
}

/** The splice that adds a mark to a properties element of `el`, creating it first in `el` when it is missing. */
function markIn(
  n: Named,
  el: number,
  props: string,
  mark: string,
  before: ReadonlySet<string>,
): XmlSplice {
  const w = wAt(n.t, el);
  const pr = children(n, el).find((c) => n.name[c] === props);
  if (pr === undefined) {
    const at = n.t.start[el + 1] ?? 0;
    return { from: at, to: at, text: `<${w.el(props.slice(2))}>${mark}</${w.el(props.slice(2))}>` };
  }
  if (n.t.kind[pr] === TOKEN.empty) {
    const r = elementRange(n.t, pr);
    return { ...r, text: `<${w.el(props.slice(2))}>${mark}</${w.el(props.slice(2))}>` };
  }
  const next = children(n, pr).find((c) => before.has(n.name[c] ?? ""));
  const at = next === undefined ? (n.t.start[n.t.pair[pr] ?? pr] ?? 0) : (n.t.start[next] ?? 0);
  return { from: at, to: at, text: mark };
}

/** The deletions of every run in the paragraphs under `el`, and of their marks. */
function contentDeleted(n: Named, el: number, ids: RevisionIds, stamp: TurnStamp): XmlSplice[] {
  const out: XmlSplice[] = [];
  for (let i = el + 1; i < (n.t.pair[el] ?? el); i++)
    // An empty <w:p/> has no runs, and its mark goes too, or a deleted cell would still show it.
    if (n.name[i] === "w:p" && (n.t.kind[i] === TOKEN.start || n.t.kind[i] === TOKEN.empty)) {
      out.push(...deletedParagraph(n, i, ids, stamp).splices);
      // A mark another author deleted stays theirs, as in Word.
      const rPr = child(n, child(n, i, "w:pPr"), "w:rPr");
      if (rPr < 0 || child(n, rPr, "w:del") < 0) out.push(markSplice(n, i, ["del"], ids, stamp));
    }
  return out;
}

/** Row `tr` deleted: its w:trPr marked and its text deleted. Splices in document order. */
export function rowDeletion(n: Named, tr: number, ids: RevisionIds, stamp: TurnStamp): XmlSplice[] {
  const w = wAt(n.t, tr);
  const mark = markIn(
    n,
    tr,
    "w:trPr",
    markRevision(w, "del", ids, stamp),
    new Set(["w:trPrChange"]),
  );
  return [mark, ...contentDeleted(n, tr, ids, stamp)];
}

/** The marks that a control's own tags are inserted or deleted (17.13.5.4 to 17.13.5.7), which hold nothing. */
const TAGS = /^w:customXml(?:Ins|Del)Range(?:Start|End)$/u;
/** Those that stand beside the control `sdt`, whose other ends are in it. */
export function tagsRound(n: Named, sdt: number): number[] {
  const content = children(n, sdt).find((c) => n.name[c] === "w:sdtContent");
  const own = (el: number): string => `${(n.name[el] ?? "").replace(/(?:Start|End)$/u, "")} ${attr(n, el, "w", "id") ?? ""}`;
  const inside = new Set(content === undefined ? [] : children(n, content).flatMap((c) => (TAGS.test(n.name[c] ?? "") ? [own(c)] : [])));
  return inside.size === 0 ? [] : children(n, n.t.parent[sdt] ?? -1).filter((c) => TAGS.test(n.name[c] ?? "") && inside.has(own(c)));
}

/**
 * The content control round cell or row `el` that ends with it on this side, or on `both` holds it alone, which goes
 * where it goes and beside which another stands; `el` itself where none does.
 */
export function withControl(n: Named, el: number, side: "before" | "after" | "both"): number {
  let at = el;
  for (let up = n.t.parent[at] ?? -1; n.name[up] === "w:sdtContent"; up = n.t.parent[at] ?? -1) {
    const inside = children(n, up).filter((c) => !TAGS.test(n.name[c] ?? ""));
    const [first, last] = [inside[0] === at, inside.at(-1) === at];
    if (side === "before" ? !first : side === "after" ? !last : !first || !last) return at;
    at = n.t.parent[up] ?? at;
  }
  return at;
}

/**
 * A new cell beside cell `tc`, shaped like it and holding `text`, marked inserted. `props`: the new cell's properties
 * as markup, in place of `tc`'s (a column's cell: one grid column, no merge).
 */
export function cellInsertion(
  n: Named,
  tc: number,
  where: "before" | "after",
  text: string,
  ids: RevisionIds,
  stamp: TurnStamp,
  props?: string,
  pieces?: MarkedPieces,
  look?: CellLook,
  copies?: ReadonlyMap<string, FieldCopy>,
): XmlSplice {
  const w = wAt(n.t, tc);
  const mark = `<${w.el("cellIns")}${w.revision(ids.next(), stamp)}/>`;
  const own = props ?? cellProps(n, tc);
  const cell = newCell(n, tc, own, mark, text, ids, stamp, pieces, look, copies);
  const beside = elementRange(n.t, withControl(n, tc, where));
  const at = where === "before" ? beside.from : beside.to;
  return { from: at, to: at, text: cell };
}

/** Cell `tc` deleted: its w:tcPr marked and its text deleted. */
export function cellDeletion(
  n: Named,
  tc: number,
  ids: RevisionIds,
  stamp: TurnStamp,
): XmlSplice[] {
  const w = wAt(n.t, tc);
  const mark = markIn(n, tc, "w:tcPr", cellGone(w, ids, stamp), new Set(["w:tcPrChange"]));
  return [mark, ...contentDeleted(n, tc, ids, stamp)];
}

const MERGE_VALUE = { restart: "rest", continue: "cont" } as const;

/** Cell `tc`'s vertical merge, as its w:vMerge says it; a w:vMerge with no value continues. */
function vMergeOf(n: Named, tc: number): "restart" | "continue" | null {
  const tcPr = children(n, tc).find((c) => n.name[c] === "w:tcPr");
  const vm =
    tcPr === undefined ? undefined : children(n, tcPr).find((c) => n.name[c] === "w:vMerge");
  if (vm === undefined) return null;
  return (attr(n, vm, "w", "val") ?? "continue") === "restart" ? "restart" : "continue";
}

/**
 * Cell `tc`'s vertical merge set to `merge` (null: none), recording the earlier merge in w:cellMerge, so rejecting it
 * gives the cell its earlier merge back.
 */
export function cellMerge(
  n: Named,
  tc: number,
  merge: "restart" | "continue" | null,
  ids: RevisionIds,
  stamp: TurnStamp,
): XmlSplice {
  const w = wAt(n.t, tc);
  const tcPr = children(n, tc).find((c) => n.name[c] === "w:tcPr");
  const was = vMergeOf(n, tc);
  const a = (name: string, v: "restart" | "continue" | null): string =>
    v === null ? "" : ` ${w.el(name)}="${MERGE_VALUE[v]}"`;
  const record = `<${w.el("cellMerge")}${w.revision(ids.next(), stamp)}${a("vMerge", merge)}${a("vMergeOrig", was)}/>`;
  const vMerge =
    merge === null
      ? ""
      : merge === "restart"
        ? `<${w.el("vMerge")} ${w.el("val")}="restart"/>`
        : `<${w.el("vMerge")}/>`;
  const kids =
    tcPr === undefined
      ? []
      : children(n, tcPr).filter((c) => !["w:vMerge", "w:cellMerge"].includes(n.name[c] ?? ""));
  const early = new Set(["w:cnfStyle", "w:tcW", "w:gridSpan", "w:hMerge"]);
  const of = (pick: (name: string) => boolean): string[] =>
    kids.filter((c) => pick(n.name[c] ?? "")).map((c) => source(n, c));
  const inner = [
    ...of((x) => early.has(x)),
    vMerge,
    ...of((x) => !early.has(x) && x !== "w:tcPrChange"),
    record,
    ...of((x) => x === "w:tcPrChange"),
  ].join("");
  const props = `<${w.el("tcPr")}>${inner}</${w.el("tcPr")}>`;
  if (tcPr === undefined) {
    const at = n.t.start[tc + 1] ?? 0;
    return { from: at, to: at, text: props };
  }
  return { ...elementRange(n.t, tcPr), text: props };
}
