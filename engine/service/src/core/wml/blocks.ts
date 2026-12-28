// Block-level content (ECMA-376 17.2 to 17.4): paragraphs with their properties, tables with rows and cells,
// block-level content controls, and the custom XML that wraps blocks without being one.
import { atOnce, type Steps } from "@agentic-office/contracts/turns";
import type { RowHeight } from "@agentic-office/types";
import { controlProps } from "./controls.ts";
import { heldLine, holdsLine } from "./held.ts";
import {
  CELL_REVISIONS,
  markProblems,
  readMark,
  readRevision,
  ROW_REVISIONS,
  RUN_REVISIONS,
} from "../revisions/read/shape.ts";
import {
  NO_PROPS,
  readNumPr,
  readRunProps,
  type CellStyle,
  type RunProps,
} from "../styles/index.ts";
import { readParaProps, type ParaProps as OwnPara } from "../styles/para.ts";
import { cellConditions, cnfFlags, tableLook, type ConditionFlags } from "../styles/table.ts";
import type { FieldReader } from "./fields.ts";
import { InlineReader, type ReadContext } from "./inline.ts";
import { moved, type Known } from "./known.ts";
import type {
  Counted,
  Revision,
  ShapeProblem,
  WBlock,
  WCell,
  WPara,
  WSdtBlock,
  WRow,
  WTable,
} from "./model.ts";
import { attr, child, children, intAttr, toggleOn, wVal, type Named } from "./names.ts";

export interface BlockReader {
  readonly n: Named;
  readonly ctx: ReadContext;
  /** Counted outside every block. */
  readonly counted: Counted;
  /** The w:id of the note being read, for its own reference mark. */
  note: string | null;
  /** The problems of the row and cell revisions around what is being read, on every paragraph inside them. */
  inherited: readonly ShapeProblem[];
  /** The table style and conditional formats of the cell being read, or null outside every table. */
  cell: CellStyle | null;
  /** The blocks read whole, by their tokens: those of an earlier draft that stand here as they were, and those read. */
  readonly known: Map<number, Known>;
}

const sameCell = (a: CellStyle | null, b: CellStyle | null): boolean =>
  a === b ||
  (a !== null && b !== null && a.style === b.style && a.conditions.length === b.conditions.length && a.conditions.every((c, k) => c === b.conditions[k]));

const countedSince = (now: Counted, was: Counted): Counted => {
  const out: Counted = {};
  for (const key of Object.keys(now) as (keyof Counted)[]) if (now[key] !== was[key]) out[key] = (now[key] ?? 0) - (was[key] ?? 0);
  return out;
};

/** Whether what is read now is read alike wherever it stands: no field is open, and no change is on what it is in. */
const isAlone = (r: BlockReader): boolean => !r.ctx.fields.active && r.inherited.length === 0;

/** The blocks known at `c`, where they are read as they were. */
function knownAt(r: BlockReader, c: number): Known | null {
  const had = isAlone(r) ? r.known.get(c) : undefined;
  if (had === undefined || had.note !== r.note || !sameCell(had.cell, r.cell)) return null;
  const now = had.by === 0 ? had : { ...had, blocks: had.blocks.map((b) => moved(b, had.by)), last: had.last + had.by, by: 0 };
  if (now !== had) r.known.set(c, now);
  for (const key of Object.keys(had.counted) as (keyof Counted)[]) r.counted[key] = (r.counted[key] ?? 0) + (had.counted[key] ?? 0);
  return now;
}

/** What had been counted before the blocks at `c` were read. */
interface Since {
  readonly at: number;
  readonly loose: number;
  readonly led: number;
  readonly counted: Counted;
}
const sinceNow = (r: BlockReader, at: number): Since => ({ at, loose: r.ctx.fields.loose, led: r.ctx.led, counted: { ...r.counted } });

/** Keeps the blocks read from the element at `since` to the one at `last`, which began and ended with no field open. */
function keep(r: BlockReader, since: Since, last: number, blocks: readonly WBlock[]): void {
  if (r.ctx.fields.loose !== since.loose) return;
  r.known.set(since.at, { blocks, last, by: 0, cell: r.cell, note: r.note, counted: countedSince(r.counted, since.counted), led: r.ctx.led > since.led });
}

/** Reads what a row or cell holds with its own revision's problems inherited by each paragraph in it. */
function underMark<T>(r: BlockReader, mark: Revision | null, read: () => T): T {
  if (mark === null) return read();
  const outer = r.inherited;
  r.inherited = [...outer, ...markProblems(mark)];
  const out = read();
  r.inherited = outer;
  return out;
}

function bump(counted: Counted, key: keyof Counted): void {
  counted[key] = (counted[key] ?? 0) + 1;
}

interface ParaProps {
  readonly styleId: string | null;
  readonly numPr: WPara["numPr"];
  readonly outlineLvl: number | null;
  readonly sect: number;
  readonly mark: Revision | null;
  readonly markFormat: Revision | null;
  readonly markProps: RunProps;
  readonly para: OwnPara;
  readonly shapes: readonly ShapeProblem[];
}

function paraProps(n: Named, pPr: number): ParaProps {
  if (pPr < 0)
    return {
      styleId: null,
      numPr: null,
      outlineLvl: null,
      sect: -1,
      mark: null,
      markFormat: null,
      markProps: NO_PROPS,
      para: {},
      shapes: [],
    };
  const style = child(n, pPr, "w:pStyle");
  const outline = child(n, pPr, "w:outlineLvl");
  const rPr = readRunProps(n, child(n, pPr, "w:rPr"));
  const shapes: ShapeProblem[] = [];
  let mark: Revision | null = null;
  if (rPr.markRevision >= 0) {
    const kind = RUN_REVISIONS.get(n.name[rPr.markRevision] ?? "") ?? "ins";
    mark = readRevision(n, rPr.markRevision, kind);
    shapes.push(...markProblems(mark));
  }
  const change = child(n, pPr, "w:pPrChange");
  const markFormat = change < 0 ? null : readRevision(n, change, "format");
  if (markFormat !== null) shapes.push(...markProblems(markFormat));
  return {
    styleId: style < 0 ? null : (wVal(n, style) ?? null),
    numPr: readNumPr(n, child(n, pPr, "w:numPr")),
    outlineLvl: outline < 0 ? null : intAttr(n, outline, "w", "val"),
    sect: child(n, pPr, "w:sectPr"),
    mark,
    markFormat,
    markProps: rPr.props,
    para: readParaProps(n, pPr),
    shapes,
  };
}

export function readParagraph(r: BlockReader, p: number): WPara {
  const props = paraProps(r.n, child(r.n, p, "w:pPr"));
  const pStyle = props.styleId ?? r.ctx.sheet.defaultParagraph;
  const inline = new InlineReader(r.ctx, pStyle, r.note, r.cell);
  inline.content(p);
  inline.finish();
  return {
    k: "p",
    at: p,
    styleId: props.styleId,
    numPr: props.numPr,
    outlineLvl: props.outlineLvl,
    sect: props.sect,
    mark: props.mark,
    markFormat: props.markFormat,
    markProps: props.markProps,
    para: props.para,
    pieces: inline.pieces,
    ...(r.cell === null ? {} : { cell: r.cell }),
    counted: inline.counted,
    shapes: [...r.inherited, ...props.shapes, ...inline.shapes],
  };
}

/** The elements named `name` among `parent`'s children, through custom XML and content controls around them. */
export function collect(n: Named, parent: number, name: string, out: number[] = []): number[] {
  for (const c of children(n, parent)) {
    const at = n.name[c];
    if (at === name) out.push(c);
    else if (at === "w:customXml" || at === "w:sdt") {
      const body = at === "w:sdt" ? child(n, c, "w:sdtContent") : c;
      if (body >= 0) collect(n, body, name, out);
    }
  }
  return out;
}

interface TableLook {
  readonly style: string | null;
  readonly look: ConditionFlags;
}

function readCell(r: BlockReader, tc: number, cell: CellStyle): WCell {
  const n = r.n;
  const pr = child(n, tc, "w:tcPr");
  const span = pr < 0 ? -1 : child(n, pr, "w:gridSpan");
  const vm = pr < 0 ? -1 : child(n, pr, "w:vMerge");
  const vmVal = vm < 0 ? null : (wVal(n, vm) ?? "continue");
  const mark = readMark(n, pr, CELL_REVISIONS);
  const outer = r.cell;
  r.cell = cell;
  const held = heldCell(
    n,
    tc,
    underMark(r, mark, () => readBlocks(r, tc)),
  );
  r.cell = outer;
  return {
    at: tc,
    span: span < 0 ? 1 : Math.max(1, intAttr(n, span, "w", "val") ?? 1),
    vmerge: vmVal === null ? null : vmVal === "restart" ? "restart" : "continue",
    mark,
    ...held,
  };
}

/**
 * A row's w:trHeight (ECMA-376 17.4.81), its w:val in twentieths of a point; with no w:hRule it is at least so high,
 * as Word reads it (MS-OI29500 2.1.180), and null for none, for "auto" and for 0, which are as high as its words.
 */
function rowHeight(n: Named, trPr: number): RowHeight | null {
  const h = trPr < 0 ? -1 : child(n, trPr, "w:trHeight");
  const rule = h < 0 ? undefined : (attr(n, h, "w", "hRule") ?? "atLeast");
  const twips = h < 0 ? null : intAttr(n, h, "w", "val");
  if ((rule !== "exact" && rule !== "atLeast") || twips === null || twips <= 0) return null;
  return { points: twips / 20, rule };
}

function readRow(r: BlockReader, tr: number, table: TableLook, row: number, rows: number): WRow {
  const n = r.n;
  const pr = child(n, tr, "w:trPr");
  const flag = pr < 0 ? -1 : child(n, pr, "w:tblHeader");
  const header = flag >= 0 && toggleOn(n, flag);
  const cant = pr < 0 ? -1 : child(n, pr, "w:cantSplit");
  const whole = cant >= 0 && toggleOn(n, cant);
  const rowCnf = cnfFlags(n, pr);
  const tcs = collect(n, tr, "w:tc");
  const mark = readMark(n, pr, ROW_REVISIONS);
  const cells = underMark(r, mark, () =>
    tcs.map((tc, col) => {
      const at = { row, rows, col, cols: tcs.length };
      const cellCnf = cnfFlags(n, child(n, tc, "w:tcPr"));
      const conditions = cellConditions(table.look, at, rowCnf, cellCnf);
      return readCell(r, tc, { style: table.style, conditions });
    }),
  );
  return { at: tr, header, whole, height: rowHeight(n, pr), mark, cells };
}

function* readTable(r: BlockReader, tbl: number): Steps<WTable> {
  const n = r.n;
  const pr = child(n, tbl, "w:tblPr");
  const style = pr < 0 ? -1 : child(n, pr, "w:tblStyle");
  const styleId = style < 0 ? null : (wVal(n, style) ?? null);
  const table: TableLook = {
    style: styleId ?? r.ctx.sheet.defaultTable,
    look: tableLook(n, pr),
  };
  const trs = collect(n, tbl, "w:tr");
  const rows: WRow[] = [];
  for (const [k, tr] of trs.entries()) {
    rows.push(readRow(r, tr, table, k, trs.length));
    yield;
  }
  return { k: "tbl", at: tbl, styleId, rows };
}

/** What a control holds, but the marks that its own tags are inserted or deleted (17.13.5.4 to 17.13.5.7). */
const insideOf = (n: Named, content: number): readonly number[] => children(n, content).filter((c) => !/^w:customXml(?:Ins|Del)Range/u.test(n.name[c] ?? ""));

/**
 * The blocks of a cell; those of one a control stands round, as Word puts a field in an empty cell, by held.ts, and the
 * control beside them where they do not read as holding it.
 */
function heldCell(n: Named, tc: number, blocks: readonly WBlock[]): Pick<WCell, "blocks" | "control"> {
  const content = n.t.parent[tc] ?? -1;
  const sdt = n.name[content] === "w:sdtContent" ? (n.t.parent[content] ?? -1) : -1;
  const [only, more] = blocks;
  if (sdt < 0 || insideOf(n, content).length !== 1) return { blocks };
  const props = controlProps(n, sdt);
  if (only?.k === "p" && more === undefined && holdsLine(props)) return { blocks: [heldLine(only, sdt, props)] };
  return { blocks, control: { at: sdt, props } };
}

/** A block-level content control; one round one paragraph may read as that paragraph holding it (held.ts). */
function* readSdtBlock(r: BlockReader, sdt: number): Steps<WBlock> {
  const props = controlProps(r.n, sdt);
  const inner = props.content < 0 ? [] : insideOf(r.n, props.content);
  const only = inner.length === 1 && r.n.name[inner[0] ?? -1] === "w:p" ? (inner[0] ?? -1) : -1;
  const block = (blocks: readonly WBlock[]): WSdtBlock => ({
    k: "sdt",
    at: sdt,
    tag: props.tag ?? "",
    props,
    blocks,
  });
  if (only >= 0 && holdsLine(props)) {
    const p = readParagraph(r, only);
    return { ...heldLine(p, sdt, props), held: block([p]) };
  }
  return block(props.content < 0 ? [] : yield* blocksSteps(r, props.content));
}

/** The blocks inside a container: a body, a cell, a note, a comment, a header or a text box. */
export const readBlocks = (r: BlockReader, container: number): WBlock[] => atOnce(blocksSteps(r, container));

/** As readBlocks, in steps. */
export function* blocksSteps(r: BlockReader, container: number): Steps<WBlock[]> {
  const n = r.n;
  const out: WBlock[] = [];
  /** The blocks being read, from the one a field was opened in to the one it closes in, as a table of contents'. */
  let open: { readonly since: Since; readonly from: number } | null = null;
  let last = -1;
  for (const c of children(n, container)) {
    if (c <= last) continue;
    yield;
    const known = knownAt(r, c);
    if (known !== null) {
      out.push(...known.blocks);
      last = known.last;
      continue;
    }
    if (isAlone(r)) open = { since: sinceNow(r, c), from: out.length };
    const name = n.name[c];
    if (name === "w:p") out.push(readParagraph(r, c));
    else if (name === "w:tbl") out.push(yield* readTable(r, c));
    else if (name === "w:sdt") out.push(yield* readSdtBlock(r, c));
    else if (name === "w:customXml") {
      bump(r.counted, "custom_xml");
      out.push(...(yield* blocksSteps(r, c)));
    } else if (name === "mc:AlternateContent") {
      const choice = child(n, c, "mc:Choice");
      if (choice >= 0) out.push(...(yield* blocksSteps(r, choice)));
    } else if (name === "w:bookmarkStart" && !(attr(n, c, "w", "name") ?? "").startsWith("_"))
      bump(r.counted, "bookmark");
    if (open !== null && isAlone(r) && out.length > open.from) keep(r, open.since, c, out.slice(open.from));
  }
  return out;
}

export function blockReader(
  n: Named,
  sheet: ReadContext["sheet"],
  rels: ReadonlyMap<string, string>,
  fields: FieldReader,
  colours?: ReadContext["colours"],
  known: Map<number, Known> = new Map(),
): BlockReader {
  const counted: Counted = {};
  const holder: { r: BlockReader | null } = { r: null };
  const ctx: ReadContext = {
    n,
    sheet,
    rels,
    led: 0,
    fields,
    ...(colours === undefined ? {} : { colours }),
    blocks: (container) => (holder.r === null ? [] : readBlocks(holder.r, container)),
  };
  holder.r = { n, ctx, counted, note: null, inherited: [], cell: null, known };
  return holder.r;
}
