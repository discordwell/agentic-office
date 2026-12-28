// One sheet part (ECMA-376 Part 1): its cells, rows, columns, merges, frozen panes, protection, hyperlinks,
// autofilter, validation, conditional formats and extLst, and the relationship ids of what it hosts. A chart sheet
// or dialog sheet holds no cells; a macro sheet's are read as a worksheet's.
import {
  MAX_COLS,
  type Area,
  type RangeAt,
  type SheetKey,
  type XfIndex,
} from "@agentic-office/types";
import { childElements, localName, tagName, textContent } from "../xml/access.ts";
import type { XmlTokens } from "../xml/tokenize.ts";
import type { Relationship } from "../opc/index.ts";
import { readSheetData, type SheetDataRead } from "./cells.ts";
import type {
  ConditionalFormat,
  ExtBlock,
  Hyperlink,
  LineProps,
  SharedStrings,
  Validation,
} from "./model.ts";
import { areaOf, onSheet } from "./ranges.ts";
import { mainConditional, mainValidations, readExtList } from "./rules.ts";
import { SML, XDR } from "./strict.ts";
import type { DxfFacts } from "./styles.ts";
import { attr, bool, descendants, int, isEl, kid, kids, nsOf, num, relId } from "./xml.ts";

export interface SheetDraft {
  readonly raw: Pick<SheetDataRead, "list" | "starts">;
  readonly rows: ReadonlyMap<number, LineProps>;
  readonly heightsByHand: ReadonlySet<number>;
  readonly breaks: readonly number[];
  readonly cols: ReadonlyMap<number, LineProps>;
  readonly fitted: ReadonlySet<number>;
  readonly merges: readonly RangeAt[];
  readonly frozen: { readonly rows: number; readonly cols: number } | null;
  readonly defaultWidth: number;
  readonly defaultHeight: number | null;
  readonly protected: boolean;
  readonly openRanges: readonly Area[];
  readonly validations: readonly Validation[];
  readonly conditional: readonly ConditionalFormat[];
  readonly hyperlinks: readonly Hyperlink[];
  readonly autoFilter: RangeAt | null;
  readonly ext: readonly ExtBlock[];
  /** Relationship ids of the parts the sheet places: tables, and the anchor an OLE object or control has here. */
  readonly tableIds: readonly string[];
  readonly anchors: ReadonlyMap<string, Area>;
}
/**
 * Excel's width of a column with no <col> width and no defaultColWidth: baseColWidth's 8 digits and its padding, the
 * 8.43 characters (64 pixels at Calibri 11) Excel shows. A baseColWidth of n gives n plus the same padding (inferred).
 */
export const DEFAULT_WIDTH = 9.140625;

/** A sheet with no part: nothing on it. */
export const EMPTY_DRAFT: SheetDraft = {
  raw: { list: [], starts: [] },
  rows: new Map(),
  heightsByHand: new Set(),
  breaks: [],
  cols: new Map(),
  fitted: new Set(),
  merges: [],
  frozen: null,
  defaultWidth: DEFAULT_WIDTH,
  defaultHeight: null,
  protected: false,
  openRanges: [],
  validations: [],
  conditional: [],
  hyperlinks: [],
  autoFilter: null,
  ext: [],
  tableIds: [],
  anchors: new Map(),
};
function defaultWidthOf(t: XmlTokens, el: number): number {
  const width = num(attr(t, el, "defaultColWidth"));
  if (width !== null) return width;
  const base = num(attr(t, el, "baseColWidth"));
  return base === null ? DEFAULT_WIDTH : base + DEFAULT_WIDTH - 8;
}

export interface SheetContext {
  readonly key: SheetKey;
  readonly strings: SharedStrings;
  readonly date1904: boolean;
  readonly dxfs: readonly DxfFacts[];
  readonly rel: (id: string) => Relationship | undefined;
}

function colsOf(t: XmlTokens, cols: number, fitted: Set<number>): Map<number, LineProps> {
  const out = new Map<number, LineProps>();
  for (const c of kids(t, cols, "col")) {
    const min = int(attr(t, c, "min")) ?? 0;
    const max = Math.min(int(attr(t, c, "max")) ?? min, MAX_COLS);
    const style = int(attr(t, c, "style"));
    const props: LineProps = {
      hidden: bool(attr(t, c, "hidden"), false),
      outline: int(attr(t, c, "outlineLevel")) ?? 0,
      xf: style === null ? null : (style as XfIndex),
      size: num(attr(t, c, "width")),
    };
    const fits = bool(attr(t, c, "bestFit"), false);
    for (let k = Math.max(1, min); k <= max; k++) {
      out.set(k, props);
      if (fits) fitted.add(k);
    }
  }
  return out;
}

function frozenOf(t: XmlTokens, views: number): SheetDraft["frozen"] {
  const view = kid(t, views, "sheetView");
  const pane = view === undefined ? undefined : kid(t, view, "pane");
  if (pane === undefined) return null;
  const state = attr(t, pane, "state") ?? "split";
  if (state !== "frozen" && state !== "frozenSplit") return null;
  return { rows: num(attr(t, pane, "ySplit")) ?? 0, cols: num(attr(t, pane, "xSplit")) ?? 0 };
}

function hyperlinksOf(t: XmlTokens, list: number, ctx: SheetContext): Hyperlink[] {
  return kids(t, list, "hyperlink").flatMap((h): Hyperlink[] => {
    const at = areaOf(attr(t, h, "ref"));
    if (at === null) return [];
    const id = relId(t, h);
    const rel = id === undefined ? undefined : ctx.rel(id);
    const location = attr(t, h, "location");
    if (rel !== undefined) {
      const target = location === undefined ? rel.target : `${rel.target}#${location}`;
      return [{ at: onSheet(ctx.key, at), target, external: rel.external }];
    }
    return location === undefined
      ? []
      : [{ at: onSheet(ctx.key, at), target: location, external: false }];
  });
}

/** The anchors of OLE objects and controls by relationship id: <anchor><from>…<to>, 0-based. */
function anchorsOf(t: XmlTokens, holder: number, into: Map<string, Area>): void {
  for (const el of [
    ...descendants(t, holder, "oleObject", SML),
    ...descendants(t, holder, "control", SML),
  ]) {
    const id = relId(t, el);
    const anchor = descendants(t, el, "anchor", SML)[0];
    if (id === undefined || anchor === undefined || into.has(id)) continue;
    const corner = (name: string): { row: number; col: number } | null => {
      const c = kid(t, anchor, name);
      const col = c === undefined ? undefined : kid(t, c, "col", XDR);
      const row = c === undefined ? undefined : kid(t, c, "row", XDR);
      if (col === undefined || row === undefined) return null;
      return { row: (int(textContent(t, row)) ?? 0) + 1, col: (int(textContent(t, col)) ?? 0) + 1 };
    };
    const from = corner("from");
    const to = corner("to") ?? from;
    if (from !== null && to !== null)
      into.set(id, { top: from.row, left: from.col, bottom: to.row, right: to.col });
  }
}

interface Parts {
  raw: Pick<SheetDataRead, "list" | "starts">;
  rows: ReadonlyMap<number, LineProps>;
  heightsByHand: ReadonlySet<number>;
  breaks: number[];
  cols: Map<number, LineProps>;
  fitted: Set<number>;
  merges: RangeAt[];
  frozen: SheetDraft["frozen"];
  defaultWidth: number;
  defaultHeight: number | null;
  protected: boolean;
  openRanges: Area[];
  validations: Validation[];
  conditional: ConditionalFormat[];
  hyperlinks: Hyperlink[];
  autoFilter: RangeAt | null;
  ext: ExtBlock[];
  tableIds: string[];
  anchors: Map<string, Area>;
}

function child(t: XmlTokens, el: number, name: string, ctx: SheetContext, p: Parts): void {
  switch (name) {
    case "sheetData": {
      const d = readSheetData(t, el, ctx.key, ctx.strings, ctx.date1904);
      p.raw = d;
      p.rows = d.rows;
      p.heightsByHand = d.byHand;
      return;
    }
    case "cols":
      for (const [k, v] of colsOf(t, el, p.fitted)) p.cols.set(k, v);
      return;
    case "sheetViews":
      p.frozen = frozenOf(t, el);
      return;
    case "rowBreaks":
      p.breaks.push(...kids(t, el, "brk").flatMap((b) => int(attr(t, b, "id")) ?? []));
      return;
    case "sheetProtection":
      p.protected = bool(attr(t, el, "sheet"), false);
      return;
    case "protectedRanges":
      for (const r of kids(t, el, "protectedRange"))
        if (["password", "hashValue", "securityDescriptor"].every((a) => (attr(t, r, a) ?? "") === "") && kids(t, r, "securityDescriptor").length === 0)
          p.openRanges.push(...(attr(t, r, "sqref") ?? "").split(/\s+/u).flatMap((a) => areaOf(a) ?? []));
      return;
    case "autoFilter": {
      const a = areaOf(attr(t, el, "ref"));
      p.autoFilter = a === null ? null : onSheet(ctx.key, a);
      return;
    }
    case "mergeCells":
      for (const m of kids(t, el, "mergeCell")) {
        const a = areaOf(attr(t, m, "ref"));
        if (a !== null) p.merges.push(onSheet(ctx.key, a));
      }
      return;
    case "conditionalFormatting":
      p.conditional.push(mainConditional(t, el, ctx.key, ctx.dxfs));
      return;
    case "dataValidations":
      for (const x of mainValidations(t, el, ctx.key)) p.validations.push(x);
      return;
    case "hyperlinks":
      for (const x of hyperlinksOf(t, el, ctx)) p.hyperlinks.push(x);
      return;
    case "tableParts":
      for (const tp of kids(t, el, "tablePart")) {
        const id = relId(t, tp);
        if (id !== undefined) p.tableIds.push(id);
      }
      return;
    case "oleObjects":
    case "controls":
      anchorsOf(t, el, p.anchors);
      return;
    case "extLst": {
      const ext = readExtList(t, el, ctx.key, ctx.dxfs);
      p.ext.push(...ext.blocks);
      p.validations.push(...ext.validations);
      p.conditional.push(...ext.conditional);
      return;
    }
  }
}

const MC = "http://schemas.openxmlformats.org/markup-compatibility/2006";

/** A worksheet's children, with each mc:AlternateContent read as its first mc:Choice's, else its mc:Fallback's. */
function worksheetChildren(t: XmlTokens, holder: number): number[] {
  return childElements(t, holder).flatMap((el) => {
    if (!isEl(t, el, "AlternateContent", MC)) return [el];
    const branch = kid(t, el, "Choice", MC) ?? kid(t, el, "Fallback", MC);
    return branch === undefined ? [] : worksheetChildren(t, branch);
  });
}

export function readSheet(t: XmlTokens, ctx: SheetContext): SheetDraft {
  const p: Parts = {
    raw: { list: [], starts: [] },
    rows: new Map(),
    heightsByHand: new Set(),
    breaks: [],
    cols: new Map(),
    fitted: new Set(),
    merges: [],
    frozen: null,
    defaultWidth: DEFAULT_WIDTH,
    defaultHeight: null,
    protected: false,
    openRanges: [],
    validations: [],
    conditional: [],
    hyperlinks: [],
    autoFilter: null,
    ext: [],
    tableIds: [],
    anchors: new Map(),
  };
  for (const el of worksheetChildren(t, t.root)) {
    if (nsOf(t, el) !== SML) continue;
    const name = localName(tagName(t, el));
    if (name === "sheetFormatPr") {
      p.defaultWidth = defaultWidthOf(t, el);
      p.defaultHeight = num(attr(t, el, "defaultRowHeight"));
    }
    else child(t, el, name, ctx, p);
  }
  return p;
}
