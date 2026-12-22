// The holders of the changed sheet's single ranges and lines: the autofilter with its filter columns and sort
// ranges, the dimension, the views' panes and selections, the column ranges of <cols>, and the manual page breaks.
// A deleted cell of a view goes to the line the delete leaves there, as a selection stays put.
import { quoteSheet, type Area, type PartName } from "@agentic-office/types";
import type { XmlSplice, XmlTokens } from "../xml/index.ts";
import {
  areaOfText,
  areaText,
  attrAt,
  attrSplice,
  cellOfText,
  cellText,
  childNamed,
  childrenNamed,
  removal,
  sqrefAreas,
  tokensOf,
} from "./sheet-xml.ts";
import { inPlace, keptLine, sameArea, shiftArea, shiftLine, shiftSpan } from "./span.ts";
import {
  EditsBuilder,
  NO_EDITS,
  type HolderBook,
  type HolderChange,
  type HolderKind,
  type HolderResult,
  type ReferenceHolder,
} from "./types.ts";

export interface Pass {
  readonly t: XmlTokens;
  readonly part: PartName;
  readonly c: HolderChange;
  readonly out: EditsBuilder;
  readonly sheet: string;
  readonly cells: number;
}

type Run = (p: Pass) => void;

function onSheet(kind: HolderKind, run: Run): ReferenceHolder {
  return {
    kind,
    ops: ["shift"],
    rewrite(book: HolderBook, c: HolderChange): HolderResult {
      const sheet = book.model.sheets.find((s) => s.key === c.sheet);
      if (sheet?.part == null) return NO_EDITS;
      const out = new EditsBuilder();
      const t = tokensOf(book.doc, sheet.part);
      run({ t, part: sheet.part, c, out, sheet: sheet.name, cells: sheet.cells.count });
      return out.done();
    },
  };
}

/** A ref attribute moved with its area; "gone" when the change deletes all of it. */
function refSplice(p: Pass, el: number, name: string, grow: boolean): XmlSplice | null | "gone" {
  const a = attrAt(p.t, el, name);
  const area = a === null ? null : areaOfText(a.value);
  if (a === null || area === null) return null;
  const next = shiftArea(area, grow ? p.c : { ...p.c, grow: null });
  if (next === null) return "gone";
  return sameArea(area, next) ? null : attrSplice(p.t, el, name, areaText(next));
}

/** A filter column's colId, a zero-based offset inside the filter's ref: moved by the column change, or gone. */
export function filterColumns(p: Pass, filter: number, before: Area, after: Area): void {
  if (p.c.axis !== "col") return;
  for (const fc of childrenNamed(p.t, filter, "filterColumn")) {
    const id = Number(attrAt(p.t, fc, "colId")?.value ?? Number.NaN);
    if (!Number.isInteger(id)) continue;
    const line = shiftLine(before.left + id, p.c);
    if (line === null) p.out.splice(p.part, removal(p.t, fc));
    else if (line - after.left !== id)
      p.out.splice(p.part, attrSplice(p.t, fc, "colId", String(line - after.left)));
  }
}

/** A sortState's ref and each sortCondition's; a condition whose range is deleted goes. */
export function sortState(p: Pass, sort: number): void {
  const s = refSplice(p, sort, "ref", true);
  if (s === "gone") {
    p.out.splice(p.part, removal(p.t, sort));
    return;
  }
  p.out.splice(p.part, s);
  for (const cond of childrenNamed(p.t, sort, "sortCondition")) {
    const r = refSplice(p, cond, "ref", true);
    p.out.splice(p.part, r === "gone" ? removal(p.t, cond) : r);
  }
}

const autofilter: Run = (p) => {
  // Rows typed under a list join it, and its filter buttons take them by their own line.
  if (inPlace(p.c)) return;
  const filter = childNamed(p.t, p.t.root, "autoFilter");
  const ref = filter === undefined ? null : attrAt(p.t, filter, "ref");
  const area = ref === null ? null : areaOfText(ref.value);
  if (filter !== undefined && ref !== null && area !== null) {
    const next = shiftArea(area, p.c);
    if (next === null) {
      p.out.splice(p.part, removal(p.t, filter));
      p.out.removed.push(`filter ${quoteSheet(p.sheet)}!${ref.value}`);
    } else {
      if (!sameArea(area, next))
        p.out.splice(p.part, attrSplice(p.t, filter, "ref", areaText(next)));
      filterColumns(p, filter, area, next);
      const inner = childNamed(p.t, filter, "sortState");
      if (inner !== undefined) sortState(p, inner);
    }
  }
  const sheetSort = childNamed(p.t, p.t.root, "sortState");
  if (sheetSort !== undefined) sortState(p, sheetSort);
};

const dimension: Run = (p) => {
  const dim = childNamed(p.t, p.t.root, "dimension");
  if (dim === undefined || p.cells === 0) return;
  const s = refSplice(p, dim, "ref", false);
  p.out.splice(p.part, s === "gone" ? attrSplice(p.t, dim, "ref", "A1") : s);
};

/** A cell attribute moved; a deleted cell takes the line the delete leaves there. */
function cellSplice(p: Pass, el: number, name: string): string | null {
  const a = attrAt(p.t, el, name);
  const at = a === null ? null : cellOfText(a.value);
  if (a === null || at === null) return null;
  const row = p.c.axis === "row" ? keptLine(at.row, p.c) : at.row;
  const col = p.c.axis === "col" ? keptLine(at.col, p.c) : at.col;
  const next = cellText(row, col);
  if (next !== a.value) p.out.splice(p.part, attrSplice(p.t, el, name, next));
  return next;
}

const views: Run = (p) => {
  const list = childNamed(p.t, p.t.root, "sheetViews");
  if (list === undefined) return;
  const flat = { ...p.c, grow: null };
  for (const view of childrenNamed(p.t, list, "sheetView")) {
    const pane = childNamed(p.t, view, "pane");
    if (pane !== undefined) cellSplice(p, pane, "topLeftCell");
    for (const sel of childrenNamed(p.t, view, "selection")) {
      const active = cellSplice(p, sel, "activeCell");
      const sq = attrAt(p.t, sel, "sqref");
      const areas = sq === null ? null : sqrefAreas(sq.value);
      if (sq === null || areas === null) continue;
      const moved = areas.flatMap((a) => shiftArea(a, flat) ?? []);
      const next = moved.length === 0 ? (active ?? "A1") : moved.map(areaText).join(" ");
      if (next !== sq.value) p.out.splice(p.part, attrSplice(p.t, sel, "sqref", next));
    }
  }
};

/** <cols>: each col range's min and max through a column change; a range the change deletes goes. */
const cols: Run = (p) => {
  const list = childNamed(p.t, p.t.root, "cols");
  if (list === undefined || p.c.axis !== "col") return;
  const items = childrenNamed(p.t, list, "col");
  const gone: number[] = [];
  for (const el of items) {
    const min = Number(attrAt(p.t, el, "min")?.value ?? Number.NaN);
    const max = Number(attrAt(p.t, el, "max")?.value ?? Number.NaN);
    if (!Number.isInteger(min) || !Number.isInteger(max)) continue;
    const s = shiftSpan(min, max, { ...p.c, grow: null });
    if (s === null) gone.push(el);
    else {
      if (s[0] !== min) p.out.splice(p.part, attrSplice(p.t, el, "min", String(s[0])));
      if (s[1] !== max) p.out.splice(p.part, attrSplice(p.t, el, "max", String(s[1])));
    }
  }
  if (gone.length === items.length && gone.length > 0) {
    p.out.splice(p.part, removal(p.t, list));
    return;
  }
  p.out.splice(p.part, ...gone.map((el) => removal(p.t, el)));
};

/** Manual breaks of the changed axis. A break's id is the zero-based line it sits before; a deleted line's goes. */
const breaks: Run = (p) => {
  const list = childNamed(p.t, p.t.root, p.c.axis === "row" ? "rowBreaks" : "colBreaks");
  if (list === undefined) return;
  const items = childrenNamed(p.t, list, "brk");
  const left: number[] = [];
  const gone: number[] = [];
  for (const brk of items) {
    const id = Number(attrAt(p.t, brk, "id")?.value ?? Number.NaN);
    if (!Number.isInteger(id)) {
      left.push(brk);
      continue;
    }
    const line = shiftLine(id + 1, p.c);
    if (line === null) gone.push(brk);
    else {
      left.push(brk);
      if (line - 1 !== id) p.out.splice(p.part, attrSplice(p.t, brk, "id", String(line - 1)));
    }
  }
  if (gone.length === 0) return;
  if (left.length === 0) {
    p.out.splice(p.part, removal(p.t, list));
    return;
  }
  p.out.splice(p.part, ...gone.map((el) => removal(p.t, el)));
  if (attrAt(p.t, list, "count") !== null)
    p.out.splice(p.part, attrSplice(p.t, list, "count", String(left.length)));
  if (attrAt(p.t, list, "manualBreakCount") !== null) {
    const manual = left.filter((b) => ["1", "true"].includes(attrAt(p.t, b, "man")?.value ?? ""));
    p.out.splice(p.part, attrSplice(p.t, list, "manualBreakCount", String(manual.length)));
  }
};

export const autofilterHolder: ReferenceHolder = onSheet("autofilter", autofilter);
export const dimensionHolder: ReferenceHolder = onSheet("dimension", dimension);
export const viewsHolder: ReferenceHolder = onSheet("views", views);
export const colsHolder: ReferenceHolder = onSheet("cols", cols);
export const breaksHolder: ReferenceHolder = onSheet("breaks", breaks);
