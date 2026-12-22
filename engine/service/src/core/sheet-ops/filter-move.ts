// The sheet's filter buttons put on a range, moved to another, or taken off with the rows their criteria hid shown again,
// as Excel does when a person turns them off: the autoFilter's ref, its filter columns' colId (an offset from the range's left
// column; one the new range leaves out goes), a sort it holds over the range, and the sheet's _xlnm._FilterDatabase
// name, which names the same range in the files Excel writes. What may move is filter-check.ts's.
import type { OpenDocument } from "@agentic-office/contracts";
import { columnLetters, quoteSheet, type Area, type RangeAt } from "@agentic-office/types";
import {
  areaOfText,
  areaText,
  attrAt,
  attrSplice,
  attrRemoval,
  childNamed,
  childrenNamed,
  removal,
  rowsOf,
  sheetDataOf,
  textOf,
  textSplice,
  tokensOf,
} from "../refs/sheet-xml.ts";
import type { SheetModel, WorkbookModel } from "../sml/index.ts";
import { AFTER_NAMES } from "../sheet-write/print.ts";
import { slot } from "../sheet-write/page-settings.ts";
import { cellPrefix } from "../sheet-write/rows.ts";
import { elementRange, escapeText, localName, tagName, TOKEN, type XmlSplice, type XmlTokens } from "../xml/index.ts";
import { AFTER_MERGES } from "./merges.ts";

export interface FilterMove {
  /** null: the sheet has none. */
  readonly from: RangeAt | null;
  /** null: taken off. */
  readonly to: RangeAt | null;
  /** The rows that show again (filter-check.ts filteredOut). */
  readonly shows?: readonly number[];
}
type Moved = FilterMove & { readonly from: RangeAt; readonly to: RangeAt };

const same = (a: Area, b: Area): boolean =>
  a.top === b.top && a.left === b.left && a.bottom === b.bottom && a.right === b.right;

/**
 * A sort's ref over the filter's rows follows them with its own choice of header row (openpyxl's starts at the header,
 * Excel's and LibreOffice's below it), and over the filter's columns follows those; any other stays.
 */
function sortSplice(t: XmlTokens, el: number, m: Moved): XmlSplice | null {
  const ref = attrAt(t, el, "ref");
  const a = ref === null ? null : areaOfText(ref.value);
  const head = a === null ? -1 : a.top - m.from.top;
  if (a === null || (head !== 0 && head !== 1) || a.bottom !== m.from.bottom) return null;
  const wide = a.left === m.from.left && a.right === m.from.right;
  const cols = wide ? { left: m.to.left, right: m.to.right } : {};
  return attrSplice(
    t,
    el,
    "ref",
    areaText({ ...a, ...cols, top: m.to.top + head, bottom: m.to.bottom }),
  );
}

/** A sort condition on a column the new range leaves out: the sort no longer applies to the buttons' range. */
function sortLeft(t: XmlTokens, sort: number, m: Moved): boolean {
  return childrenNamed(t, sort, "sortCondition").some((c) => {
    const a = areaOfText(attrAt(t, c, "ref")?.value ?? "");
    return a !== null && (a.left < m.to.left || a.right > m.to.right);
  });
}

/** The rows' splices that show them again. */
function shownRows(t: XmlTokens, rows: readonly number[]): XmlSplice[] {
  const wanted = new Set(rows);
  return rowsOf(t, sheetDataOf(t)).flatMap((r) => (wanted.has(r.row) ? (attrRemoval(t, r.el, "hidden") ?? []) : []));
}

/** What CT_Worksheet has after its autoFilter (ECMA-376 Part 1, 18.3.1.99). */
const AFTER = ["sortState", "dataConsolidate", "customSheetViews", "mergeCells", ...AFTER_MERGES];

/** The sheet part's splices that put its filter buttons on, move them or take them off; none when its autoFilter is not on `from`. */
export function filterSplices(t: XmlTokens, m: FilterMove): XmlSplice[] {
  if (m.from === null) {
    const at = slot(t, t.root, AFTER);
    return m.to === null ? [] : [{ from: at, to: at, text: `<${cellPrefix(t)}autoFilter ref="${areaText(m.to)}"/>` }];
  }
  return movedSplices(t, { ...m, from: m.from });
}

function movedSplices(t: XmlTokens, m: FilterMove & { readonly from: RangeAt }): XmlSplice[] {
  const filter = childNamed(t, t.root, "autoFilter");
  const ref = filter === undefined ? null : attrAt(t, filter, "ref");
  const at = ref === null ? null : areaOfText(ref.value);
  if (filter === undefined || at === null || !same(at, m.from)) return [];
  if (m.to === null) return [removal(t, filter), ...shownRows(t, m.shows ?? [])];
  const to = m.to;
  const out = [attrSplice(t, filter, "ref", areaText(to))];
  const width = to.right - to.left + 1;
  for (const fc of childrenNamed(t, filter, "filterColumn")) {
    const id = Number(attrAt(t, fc, "colId")?.value ?? Number.NaN);
    if (!Number.isInteger(id)) continue;
    const next = id + m.from.left - to.left;
    if (next < 0 || next >= width) out.push(removal(t, fc));
    else if (next !== id) out.push(attrSplice(t, fc, "colId", String(next)));
  }
  const sort = childNamed(t, filter, "sortState");
  if (sort !== undefined && sortLeft(t, sort, { ...m, to })) out.push(removal(t, sort));
  else if (sort !== undefined)
    for (const el of [sort, ...childrenNamed(t, sort, "sortCondition")]) {
      const s = sortSplice(t, el, { ...m, to });
      if (s !== null) out.push(s);
    }
  return out;
}

const absolute = (a: Area): string =>
  `$${columnLetters(a.left)}$${a.top}:$${columnLetters(a.right)}$${a.bottom}`;

/** The hidden name Excel gives a sheet's filter range. */
const nameXml = (p: string, sheet: SheetModel, index: number, to: Area): string =>
  `<${p}definedName name="_xlnm._FilterDatabase" localSheetId="${index}" hidden="1">${escapeText(`${quoteSheet(sheet.name)}!${absolute(to)}`)}</${p}definedName>`;

/**
 * The workbook part's splices that rewrite each moved filter's _xlnm._FilterDatabase name, take it out with its buttons,
 * or add it for new ones.
 */
export function filterNames(
  doc: OpenDocument,
  model: WorkbookModel,
  moves: ReadonlyMap<SheetModel, FilterMove>,
): XmlSplice[] {
  const t = tokensOf(doc, model.part);
  const list = childNamed(t, t.root, "definedNames");
  if (moves.size === 0) return [];
  const root = tagName(t, t.root);
  const p = root.slice(0, root.length - localName(root).length);
  const added = [...moves]
    .flatMap(([sheet, m]) => (m.from === null && m.to !== null ? [nameXml(p, sheet, model.sheets.indexOf(sheet), m.to)] : []))
    .join("");
  if (list === undefined || t.kind[list] === TOKEN.empty) {
    const at = list === undefined ? slot(t, t.root, AFTER_NAMES) : 0;
    const place = list === undefined ? { from: at, to: at } : elementRange(t, list);
    return added === "" ? [] : [{ ...place, text: `<${p}definedNames>${added}</${p}definedNames>` }];
  }
  const splices: XmlSplice[] = [];
  const names = childrenNamed(t, list, "definedName");
  let gone = 0;
  for (const el of names) {
    if (attrAt(t, el, "name")?.value.toLowerCase() !== "_xlnm._filterdatabase") continue;
    const sheet = model.sheets[Number(attrAt(t, el, "localSheetId")?.value ?? Number.NaN)];
    const m = sheet === undefined ? undefined : moves.get(sheet);
    const body = textOf(t, el);
    if (sheet === undefined || m === undefined || body === null) continue;
    if (m.to === null) gone++;
    splices.push(m.to === null ? removal(t, el) : textSplice(body, `${quoteSheet(sheet.name)}!${absolute(m.to)}`));
  }
  // An empty list of names is none a workbook may hold.
  if (gone === names.length && added === "") return [removal(t, list)];
  const end = t.start[t.pair[list] ?? list] ?? 0;
  return added === "" ? splices : [...splices, { from: end, to: end, text: added }];
}
