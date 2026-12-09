// The sheet's filter buttons moved to another range: the autoFilter's ref, its filter columns' colId (an offset from
// the range's left column; one the new range leaves out goes), a sort it holds over the range, and the sheet's
// _xlnm._FilterDatabase name, which names the same range in the files Excel writes. What may move is filter-check.ts's.
import type { OpenDocument } from "@agentic-office/contracts";
import { columnLetters, quoteSheet, type Area, type RangeAt } from "@agentic-office/types";
import type { PartEdit } from "../opc/index.ts";
import {
  areaOfText,
  areaText,
  attrAt,
  attrSplice,
  childNamed,
  childrenNamed,
  removal,
  textOf,
  textSplice,
  tokensOf,
} from "../refs/sheet-xml.ts";
import type { SheetModel, WorkbookModel } from "../sml/index.ts";
import { spliceXml, type XmlSplice, type XmlTokens } from "../xml/index.ts";

export interface FilterMove {
  readonly from: RangeAt;
  readonly to: RangeAt;
}

const same = (a: Area, b: Area): boolean =>
  a.top === b.top && a.left === b.left && a.bottom === b.bottom && a.right === b.right;

/**
 * A sort's ref over the filter's rows follows them with its own choice of header row (openpyxl's starts at the header,
 * Excel's and LibreOffice's below it), and over the filter's columns follows those; any other stays.
 */
function sortSplice(t: XmlTokens, el: number, m: FilterMove): XmlSplice | null {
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
function sortLeft(t: XmlTokens, sort: number, m: FilterMove): boolean {
  return childrenNamed(t, sort, "sortCondition").some((c) => {
    const a = areaOfText(attrAt(t, c, "ref")?.value ?? "");
    return a !== null && (a.left < m.to.left || a.right > m.to.right);
  });
}

/** The sheet part's splices that move its filter buttons; none when its autoFilter is not on `from`. */
export function filterSplices(t: XmlTokens, m: FilterMove): XmlSplice[] {
  const filter = childNamed(t, t.root, "autoFilter");
  const ref = filter === undefined ? null : attrAt(t, filter, "ref");
  const at = ref === null ? null : areaOfText(ref.value);
  if (filter === undefined || at === null || !same(at, m.from)) return [];
  const out = [attrSplice(t, filter, "ref", areaText(m.to))];
  const width = m.to.right - m.to.left + 1;
  for (const fc of childrenNamed(t, filter, "filterColumn")) {
    const id = Number(attrAt(t, fc, "colId")?.value ?? Number.NaN);
    if (!Number.isInteger(id)) continue;
    const next = id + m.from.left - m.to.left;
    if (next < 0 || next >= width) out.push(removal(t, fc));
    else if (next !== id) out.push(attrSplice(t, fc, "colId", String(next)));
  }
  const sort = childNamed(t, filter, "sortState");
  if (sort !== undefined && sortLeft(t, sort, m)) out.push(removal(t, sort));
  else if (sort !== undefined)
    for (const el of [sort, ...childrenNamed(t, sort, "sortCondition")]) {
      const s = sortSplice(t, el, m);
      if (s !== null) out.push(s);
    }
  return out;
}

const absolute = (a: Area): string =>
  `$${columnLetters(a.left)}$${a.top}:$${columnLetters(a.right)}$${a.bottom}`;

/** The workbook part with each moved filter's _xlnm._FilterDatabase name rewritten; null when it holds none. */
export function filterNames(
  doc: OpenDocument,
  model: WorkbookModel,
  moves: ReadonlyMap<SheetModel, FilterMove>,
): PartEdit | null {
  const t = tokensOf(doc, model.part);
  const list = childNamed(t, t.root, "definedNames");
  if (list === undefined || moves.size === 0) return null;
  const splices: XmlSplice[] = [];
  for (const el of childrenNamed(t, list, "definedName")) {
    if (attrAt(t, el, "name")?.value.toLowerCase() !== "_xlnm._filterdatabase") continue;
    const sheet = model.sheets[Number(attrAt(t, el, "localSheetId")?.value ?? Number.NaN)];
    const m = sheet === undefined ? undefined : moves.get(sheet);
    const body = textOf(t, el);
    if (sheet === undefined || m === undefined || body === null) continue;
    splices.push(textSplice(body, `${quoteSheet(sheet.name)}!${absolute(m.to)}`));
  }
  return splices.length === 0 ? null : { part: model.part, text: spliceXml(t.source, splices) };
}
