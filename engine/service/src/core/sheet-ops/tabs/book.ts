// The workbook part and the package for renaming, moving and deleting a sheet: the <sheet> in <sheets>, every
// localSheetId, activeTab and firstSheet that counts sheets by position (positionSplices), app.xml's titles, and for
// a delete the sheet's relationship, its content type and every part only it reaches.
import type { OpenDocument } from "@agentic-office/contracts";
import type { PartName, SheetKey } from "@agentic-office/types";
import {
  CONTENT_TYPES_PART,
  packagePart,
  partKey,
  partXml,
  relationshipsOf,
  relationshipsPartOf,
  type PartEdit,
} from "../../opc/index.ts";
import type { SheetModel, WorkbookModel } from "../../sml/index.ts";
import { attrAt, attrSplice, childNamed, tokensOf } from "../../refs/sheet-xml.ts";
import { positionSplices, retitledApp, worksheetNames } from "../../sheet-write/index.ts";
import { without } from "../../sheet-write/chain.ts";
import {
  attributesOf,
  childElements,
  decodeAttribute,
  elementRange,
  escapeAttribute,
  localName,
  spliceXml,
  tagName,
  type XmlSplice,
  type XmlTokens,
} from "../../xml/index.ts";

interface Book {
  readonly t: XmlTokens;
  /** The <sheet> elements in tab order. */
  readonly sheets: readonly number[];
}

function bookOf(doc: OpenDocument, model: WorkbookModel): Book {
  const read = partXml(doc, model.part);
  if (read === undefined || !read.ok) throw new RangeError("the workbook part does not read");
  const t = read.xml.tokens;
  const named = (i: number, local: string): number[] =>
    childElements(t, i).filter((k) => localName(tagName(t, k)) === local);
  const list = named(t.root, "sheets")[0];
  if (list === undefined) throw new RangeError("the workbook part has no <sheets>");
  return { t, sheets: named(list, "sheet") };
}

function attr(
  t: XmlTokens,
  el: number,
  name: (n: string) => boolean,
): { value: string; from: number; to: number } | null {
  const a = attributesOf(t, el).find((x) => name(x.name));
  return a === undefined
    ? null
    : { value: decodeAttribute(a.raw), from: a.valueStart, to: a.valueEnd };
}

const position = (model: WorkbookModel, key: SheetKey): number =>
  model.sheets.findIndex((s) => s.key === key);

/** app.xml with the worksheets listed as `after` lists the sheets, or null when nothing changes. */
function titles(
  doc: OpenDocument,
  model: WorkbookModel,
  after: readonly SheetModel[],
): PartEdit | null {
  return retitledApp(doc, worksheetNames(model), worksheetNames({ ...model, sheets: after }));
}

/** The <sheet name> of the sheet, and app.xml's titles. */
export function renamedBook(
  doc: OpenDocument,
  model: WorkbookModel,
  key: SheetKey,
  to: string,
): PartEdit[] {
  const b = bookOf(doc, model);
  const el = b.sheets[position(model, key)];
  const a = el === undefined ? null : attr(b.t, el, (n) => n === "name");
  if (a === null) throw new RangeError(`no <sheet> for sheet ${String(key)}`);
  const text = spliceXml(b.t.source, [{ from: a.from, to: a.to, text: escapeAttribute(to, '"') }]);
  const after = model.sheets.map((s) => (s.key === key ? { ...s, name: to } : s));
  const app = titles(doc, model, after);
  return [{ part: model.part, text }, ...(app === null ? [] : [app])];
}

/** The tab order after the sheet moves after `after`, or first. */
export function movedOrder(
  model: WorkbookModel,
  key: SheetKey,
  after: SheetKey | null,
): SheetModel[] {
  const moved = model.sheets.find((s) => s.key === key);
  const rest = model.sheets.filter((s) => s.key !== key);
  if (moved === undefined) return [...model.sheets];
  const at = after === null ? 0 : rest.findIndex((s) => s.key === after) + 1;
  return [...rest.slice(0, at), moved, ...rest.slice(at)];
}

/** The <sheet> placed at its new position, every position-counting attribute moved, and app.xml's titles. */
export function movedBook(
  doc: OpenDocument,
  model: WorkbookModel,
  order: readonly SheetModel[],
  key: SheetKey,
): PartEdit[] {
  const b = bookOf(doc, model);
  const from = position(model, key);
  const el = b.sheets[from];
  if (el === undefined) throw new RangeError(`no <sheet> for sheet ${String(key)}`);
  const r = elementRange(b.t, el);
  const next = order[order.findIndex((s) => s.key === key) + 1];
  const anchor = next === undefined ? undefined : b.sheets[position(model, next.key)];
  const list = b.t.parent[el] ?? b.t.root;
  const at =
    anchor === undefined ? (b.t.start[b.t.pair[list] ?? list] ?? 0) : (b.t.start[anchor] ?? 0);
  const splices: XmlSplice[] = [
    { from: r.from, to: r.to, text: "" },
    { from: at, to: at, text: b.t.source.slice(r.from, r.to) },
    ...positionSplices(b.t, (k) => {
      const s = model.sheets[k];
      return s === undefined ? k : order.findIndex((x) => x.key === s.key);
    }),
  ];
  const app = titles(doc, model, order);
  return [
    { part: model.part, text: spliceXml(b.t.source, splices) },
    ...(app === null ? [] : [app]),
  ];
}

/** The parts a relationship reaches from the package without passing through `skip`. */
function reachedWithout(doc: OpenDocument, skip: PartName): Set<string> {
  const seen = new Set<string>();
  const queue: (PartName | null)[] = [null];
  for (let q = 0; q < queue.length; q++) {
    for (const r of relationshipsOf(doc, queue[q] ?? null)) {
      if (r.part === null || partKey(r.part) === partKey(skip) || seen.has(partKey(r.part)))
        continue;
      seen.add(partKey(r.part));
      queue.push(r.part);
    }
  }
  return seen;
}

/** The sheet's part and every part only it reaches, with their relationship parts. */
export function goneWith(doc: OpenDocument, sheet: PartName): PartName[] {
  const kept = reachedWithout(doc, sheet);
  const out: PartName[] = [sheet];
  const seen = new Set([partKey(sheet)]);
  for (let q = 0; q < out.length; q++)
    for (const r of relationshipsOf(doc, out[q] ?? null)) {
      if (r.part === null || seen.has(partKey(r.part)) || kept.has(partKey(r.part))) continue;
      seen.add(partKey(r.part));
      out.push(r.part);
    }
  return out;
}

/**
 * The sheet that takes the tab of the one at `at` when it goes: the next visible sheet, else the one before, as
 * Excel does when a sheet is hidden. Its position before the delete.
 */
function nextVisible(model: WorkbookModel, at: number): number {
  const ok = (i: number): boolean => i !== at && model.sheets[i]?.state === "visible";
  for (let i = at + 1; i < model.sheets.length; i++) if (ok(i)) return i;
  for (let i = at - 1; i >= 0; i--) if (ok(i)) return i;
  return at;
}

function activeTab(b: Book): number {
  const views = childElements(b.t, b.t.root).find(
    (k) => localName(tagName(b.t, k)) === "bookViews",
  );
  const view =
    views === undefined
      ? undefined
      : childElements(b.t, views).find((k) => localName(tagName(b.t, k)) === "workbookView");
  return Number(view === undefined ? 0 : (attr(b.t, view, (n) => n === "activeTab")?.value ?? 0));
}

/** tabSelected on the first sheet view of the sheet that takes the active tab, or null when it holds it already. */
function selected(doc: OpenDocument, sheet: SheetModel | undefined): PartEdit | null {
  if (sheet?.part == null) return null;
  const t = tokensOf(doc, sheet.part);
  const views = childNamed(t, t.root, "sheetViews");
  const view = views === undefined ? undefined : childNamed(t, views, "sheetView");
  if (view === undefined || attrAt(t, view, "tabSelected")?.value === "1") return null;
  return { part: sheet.part, text: spliceXml(t.source, [attrSplice(t, view, "tabSelected", "1")]) };
}

/** The workbook part without the sheet, the rest renumbered; its relationship; the content types of what goes; the
 * active tab handed on. */
export function deletedBook(
  doc: OpenDocument,
  model: WorkbookModel,
  key: SheetKey,
  gone: readonly PartName[],
): PartEdit[] {
  const b = bookOf(doc, model);
  const at = position(model, key);
  const el = b.sheets[at];
  const rid = el === undefined ? null : attr(b.t, el, (n) => n.endsWith(":id"));
  if (el === undefined || rid === null) throw new RangeError(`no <sheet> for sheet ${String(key)}`);
  const heir = nextVisible(model, at);
  const moved = (k: number): number => (k > at ? k - 1 : k);
  const splices: XmlSplice[] = [
    { ...elementRange(b.t, el), text: "" },
    ...positionSplices(b.t, (k) => moved(k === at ? heir : k)),
  ];
  const edits: PartEdit[] = [{ part: model.part, text: spliceXml(b.t.source, splices) }];
  const relsName = relationshipsPartOf(model.part);
  const rels = packagePart(doc, relsName)?.xml?.tokens;
  if (rels !== undefined)
    edits.push({ part: relsName, text: without(rels, "Id", (v) => v === rid.value) });
  const types = packagePart(doc, CONTENT_TYPES_PART)?.xml?.tokens;
  const keys = new Set(gone.map((p) => p.toLowerCase()));
  if (types !== undefined)
    edits.push({
      part: CONTENT_TYPES_PART,
      text: without(types, "PartName", (v) => keys.has(v.toLowerCase())),
    });
  const app = titles(
    doc,
    model,
    model.sheets.filter((s) => s.key !== key),
  );
  if (app !== null) edits.push(app);
  const tab = activeTab(b) === at ? selected(doc, model.sheets[heir]) : null;
  if (tab !== null) edits.push(tab);
  return edits;
}
