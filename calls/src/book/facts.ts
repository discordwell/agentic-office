// What is known of a workbook beside its cells: its sheets, what they are protected by, its pivots and links, and what
// `change` refuses in it.
import { partXml, relationshipsOf } from "@agentic-office/service/core";
import { freeCells } from "@agentic-office/service/core/sheet-ops";
import type { SheetModel } from "@agentic-office/service/core/sml";
import { attributesOf, childElements, localName, tagName, type XmlTokens } from "@agentic-office/service/core/xml";
import type { Area, PartName } from "@agentic-office/types";
import { holdsMacros, isSigned } from "../kept.ts";
import { addressOf, cellSaid, cellsSaid } from "./address.ts";
import type { Book } from "./open.ts";
import type { BookFacts, BookSheet } from "./types.ts";

const STATES = { visible: "shown", hidden: "hidden", veryHidden: "very hidden" } as const;

const xmlOf = ({ doc }: Book, part: PartName | null): XmlTokens | null => {
  const read = part === null ? undefined : partXml(doc, part);
  return read?.ok === true ? read.xml.tokens : null;
};
const childOf = (t: XmlTokens | null, parent: number | undefined, name: string): number | undefined =>
  t === null || parent === undefined ? undefined : childElements(t, parent).find((k) => localName(tagName(t, k)) === name);
const attrOf = (t: XmlTokens | null, el: number | undefined, name: string): string | undefined =>
  t === null || el === undefined ? undefined : attributesOf(t, el).find((a) => a.name === name)?.raw;
const isOn = (value: string | undefined): boolean => value === "1" || value === "true";

export function sheetSaid(book: Book, sheet: SheetModel, said: readonly string[]): BookSheet {
  const { frozen, used } = sheet;
  const t = sheet.protected ? xmlOf(book, sheet.part) : null;
  const lock = childOf(t, t?.root, "sheetProtection");
  const password = ["password", "hashValue"].some((a) => (attrOf(t, lock, a) ?? "") !== "");
  return {
    name: sheet.name,
    state: STATES[sheet.state],
    cells: used === null ? null : cellsSaid(used),
    frozen: frozen === null || frozen.rows + frozen.cols === 0 ? null : cellSaid(frozen.rows + 1, frozen.cols + 1),
    protected: sheet.protected ? { password, free: freeCells(book.model, sheet).map(cellsSaid) } : null,
    said,
  };
}

function pivotsOf(book: Book): BookFacts["pivots"] {
  const { doc, model } = book;
  const nameOf = (key: SheetModel["key"] | null): string => model.sheets.find((s) => s.key === key)?.name ?? "";
  return model.kept.flatMap((k) => {
    const [at] = k.occupies;
    if (k.kind !== "pivot_table" || at === undefined) return [];
    const t = xmlOf(book, k.part);
    const [source] = k.reads;
    const cache = xmlOf(book, relationshipsOf(doc, k.part).find((r) => r.type.endsWith("/pivotCacheDefinition"))?.part ?? null);
    const counts = source === undefined ? null : addressOf(nameOf(source.sheet), cellsSaid(source.range));
    return [{ name: attrOf(t, t?.root, "name") ?? "", sheet: nameOf(at.sheet), cells: cellsSaid(at.range), counts, older: isOn(attrOf(cache, cache?.root, "refreshOnLoad")) }];
  });
}

/** What `change` refuses in the workbook, whatever the edit's words. */
function refusesOf(book: Book): BookFacts["refuses"] {
  const { model } = book;
  if (model.strict)
    return [{ code: "strict_workbook", cells: null, said: "The workbook is a Strict one, which ao reads and does not write: saved in Excel as an ordinary .xlsx it is written." }];
  const locked = isLocked(book) ? [{ code: "protected_workbook", cells: null, said: "Protect Workbook is on: no sheet is added, renamed, moved or taken out until it is turned off in Excel." }] : [];
  const sheets = model.sheets.flatMap((s) => {
    if (s.kind !== "worksheet") return [{ code: "read_only_sheet", cells: s.name, said: `${s.name} is a ${s.kind.replace("sheet", " sheet")}, which holds no cells to write.` }];
    if (!s.protected) return [];
    const free = freeCells(model, s).length > 0;
    return [{ code: "protected_sheet", cells: s.name, said: `${s.name} is protected: ${free ? "only the values of the cells its owner left open are written" : "its owner left no cell open"}. Turn Protect Sheet off in Excel to write the rest.` }];
  });
  return [...locked, ...sheets];
}

/** Protect Workbook is on for its sheets. */
export function isLocked(book: Book): boolean {
  const t = xmlOf(book, book.model.part);
  return isOn(attrOf(t, childOf(t, t?.root, "workbookProtection"), "lockStructure"));
}

export function factsOf(book: Book): BookFacts {
  const { doc, model } = book;
  const hidden = (kind: string): boolean => model.hidden.some((h) => h.kind === kind);
  return {
    macros: holdsMacros(doc),
    signed: isSigned(doc),
    locked: isLocked(book),
    links: model.hidden.flatMap((h) => (h.kind === "external_link" ? [h.target] : [])),
    pivots: pivotsOf(book),
    refuses: refusesOf(book),
  };
}
