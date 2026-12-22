// What Excel stops at or repairs in a workbook whose parts all parse: a list a part holds twice or out of its place, an id
// or a name used for two things, an attribute that names no relationship, a relationship whose part is not there, a part
// of no type. Asked of the parts a save wrote (written-parts.ts), and of a sheet's rows and cells nothing, which the
// draft's own check reads (checks/sheet-package.ts), so that a large book costs little.
import type { OpenDocument } from "@agentic-office/contracts";
import { attribute, attributesOf, childElements, isElement, localName, namespaceOf, prefixOf, resolvePrefix, tagName, tokenAt } from "../xml/access.ts";
import type { XmlTokens } from "../xml/tokenize.ts";
import { contentTypeOf, parseContentTypes, type ContentTypes } from "./content-types.ts";
import { packageParts, partXml } from "./package.ts";
import { itemNameOf, partKey, partNameOf, relationshipsPartOf, relationshipsSource } from "./part-name.ts";
import { parseRelationships } from "./relationships.ts";

/** An archive's parts by entry name, "xl/workbook.xml". */
export interface HeldParts {
  readonly names: readonly string[];
  /** Null for an entry that is not there or does not parse. */
  tokens(name: string): XmlTokens | null;
}
export interface Stop {
  /** The entry's name. */
  readonly name: string;
  readonly detail: string;
}

const MAIN = "http://schemas.openxmlformats.org/spreadsheetml/2006/main";
const REL = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
const TYPES = "[Content_Types].xml";
const TABLE = "application/vnd.openxmlformats-officedocument.spreadsheetml.table+xml";

/** The children of a part's root in the order its schema gives them (ECMA-376 Part 1, clause 18), each once but the marked. */
const ORDER: Readonly<Record<string, readonly string[]>> = {
  worksheet:
    "sheetPr dimension sheetViews sheetFormatPr cols* sheetData sheetCalcPr sheetProtection protectedRanges scenarios autoFilter sortState dataConsolidate customSheetViews mergeCells phoneticPr conditionalFormatting* dataValidations hyperlinks printOptions pageMargins pageSetup headerFooter rowBreaks colBreaks customProperties cellWatches ignoredErrors smartTags drawing legacyDrawing legacyDrawingHF drawingHF picture oleObjects controls webPublishItems tableParts extLst".split(" "),
  workbook:
    "fileVersion fileSharing workbookPr workbookProtection bookViews sheets functionGroups externalReferences definedNames calcPr oleSize customWorkbookViews pivotCaches smartTagPr smartTagTypes webPublishing fileRecoveryPr* webPublishObjects extLst".split(" "),
  styleSheet: "numFmts fonts fills borders cellStyleXfs cellXfs cellStyles dxfs tableStyles colors extLst".split(" "),
  table: "autoFilter sortState tableColumns tableStyleInfo extLst".split(" "),
  comments: "authors commentList extLst".split(" "),
};

/** The first of `values` that comes a second time, letter case aside; undefined for none. */
function twice(values: readonly (string | undefined)[]): string | undefined {
  const seen = new Set<string>();
  return values.find((v) => v !== undefined && (seen.has(v.toLowerCase()) || !seen.add(v.toLowerCase())));
}

/** The root's children of its own namespace, by local name. */
function own(t: XmlTokens, parent: number, local?: string): number[] {
  const ns = namespaceOf(t, parent);
  return childElements(t, parent).filter((i) => (local === undefined || localName(tagName(t, i)) === local) && namespaceOf(t, i) === ns);
}

/** The items of a list of the root's. */
const listed = (t: XmlTokens, list: string, item: string): number[] => own(t, t.root, list).flatMap((l) => own(t, l, item));

/** A list the root holds twice, or behind one that comes after it. */
function* misplaced(t: XmlTokens): Generator<string> {
  const order = ORDER[localName(tagName(t, t.root))];
  if (order === undefined || namespaceOf(t, t.root) !== MAIN) return;
  const seen = new Set<string>();
  let last = -1;
  for (const i of own(t, t.root)) {
    const name = localName(tagName(t, i));
    const many = order.indexOf(`${name}*`);
    const at = many === -1 ? order.indexOf(name) : many;
    if (at === -1) continue;
    if (many === -1 && seen.has(name)) yield `it holds <${name}> twice`;
    else if (at < last) yield `<${name}> stands after <${order[last]?.replace("*", "") ?? ""}>`;
    seen.add(name);
    last = Math.max(last, at);
  }
}

/** An attribute of the relationships' namespace whose value is no relationship of the part. */
function* unrelated(name: string, t: XmlTokens, held: HeldParts): Generator<string> {
  const data = childElements(t, t.root).find((i) => localName(tagName(t, i)) === "sheetData");
  const [from, to] = data === undefined ? [t.source.length, t.source.length] : [t.start[data] ?? 0, t.start[t.pair[data] ?? data] ?? 0];
  const outside = [t.source.slice(0, from), t.source.slice(to)];
  const prefixes = new Set(outside.flatMap((x) => [...x.matchAll(/xmlns:([\w.-]+)\s*=\s*["']([^"']*)["']/gu)]).flatMap((m) => (m[2] === REL ? [m[1] ?? ""] : [])));
  if (prefixes.size === 0) return;
  const named = new RegExp(`\\b(?:${[...prefixes].map((p) => p.replace(/[.-]/gu, "\\$&")).join("|")}):\\w+\\s*=\\s*["']([^"']+)["']`, "gu");
  if (!outside.some((x) => named.test(x))) return;
  named.lastIndex = 0;
  const rels = held.tokens(relationshipsPartOf(partNameOf(name)).slice(1));
  const read = rels === null ? null : parseRelationships(rels, null);
  const ids = new Set(read?.ok === true ? read.relationships.map((r) => r.id) : []);
  for (const [k, x] of outside.entries())
    for (const m of x.matchAll(named)) {
      const id = m[1] ?? "";
      if (!ids.has(id) && isRelated(t, (k === 0 ? 0 : to) + m.index, id)) yield `${m[0]} names no relationship of the part`;
    }
}

/** Whether the character `at` stands in a tag with an attribute of the relationships' namespace and that value. */
function isRelated(t: XmlTokens, at: number, id: string): boolean {
  const i = tokenAt(t, at);
  return isElement(t, i) && attributesOf(t, i).some((a) => a.raw === id && prefixOf(a.name) !== "" && resolvePrefix(t, i, prefixOf(a.name)) === REL);
}

function* tableStops(t: XmlTokens): Generator<string> {
  const columns = listed(t, "tableColumns", "tableColumn");
  const name = twice(columns.map((c) => attribute(t, c, "name")));
  const id = twice(columns.map((c) => attribute(t, c, "id")));
  if (name !== undefined) yield `two of its columns are called "${name}"`;
  if (id !== undefined) yield `two of its columns have the id ${id}`;
}

function* workbookStops(t: XmlTokens): Generator<string> {
  const sheets = listed(t, "sheets", "sheet");
  for (const key of ["name", "sheetId"]) {
    const same = twice(sheets.map((s) => attribute(t, s, key)));
    if (same !== undefined) yield `two sheets have the ${key} "${same}"`;
  }
  const names = listed(t, "definedNames", "definedName").map((n) => [attribute(t, n, "name") ?? "", attribute(t, n, "localSheetId") ?? "", attribute(t, n, "hidden")] as const);
  // Excel itself writes the hidden name of a query's cells, ExternalData_2, twice.
  const same = twice(names.flatMap(([name, sheet, hidden]) => (hidden === "1" ? [] : [`${name} ${sheet}`])));
  if (same !== undefined) yield `the name ${same.split(" ")[0] ?? ""} is given twice`;
  const lost = names.find(([, sheet]) => Number(sheet) >= sheets.length);
  if (lost !== undefined) yield `the name ${lost[0]} is of a sheet the book does not have`;
}

function* noteStops(t: XmlTokens): Generator<string> {
  const cell = twice(listed(t, "commentList", "comment").map((c) => attribute(t, c, "ref")));
  if (cell !== undefined) yield `the cell ${cell} has two notes`;
}

/** A relationship to a part the archive does not hold. */
function* gone(name: string, t: XmlTokens, keys: ReadonlySet<string>): Generator<string> {
  const source = relationshipsSource(partNameOf(name));
  if (source === undefined) return;
  const read = parseRelationships(t, source);
  if (!read.ok) yield read.detail;
  else for (const r of read.relationships) if (r.part !== null && !keys.has(partKey(r.part))) yield `${r.id} names ${r.part}, which the file does not hold`;
}

const typesOf = (t: XmlTokens | null): ContentTypes | null => {
  const read = t === null ? null : parseContentTypes(t);
  return read?.ok === true ? read.types : null;
};

/** A part with two types, or with none but that of any XML. */
function* untyped(t: XmlTokens, names: readonly string[]): Generator<string> {
  const same = twice(childElements(t, t.root).map((i) => attribute(t, i, "PartName") ?? attribute(t, i, "Extension")));
  if (same !== undefined) yield `it gives ${same} a type twice`;
  const types = typesOf(t);
  if (types === null) return;
  for (const name of names) {
    if (name === TYPES || name.endsWith("/")) continue;
    const type = contentTypeOf(types, partNameOf(name));
    if (type === null || (name.startsWith("xl/") && /^(?:application|text)\/xml$/u.test(type))) yield `it gives /${name} no type`;
  }
}

const BY_ROOT: Readonly<Record<string, (t: XmlTokens) => Generator<string>>> = {
  table: tableStops,
  workbook: workbookStops,
  comments: noteStops,
};

/** What is wrong in the part by itself: its lists, and the ids and names it gives. */
function* listStops(t: XmlTokens): Generator<string> {
  yield* misplaced(t);
  if (namespaceOf(t, t.root) === MAIN) yield* BY_ROOT[localName(tagName(t, t.root))]?.(t) ?? [];
}

/** What Excel stops at in one part, its tokens at hand. */
export function* partStops(name: string, t: XmlTokens, held: HeldParts): Generator<string> {
  if (name === TYPES) return yield* untyped(t, held.names);
  if (name.endsWith(".rels")) return yield* gone(name, t, new Set(held.names.map((n) => partKey(partNameOf(n)))));
  yield* listStops(t);
  yield* unrelated(name, t, held);
}

/** Two tables of the book with one id or name, or a table called as a name of the workbook. */
export function* tablesAlike(held: HeldParts): Generator<Stop> {
  const types = typesOf(held.tokens(TYPES));
  if (types === null) return;
  const names = new Set<string>();
  const ids = new Set<string>();
  const tables = held.names.filter((n) => contentTypeOf(types, partNameOf(n)) === TABLE);
  const book = tables.length === 0 ? null : held.tokens("xl/workbook.xml");
  const given = new Set(book === null ? [] : listed(book, "definedNames", "definedName").map((n) => (attribute(book, n, "name") ?? "").toLowerCase()));
  for (const name of tables) {
    const t = held.tokens(name);
    if (t === null) continue;
    const called = (attribute(t, t.root, "displayName") ?? "").toLowerCase();
    const id = attribute(t, t.root, "id") ?? "";
    if (names.has(called)) yield { name, detail: `another table is called ${called}` };
    if (given.has(called)) yield { name, detail: `a name of the workbook is ${called} too` };
    if (ids.has(id)) yield { name, detail: `another table has the id ${id}` };
    names.add(called);
    ids.add(id);
  }
}

/** What Excel repairs in the workbook as it stands: lists twice or out of place, ids and names used for two things. */
export function repairedLists(doc: OpenDocument): Stop[] {
  const tokens = (name: string): XmlTokens | null => {
    const read = partXml(doc, `/${name}`);
    return read?.ok === true ? read.xml.tokens : null;
  };
  const held: HeldParts = { names: packageParts(doc).map((p) => itemNameOf(p.name)), tokens };
  const inside = held.names.flatMap((name) => {
    const t = tokens(name);
    return t === null ? [] : [...listStops(t)].map((detail) => ({ name, detail }));
  });
  return [...inside, ...tablesAlike(held)];
}
