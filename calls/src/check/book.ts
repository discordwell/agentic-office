// What a workbook still holds that a person would want to know before it leaves the house: comments, sheets, rows and
// columns that do not show, places nobody has filled in, and what other files gave it.
import type { OpenDocument } from "@agentic-office/contracts";
import { attributesOf, childElements, decodeAttribute, decodeText, elementRange, localName, mainDocumentPart, packageParts, partXml, relationshipsOf, tagName, textContent, type XmlTokens } from "@agentic-office/service/core";
import { shownText } from "@agentic-office/service/core/regions";
import type { CellModel, LineProps, SheetModel, WorkbookModel } from "@agentic-office/service/core/sml";
import { columnLetters, type PartName } from "@agentic-office/types";
import { addressOf, cellSaid } from "../book/address.ts";
import { commentsOn } from "../book/cells.ts";
import { factsOf } from "../book/facts.ts";
import type { Book } from "../book/open.ts";
import type { BookFacts } from "../book/types.ts";
import { cellsAt, sheetPartOf, type HintAt } from "../hints.ts";
import { openIn, openingsHeld } from "./marks.ts";
import { counted, hintsHeld, insideHeld, leftHeld, LOCAL, nameHeld, pathsHeld, propertiesHeld, short, type LineAt } from "./office.ts";
import type { Held } from "./types.ts";

function commentsHeld(model: WorkbookModel): Held[] {
  return model.sheets.flatMap((sheet) =>
    [...commentsOn(sheet)].flatMap(([cell, [first, ...answers]]): Held[] => {
      if (first === undefined) return [];
      const line = addressOf(sheet.name, cell);
      const more = answers.length === 0 ? "" : `, with ${counted(answers.length, "answer")}`;
      const who = first.author === "" ? "nobody named" : first.author;
      return [{ kind: "comment", author: first.author, date: first.date, text: first.text, settled: false, answers: answers.map((a) => ({ author: a.author, date: a.date, text: a.text })), count: 1, lines: [line], said: `A comment by ${who} is on ${line}${more}: "${short(first.text)}".` }];
    }),
  );
}

/** Numbers that follow one another, as runs. */
function runs(numbers: readonly number[]): (readonly [number, number])[] {
  const out: [number, number][] = [];
  for (const n of numbers) {
    const last = out.at(-1);
    if (last !== undefined && last[1] === n - 1) last[1] = n;
    else out.push([n, n]);
  }
  return out;
}

/** Less than this, of a letter's width or in points, shows nothing. */
const LEAST = 0.5;
/** Whether a row or a column does not show: hidden, or of next to no height or width. */
const isUnseen = (p: LineProps | undefined): boolean => p !== undefined && (p.hidden || (p.size !== null && p.size < LEAST));
/** The first cells of merged ones that reach out of hidden rows and columns: their words show in the others. */
export function shownByMerge(sheet: SheetModel): (row: number, col: number) => boolean {
  const some = (from: number, to: number, of: ReadonlyMap<number, LineProps>): boolean => Array.from({ length: Math.min(to - from + 1, 1000) }, (_, k) => from + k).some((n) => !isUnseen(of.get(n)));
  const out = new Set(sheet.merges.filter((m) => some(m.top, m.bottom, sheet.rows) && some(m.left, m.right, sheet.cols)).map((m) => `${m.top} ${m.left}`));
  return (row, col) => out.has(`${row} ${col}`);
}

const textOf = (sheet: SheetModel, model: WorkbookModel, of: (row: number, col: number) => boolean): string =>
  short(sheet.cells.rowNumbers().flatMap((row) => sheet.cells.row(row).filter((c) => of(row, c.at.col)).map((c) => shownText(c, model).shown)).filter((t) => t.trim() !== "").join(" | "));

/** Sheets that do not show; and rows and columns that do not and hold something. */
export function hiddenIn(model: WorkbookModel): Extract<Held, { kind: "hidden" }>[] {
  return model.sheets.flatMap((sheet): Extract<Held, { kind: "hidden" }>[] => {
    if (sheet.state !== "visible") {
      const very = sheet.state === "veryHidden" ? ", and Excel does not list it" : "";
      return [{ kind: "hidden", what: "sheet", text: sheet.name, count: 1, lines: [sheet.name], said: `The sheet "${sheet.name}" is hidden${very}.` }];
    }
    const shows = shownByMerge(sheet);
    const span = (what: "rows" | "columns", [from, to]: readonly [number, number]): Extract<Held, { kind: "hidden" }>[] => {
      const text = textOf(sheet, model, (row, col) => !shows(row, col) && (what === "rows" ? row >= from && row <= to : col >= from && col <= to));
      const cells = what === "rows" ? `${from}:${to}` : `${columnLetters(from)}:${columnLetters(to)}`;
      const n = to - from + 1;
      return text === "" ? [] : [{ kind: "hidden", what, text, cells, count: n, lines: [addressOf(sheet.name, cells)], said: `${counted(n, what === "rows" ? "row" : "column")} of "${sheet.name}" ${n === 1 ? "is" : "are"} hidden (${cells}): "${text}".` }];
    };
    const held = new Set(sheet.cells.rowNumbers());
    const rows = [...sheet.rows].flatMap(([n, p]) => (isUnseen(p) && held.has(n) ? [n] : [])).toSorted((a, b) => a - b);
    const most = sheet.used?.right ?? 0;
    const cols = [...sheet.cols].flatMap(([n, p]) => (isUnseen(p) && n <= most ? [n] : [])).toSorted((a, b) => a - b);
    return [...runs(rows).flatMap((r) => span("rows", r)), ...runs(cols).flatMap((r) => span("columns", r))];
  });
}

const xmlOf = (doc: OpenDocument, part: PartName): string => {
  const read = partXml(doc, part);
  return read?.ok === true ? read.xml.text : "";
};

/** The name of a view that Excel keeps for each person who shares a workbook. */
export const OWN_VIEW: RegExp = / - Personal View$/u;
/** Where a workbook names people beside its comments, by the part and the attribute. */
export const NAMED: readonly (readonly [part: RegExp, element: string, attribute: string])[] = [
  [/\/pivotCacheDefinition\d*\.xml$/u, "pivotCacheDefinition", "refreshedBy"],
  [/\/workbook\d*\.xml$/u, "fileSharing", "userName"],
  [/\/(?:work|chart|dialog)sheets\/[^/]+\.xml$/u, "scenario", "user"],
];

/** The people whom the workbook names: in its lists of who commented, as who refreshed a pivot table or made a scenario, by a view of their own. */
function peopleOf(doc: OpenDocument): string[] {
  const all = packageParts(doc).flatMap(({ name, xml }) => {
    if (xml === null || name.endsWith(".rels")) return [];
    const values = (element: string, attribute: string): string[] => [...xml.text.matchAll(new RegExp(`<(?:\\w+:)?${element}\\b[^>]*?\\b${attribute}="([^"]*)"`, "gu"))].map((m) => decodeAttribute(m[1] ?? ""));
    if (/\/persons\//u.test(name)) return values("person", "displayName");
    if (/\/comments\d*\.xml$/u.test(name)) return [...xml.text.matchAll(/<(?:\w+:)?author>([^<]*)</gu)].map((m) => decodeText(m[1] ?? ""));
    const views = /\/workbook\d*\.xml$/u.test(name) ? values("customWorkbookView", "name").filter((v) => OWN_VIEW.test(v)).map((v) => v.replace(OWN_VIEW, "")) : [];
    return [...views, ...NAMED.flatMap(([part, element, attribute]) => (part.test(name) ? values(element, attribute) : []))];
  });
  return [...new Set(all.map((x) => x.trim()).filter((x) => x !== "" && !x.startsWith("tc=")))];
}

/** The strings that no cell holds any more, in the list where a workbook keeps the words of its cells: each with its place in the list's text. */
export function stringsLeft({ doc, model }: Pick<Book, "doc" | "model">): { readonly part: PartName; readonly from: number; readonly to: number; readonly text: string }[] {
  const main = relationshipsOf(doc, mainDocumentPart(doc)).find((r) => /\/sharedStrings$/u.test(r.type))?.part ?? null;
  const read = main === null ? undefined : partXml(doc, main);
  if (main === null || read?.ok !== true) return [];
  const used = new Set<number>();
  for (const { part } of model.sheets) {
    const sheet = part === null ? undefined : partXml(doc, part);
    // A sheet that does not read may hold any of them.
    if (sheet?.ok !== true) return [];
    const s = sheet.xml.tokens;
    for (const data of kidsOf(s, s.root, "sheetData"))
      for (const row of kidsOf(s, data, "row"))
        for (const c of kidsOf(s, row, "c"))
          if (attrOf(s, c, "t") === "s") for (const v of kidsOf(s, c, "v")) used.add(Number(textContent(s, v).trim()));
  }
  const t = read.xml.tokens;
  return kidsOf(t, t.root, "si").flatMap((si, at) => {
    const text = [si, ...kidsOf(t, si, "r")].flatMap((el) => kidsOf(t, el, "t").map((x) => textContent(t, x))).join("");
    return used.has(at) || text.trim() === "" ? [] : [{ part: main, ...elementRange(t, si), text }];
  });
}
const kidsOf = (t: XmlTokens, el: number, name: string): number[] => childElements(t, el).filter((k) => localName(tagName(t, k)) === name);
const attrOf = (t: XmlTokens, el: number, name: string): string | undefined => attributesOf(t, el).find((a) => a.name === name)?.raw;

export interface PivotCopy {
  /** The part with the fields and their values, and the one with the rows. */
  readonly parts: readonly PartName[];
  readonly tables: readonly BookFacts["pivots"][number][];
  /** The rows are another file's. */
  readonly outside: boolean;
  /** The words in it that no cell shows, or all where the rows are another file's. */
  readonly words: readonly string[];
  /** The numbers in its rows that no cell holds; none where the rows are another file's. */
  readonly numbers: readonly string[];
}
/** What stands in the place of a word that was taken out of such a copy. */
const TAKEN_OUT = /^\(\d+\)$/u;

/** The copies that pivot tables keep of the rows they counted. */
export function pivotCopies(book: Book): PivotCopy[] {
  const { doc, model } = book;
  const facts = factsOf(book).pivots;
  const tables = model.kept.filter((k) => k.kind === "pivot_table").flatMap((k, i) => {
    const cache = k.part === null ? null : (relationshipsOf(doc, k.part).find((r) => r.type.endsWith("/pivotCacheDefinition"))?.part ?? null);
    const fact = facts[i];
    return cache === null || fact === undefined ? [] : [{ cache, fact }];
  });
  if (tables.length === 0) return [];
  const cells = new Set(model.sheets.flatMap((s) => s.cells.rowNumbers().flatMap((r) => s.cells.row(r).map((c) => shownText(c, model).shown.trim().toLowerCase()))));
  let held: ReadonlySet<number> | null = null;
  const figures = (): ReadonlySet<number> => (held ??= new Set(model.sheets.flatMap((s) => s.cells.rowNumbers().flatMap((r) => s.cells.row(r).flatMap((c) => numberOf(c))))));
  return [...Map.groupBy(tables, (t) => t.cache)].map(([cache, all]) => {
    const parts = [cache, ...relationshipsOf(doc, cache).flatMap((r) => (r.part === null ? [] : [r.part]))];
    const xml = xmlOf(doc, cache);
    const outside = /<(?:\w+:)?cacheSource\b[^>]*\btype="(?:external|scenario)"|<(?:\w+:)?worksheetSource\b[^>]*\br:id=/u.test(xml);
    // The names of its own groups, "Jan" or "<5/1/2027", are nobody's words.
    const kept = parts.map((p) => xmlOf(doc, p).replace(/<(?:\w+:)?fieldGroup\b.*?<\/(?:\w+:)?fieldGroup>/gsu, "")).join("");
    const words = [...new Set([...kept.matchAll(/<(?:\w+:)?s\b[^>]*?\bv="([^"]*)"/gu)].map((m) => decodeAttribute(m[1] ?? "").trim()))].filter((w) => w !== "" && !TAKEN_OUT.test(w) && (outside || !cells.has(w.toLowerCase())));
    const numbers = outside ? [] : [...new Set(parts.slice(1).flatMap((p) => [...xmlOf(doc, p).matchAll(/<(?:\w+:)?n\b[^>]*?\bv="([^"]*)"/gu)].map((m) => Number(m[1]))))].filter((n) => !figures().has(n)).map(String);
    return { parts, tables: all.map((t) => t.fact), outside, words, numbers };
  });
}

/** The number that a cell holds, typed or worked out. */
const numberOf = ({ input, cached }: CellModel): number[] => [input, cached].flatMap((v) => (v !== null && v.kind === "number" ? [v.n] : []));

function pivotsHeld(book: Book): Held[] {
  return pivotCopies(book).flatMap(({ parts, tables, outside, words, numbers }): Held[] => {
    const left = [...words, ...numbers];
    if (left.length === 0 && !(outside && parts.length > 1)) return [];
    const text = short(left.join(" | "));
    const names = tables.map((t) => `"${t.name}"`).join(", ");
    const it = tables.length === 1 ? `The pivot table ${names} keeps` : `The pivot tables ${names} keep`;
    return [{ kind: "left_in_file", text, in: "a pivot table", count: outside ? 1 : left.length, lines: tables.map((t) => addressOf(t.sheet, t.cells)), said: `${it} ${outside ? "the rows of another file that it counted" : `${numbers.length === 0 ? "words" : words.length === 0 ? "numbers" : "words and numbers"} that no cell holds any more`}${text === "" ? "" : `: "${text}"`}.` }];
  });
}

/** The list of changes of a workbook that people shared, with what its cells held before each. */
function historyHeld(doc: OpenDocument): Held[] {
  const logs = packageParts(doc).filter((p) => /\/revisions\/revisionLog\d*\.xml$/iu.test(p.name)).map((p) => xmlOf(doc, p.name));
  const changes = logs.reduce((n, xml) => n + [...xml.matchAll(/<(?:\w+:)?(?:rcc|rrc|rm|ris|rsnm|rcmt)\b/gu)].length, 0);
  if (changes === 0) return [];
  const heads = packageParts(doc).filter((p) => /\/revisions\/revisionHeaders\.xml$/iu.test(p.name)).map((p) => xmlOf(doc, p.name)).join("");
  const people = [...new Set([...heads.matchAll(/\buserName="([^"]*)"/gu)].map((m) => decodeAttribute(m[1] ?? "")).filter((x) => x !== ""))].join(", ");
  return [{ kind: "left_in_file", text: people, in: "its list of changes", count: changes, lines: [], said: `It keeps a list of ${counted(changes, "change")}${people === "" ? "" : ` by ${people}`}, with what the cells held before.` }];
}

/** Where a connection fetches from, "Data Source=C:\\fees.accdb;…"; null for the workbook's own queries and tables. */
function sourceOf(connection: string): string | null {
  const [, from] = /(?:^|;)\s*(?:data source|dbq|server|url|database)=\s*([^;]+)/iu.exec(connection) ?? [];
  if (/^\$(?:embedded)?workbook\$$/iu.test(from ?? "")) return null;
  return from ?? (LOCAL.test(connection) || connection.includes("://") ? connection : null);
}
const PASSWORD = /(?:^|;)\s*(?:password|pwd)=\s*[^;\s]/iu;

/** What other files gave it: the cells of another workbook that its formulas read, and where it fetches data. */
function givenHeld({ doc }: Book): Held[] {
  const copies = packageParts(doc).flatMap(({ name }): Held[] => {
    const values = /\/externalLinks\/[^/]*\.xml$/u.test(name) ? [...xmlOf(doc, name).matchAll(/<(?:\w+:)?v>([^<]*)</gu)].map((m) => decodeText(m[1] ?? "")) : [];
    const text = short(values.join(" | "));
    return text === "" ? [] : [{ kind: "left_in_file", text, in: name.slice(1), count: 1, lines: [], said: `It keeps cells of another workbook that its formulas read: "${text}".` }];
  });
  const connections = packageParts(doc).flatMap(({ name }) => (/\/connections\.xml$/u.test(name) ? [...xmlOf(doc, name).matchAll(/\b(?:connection|sourceFile|url)="([^"]*)"/gu)].map((m) => decodeAttribute(m[1] ?? "")) : []));
  const sources = Map.groupBy(connections.flatMap((c) => { const path = sourceOf(c)?.trim() ?? ""; return path === "" ? [] : [{ path, open: PASSWORD.test(c) }]; }), (c) => c.path);
  return [...copies, ...[...sources].map(([path, all]): Held => ({ kind: "path", path, as: "data", count: all.length, lines: [], said: `It fetches data from ${path}${all.some((c) => c.open) ? ", and keeps the password for it" : ""}.` }))];
}

/** The cells or, for a drawing, the sheet that a place of a workbook's part is on. */
export function bookPlaceAt({ doc, model }: Book): (h: HintAt) => { readonly sheet: string; readonly cells: string | null } | null {
  const sheets = new Map(model.sheets.flatMap((s) => (s.part === null ? [] : [[s.part, s.name] as const])));
  return (h) => {
    const sheet = sheets.get(sheetPartOf(doc, h.part));
    return sheet === undefined ? null : { sheet, cells: sheets.has(h.part) ? cellsAt(doc, h) : null };
  };
}

export function bookHolds(book: Book): Held[] {
  const { doc, model } = book;
  const sheets = new Map(model.sheets.flatMap((s) => (s.part === null ? [] : [[s.part, s.name] as const])));
  const lineAt: LineAt = (part, offset) => {
    const sheet = sheets.get(part);
    if (sheet === undefined) return null;
    // A link stands on its cell, <hyperlink ref="B5" r:id="rId1"/>.
    const text = xmlOf(doc, part);
    const cell = /\bref="([A-Z]+\d+(?::[A-Z]+\d+)?)"/u.exec(text.slice(text.lastIndexOf("<", offset), text.indexOf(">", offset)))?.[1];
    return cell === undefined ? sheet : addressOf(sheet, cell);
  };
  const comments = commentsHeld(model);
  const known = new Set(comments.flatMap((h) => ("answers" in h ? [h.author, ...h.answers.map((a) => a.author)] : [])));
  const open = model.sheets.flatMap((s) =>
    s.cells.rowNumbers().flatMap((r) => s.cells.row(r).flatMap((c) => (c.input.kind === "text" ? openIn(c.input.s, addressOf(s.name, cellSaid(r, c.at.col))) : []))),
  );
  const given = givenHeld(book);
  const fetched = new Set(given.flatMap((h) => (h.kind === "path" ? [h.path] : [])));
  const strings = stringsLeft(book);
  const text = short(strings.map((x) => x.text).join(" | "));
  return [
    ...comments,
    ...openingsHeld(open),
    ...hiddenIn(model),
    ...hintsHeld(doc, (h) => {
      const at = bookPlaceAt(book)(h);
      return at === null ? null : at.cells === null ? at.sheet : addressOf(at.sheet, at.cells.split(" ")[0] ?? "");
    }),
    ...propertiesHeld(doc),
    ...peopleOf(doc).filter((name) => !known.has(name)).map((name) => nameHeld(name, "person", "beside its cells, as who commented, shared it or refreshed a table")),
    ...pathsHeld(doc, lineAt).filter((h) => h.as !== "other" || !fetched.has(h.path)),
    ...given,
    ...(strings.length === 0 ? [] : [{ kind: "left_in_file" as const, text, in: "its list of strings", count: strings.length, lines: [], said: `Its list of strings keeps ${counted(strings.length, "text")} that no cell holds any more: "${text}".` }]),
    ...pivotsHeld(book),
    ...historyHeld(doc),
    ...insideHeld(doc, lineAt),
    ...leftHeld(doc, lineAt),
  ];
}
