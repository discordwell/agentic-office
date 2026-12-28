// What a workbook still holds that a person would want to know before it leaves the house: comments, sheets, rows and
// columns that do not show, places nobody has filled in, and what other files gave it.
import type { OpenDocument } from "@agentic-office/contracts";
import { decodeAttribute, decodeText, packageParts, partXml, relationshipsOf } from "@agentic-office/service/core";
import { shownText } from "@agentic-office/service/core/regions";
import type { SheetModel, WorkbookModel } from "@agentic-office/service/core/sml";
import { columnLetters, type PartName } from "@agentic-office/types";
import { addressOf, cellSaid } from "../book/address.ts";
import { commentsOn } from "../book/cells.ts";
import { factsOf } from "../book/facts.ts";
import type { Book } from "../book/open.ts";
import type { BookFacts } from "../book/types.ts";
import { openIn, openingsHeld } from "./marks.ts";
import { counted, insideHeld, leftHeld, LOCAL, nameHeld, pathsHeld, propertiesHeld, short, type LineAt } from "./office.ts";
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

const textOf = (sheet: SheetModel, model: WorkbookModel, of: (row: number, col: number) => boolean): string =>
  short(sheet.cells.rowNumbers().flatMap((row) => sheet.cells.row(row).filter((c) => of(row, c.at.col)).map((c) => shownText(c, model).shown)).filter((t) => t.trim() !== "").join(" | "));

/** Sheets that do not show; and rows and columns that do not and hold something. */
export function hiddenIn(model: WorkbookModel): Extract<Held, { kind: "hidden" }>[] {
  return model.sheets.flatMap((sheet): Extract<Held, { kind: "hidden" }>[] => {
    if (sheet.state !== "visible") {
      const very = sheet.state === "veryHidden" ? ", and Excel does not list it" : "";
      return [{ kind: "hidden", what: "sheet", text: sheet.name, count: 1, lines: [sheet.name], said: `The sheet "${sheet.name}" is hidden${very}.` }];
    }
    const span = (what: "rows" | "columns", [from, to]: readonly [number, number]): Extract<Held, { kind: "hidden" }>[] => {
      const text = textOf(sheet, model, (row, col) => (what === "rows" ? row >= from && row <= to : col >= from && col <= to));
      const cells = what === "rows" ? `${from}:${to}` : `${columnLetters(from)}:${columnLetters(to)}`;
      const n = to - from + 1;
      return text === "" ? [] : [{ kind: "hidden", what, text, cells, count: n, lines: [addressOf(sheet.name, cells)], said: `${counted(n, what === "rows" ? "row" : "column")} of "${sheet.name}" ${n === 1 ? "is" : "are"} hidden (${cells}): "${text}".` }];
    };
    const held = new Set(sheet.cells.rowNumbers());
    const rows = [...sheet.rows].flatMap(([n, p]) => (p.hidden && held.has(n) ? [n] : [])).toSorted((a, b) => a - b);
    const most = sheet.used?.right ?? 0;
    const cols = [...sheet.cols].flatMap(([n, p]) => (p.hidden && n <= most ? [n] : [])).toSorted((a, b) => a - b);
    return [...runs(rows).flatMap((r) => span("rows", r)), ...runs(cols).flatMap((r) => span("columns", r))];
  });
}

const xmlOf = (doc: OpenDocument, part: PartName): string => {
  const read = partXml(doc, part);
  return read?.ok === true ? read.xml.text : "";
};

/** The people whom the workbook lists for their comments, whether these still stand or not. */
function peopleOf(doc: OpenDocument): string[] {
  const all = packageParts(doc).flatMap(({ name }) => {
    if (/\/persons\//u.test(name)) return [...xmlOf(doc, name).matchAll(/\bdisplayName="([^"]*)"/gu)].map((m) => m[1] ?? "");
    return /\/comments\d*\.xml$/u.test(name) ? [...xmlOf(doc, name).matchAll(/<(?:\w+:)?author>([^<]*)</gu)].map((m) => m[1] ?? "") : [];
  });
  return [...new Set(all.map((x) => x.trim()).filter((x) => x !== "" && !x.startsWith("tc=")))];
}

const SI = /<((?:\w+:)?)si\b[^>]*?(?:\/>|>(.*?)<\/\1si>)/gsu;
/** The strings that no cell holds any more, in the list where a workbook keeps the words of its cells: each with its place in the list's text. */
export function stringsLeft(doc: OpenDocument): { readonly part: PartName; readonly from: number; readonly to: number; readonly text: string }[] {
  const part = packageParts(doc).find((p) => /\/sharedStrings\.xml$/iu.test(p.name))?.name;
  if (part === undefined) return [];
  const used = new Set(packageParts(doc).flatMap(({ name }) => (/\/(?:work|macro|dialog)sheets\//iu.test(name) ? [...xmlOf(doc, name).matchAll(/<(?:\w+:)?c\b[^>]*\bt="s"[^>]*>\s*(?:<(?:\w+:)?f\b[^>]*(?:\/>|>[^<]*<\/(?:\w+:)?f>)\s*)?<(?:\w+:)?v>\s*(\d+)/gu)].map((m) => Number(m[1])) : [])));
  return [...xmlOf(doc, part).matchAll(SI)].flatMap((m, at) => {
    const text = decodeText((m[2] ?? "").replace(/<(?:\w+:)?rPh\b.*?<\/(?:\w+:)?rPh>/gsu, "").replace(/<[^>]*>/gu, ""));
    return used.has(at) || text.trim() === "" ? [] : [{ part, from: m.index, to: m.index + m[0].length, text }];
  });
}

interface PivotCopy {
  /** The part with the fields and their values, and the one with the rows. */
  readonly parts: readonly PartName[];
  readonly tables: readonly BookFacts["pivots"][number][];
  /** The rows are another file's. */
  readonly outside: boolean;
  /** The words in it that no cell shows, or all where the rows are another file's. */
  readonly words: readonly string[];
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
  return [...Map.groupBy(tables, (t) => t.cache)].map(([cache, all]) => {
    const parts = [cache, ...relationshipsOf(doc, cache).flatMap((r) => (r.part === null ? [] : [r.part]))];
    const xml = xmlOf(doc, cache);
    const outside = /<(?:\w+:)?cacheSource\b[^>]*\btype="(?:external|scenario)"|<(?:\w+:)?worksheetSource\b[^>]*\br:id=/u.test(xml);
    // The names of its own groups, "Jan" or "<5/1/2027", are nobody's words.
    const kept = parts.map((p) => xmlOf(doc, p).replace(/<(?:\w+:)?fieldGroup\b.*?<\/(?:\w+:)?fieldGroup>/gsu, "")).join("");
    const words = [...new Set([...kept.matchAll(/<(?:\w+:)?s\b[^>]*?\bv="([^"]*)"/gu)].map((m) => decodeAttribute(m[1] ?? "").trim()))].filter((w) => w !== "" && !TAKEN_OUT.test(w) && (outside || !cells.has(w.toLowerCase())));
    return { parts, tables: all.map((t) => t.fact), outside, words };
  });
}

function pivotsHeld(book: Book): Held[] {
  return pivotCopies(book).flatMap(({ parts, tables, outside, words }): Held[] => {
    if (words.length === 0 && !(outside && parts.length > 1)) return [];
    const text = short(words.join(" | "));
    const names = tables.map((t) => `"${t.name}"`).join(", ");
    const it = tables.length === 1 ? `The pivot table ${names} keeps` : `The pivot tables ${names} keep`;
    return [{ kind: "left_in_file", text, in: "a pivot table", count: outside ? 1 : words.length, lines: tables.map((t) => addressOf(t.sheet, t.cells)), said: `${it} ${outside ? "the rows of another file that it counted" : "words that no cell holds any more"}${text === "" ? "" : `: "${text}"`}.` }];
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
  const strings = stringsLeft(doc);
  const text = short(strings.map((x) => x.text).join(" | "));
  return [
    ...comments,
    ...openingsHeld(open),
    ...hiddenIn(model),
    ...propertiesHeld(doc),
    ...peopleOf(doc).filter((name) => !known.has(name)).map((name) => nameHeld(name, "person", "in its list of people who commented")),
    ...pathsHeld(doc, lineAt).filter((h) => h.as !== "other" || !fetched.has(h.path)),
    ...given,
    ...(strings.length === 0 ? [] : [{ kind: "left_in_file" as const, text, in: "its list of strings", count: strings.length, lines: [], said: `Its list of strings keeps ${counted(strings.length, "text")} that no cell holds any more: "${text}".` }]),
    ...pivotsHeld(book),
    ...historyHeld(doc),
    ...insideHeld(doc, lineAt),
    ...leftHeld(doc, lineAt),
  ];
}
