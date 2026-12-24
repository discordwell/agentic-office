// More of what keeps Excel from opening a workbook, each seen in Excel 16 for Mac as book-refused.ts says: a sheet's or
// the styles' lists twice or out of their order, rows out of order and a cell twice, a number of a text or a style past
// the last, merged cells that share cells, a table over merged cells or under the sheet's own filter or with another
// heading than its column's name, names no sheet and no range takes, a text too long, a row past the last, two notes on
// a cell. Excel opens a name written as a cell's, one given twice, and a long typed list of choices.
import type { OpenDocument, SheetStatement } from "@agentic-office/contracts";
import { formatA1, type Area } from "@agentic-office/types";
import { attribute, partXml, relationshipsOf } from "../../core/index.ts";
import { repairedLists } from "../../core/opc/index.ts";
import type { SheetModel, TableModel, WorkbookModel } from "../../core/sml/index.ts";
import { decodeXstring } from "../../core/sml/strings.ts";
import { kids, partsOf, refused } from "./book-refused.ts";
import type { BookRead } from "./book-things.ts";
import { cut, some, type Finding } from "./things.ts";

const a1 = (a: Area): string => formatA1(a, null);
const cellAt = (row: number, col: number): string => a1({ top: row, bottom: row, left: col, right: col });
const homeOf = (s: SheetModel): string => `sheet "${s.name}"`;
const number = (n: number): string => n.toLocaleString("en-US");

/** Lists of a sheet and of the styles that stand twice or behind one that comes after them, and sheets of one name. */
function lists({ doc, model }: BookRead): Finding[] {
  return repairedLists(doc).flatMap(({ name, detail }): Finding[] => {
    const same = /^two sheets have the name "(.*)"$/u.exec(detail)?.[1];
    if (same !== undefined) return [refused(`sheet twice ${same}`, "the workbook", `two of its sheets are called "${same}", capitals aside`, "Give one another name, in the formulas that name it too")];
    const s = model.sheets.find((x) => x.part === `/${name}`);
    const at = s === undefined ? (/^xl\/styles\.xml$/iu.test(name) ? `the cell styles (${name})` : null) : homeOf(s);
    const [, twice] = /^it holds <(\w+)> twice$/u.exec(detail) ?? [];
    const [, late, early] = /^<(\w+)> stands after <(\w+)>$/u.exec(detail) ?? [];
    // ExcelJS writes a sheet's <legacyDrawing> last wherever it has notes, and nobody has told what Excel makes of it.
    if (at === null || late === "legacyDrawing" || (twice === undefined && late === undefined)) return [];
    return [twice === undefined ? refused(`order ${late ?? ""}`, at, `its <${late ?? ""}> stands after its <${early ?? ""}>`, `Write <${late ?? ""}> before <${early ?? ""}>`) : refused(`list twice ${twice}`, at, `it holds <${twice}> twice`, `Make one <${twice}> of the two`)];
  });
}

/** Rows and cells out of their order, and cells that name a text or a style past those the file holds. */
function cells(doc: OpenDocument, m: WorkbookModel, s: SheetModel, all: readonly SheetStatement[]): Finding[] {
  const own = all.filter((x) => "part" in x && x.part === s.part);
  const placed = own.flatMap((x) => (x.kind === "package.cell_order" ? [x.at] : []));
  const read = placed.length === 0 || s.part === null ? undefined : partXml(doc, s.part);
  const text = read?.ok === true ? read.xml.text : "";
  const rows = placed.filter((at) => at.startsWith("row "));
  const twice = placed.filter((at) => !at.startsWith("row ") && [...text.matchAll(new RegExp(`<(?:\\w+:)?c\\s[^>]*?\\br="${at}"`, "gu"))].length > 1);
  const past = (index: "string" | "xf") => own.flatMap((x) => (x.kind === "package.index_out_of_range" && x.index === index ? [x] : []));
  const [texts, styles] = [past("string"), past("xf")];
  const named = (xs: typeof texts, thing: string, held: number): string => `${xs.length === 1 ? "it names" : "they name"} the ${thing} number ${xs[0]?.value ?? 0}${xs.length === 1 ? "" : " and others"}, counted from 0, and the file holds ${number(held)}`;
  const at = (xs: readonly string[]): string => `${homeOf(s)}, ${some(xs)}`;
  return [
    ...(rows.length === 0 ? [] : [refused(`rows ${s.name}`, at(rows), `${rows.length === 1 ? "that row stands" : "those rows stand"} after a row of a higher number, or a second time`, "Write each row once, in the order of their numbers")]),
    ...(twice.length === 0 ? [] : [refused(`cell twice ${s.name}`, at(twice), `the file holds ${twice.length === 1 ? "that cell" : "each of those cells"} twice`, "Take one of the two out")]),
    ...(texts.length === 0 ? [] : [refused(`text past ${s.name}`, at(texts.map((x) => x.at)), named(texts, "text", m.strings.unique), `Write ${texts.length === 1 ? "its text in the cell itself" : "their texts in the cells themselves"}`)]),
    ...(styles.length === 0 ? [] : [refused(`style past ${s.name}`, at(styles.map((x) => x.at)), named(styles, "cell style", m.styles.xfs.length), `Give ${styles.length === 1 ? "it" : "each"} a style that is there`)]),
    ...own.flatMap((x) => (x.kind === "package.merge_overlap" ? [refused(`merges ${x.ranges.join(" ")}`, at(x.ranges), "these merged ranges share cells", "Let one of them end before the other")] : [])).slice(0, 1),
  ];
}

const crosses = (a: Area, b: Area): boolean => a.top <= b.bottom && b.top <= a.bottom && a.left <= b.right && b.left <= a.right;
/** A heading as it is compared: letter case, spaces and how a line's end is written tell none apart for certain. */
const plain = (words: string): string => decodeXstring(words).replace(/\s+/gu, " ").trim().toLowerCase();

function table(s: SheetModel, t: TableModel): Finding[] {
  const at = `${homeOf(s)}, ${a1(t.range)}`;
  const other = !t.header ? [] : t.columns.flatMap((c, k) => {
    const cell = s.cells.get(t.range.top, t.range.left + k);
    return cell?.input.kind !== "text" || cell.formula !== null || plain(cell.input.s) === plain(c.name) ? [] : [{ cell: cellAt(t.range.top, t.range.left + k), says: cell.input.s, name: c.name }];
  });
  const [first] = other;
  const merge = s.merges.find((m) => crosses(m, t.range));
  const filter = s.autoFilter !== null && crosses(s.autoFilter, t.range) ? s.autoFilter : null;
  return [
    ...(first === undefined ? [] : [refused(`heading ${t.name}`, `${homeOf(s)}, ${some(other.map((o) => o.cell))}`, `${first.cell} says "${cut(first.says)}", and the table ${t.name} calls that column "${cut(first.name)}"${other.length > 1 ? `; ${other.length - 1} more of its headings differ` : ""}`, "Give each column in the table's <tableColumns> the name its heading has")]),
    ...(merge === undefined ? [] : [refused(`merged ${t.name}`, at, `the table ${t.name} has merged cells in it, ${a1(merge)}`, "Unmerge them")]),
    ...(filter === null ? [] : [refused(`filter ${t.name}`, at, `the sheet's own filter on ${a1(filter)} lies over the table ${t.name}`, "Take the sheet's <autoFilter> out: the table has filter buttons of its own")]),
  ];
}

/** Excel's own limits: a sheet's name, a cell's text, a sheet's rows. */
const [NAME, TEXT, ROWS] = [31, 32_767, 1_048_576];

function sheet(s: SheetModel): Finding[] {
  const name = decodeXstring(s.name);
  const mark = /[[\]:*?/\\]/u.exec(name)?.[0];
  const why = s.name === "" ? "one of its sheets has no name" : name.length > NAME ? `its name has ${name.length} characters, and Excel takes ${NAME}` : mark === undefined ? null : `its name has a ${mark} in it, which Excel takes in none`;
  const long = s.cells.rowNumbers().flatMap((r) => s.cells.row(r).flatMap((c) => (c.input.kind === "text" && c.input.s.length > TEXT ? [{ cell: cellAt(c.at.row, c.at.col), length: c.input.s.length }] : [])));
  return [
    ...(why === null ? [] : [refused(`sheet ${s.name}`, s.name === "" ? "the workbook" : homeOf(s), why, s.name === "" ? "Give it one" : "Give it another, in the formulas that name it too")]),
    ...(long[0] === undefined ? [] : [refused(`long ${s.name}`, `${homeOf(s)}, ${some(long.map((l) => l.cell))}`, `${long.length === 1 ? "its text has" : "their texts are too long, the first with"} ${number(long[0].length)} characters, and a cell takes ${number(TEXT)}`, "Part it over several cells")]),
    ...((s.used?.bottom ?? 0) <= ROWS ? [] : [refused(`rows past ${s.name}`, homeOf(s), `it has a row ${number(s.used?.bottom ?? 0)}, and a sheet ends at row ${number(ROWS)}`, "Put its rows in several sheets")]),
    ...s.tables.flatMap((t) => table(s, t)),
  ];
}

/** Names with a space or another mark that a formula reads as something else; a hyphen is book-refused.ts's. */
function names(m: WorkbookModel): Finding[] {
  const odd = m.names.filter((n) => n.builtin === null && !n.hidden && !n.name.includes("-") && /[\s+*/^&=<>,;:!"'()[\]{}%#@$|~`]/u.test(n.name)).map((n) => n.name);
  const [is, it] = odd.length === 1 ? ["holds", "it"] : ["hold", "them"];
  return odd.length === 0 ? [] : [refused("name", "the workbook's names", `${some(odd.map((n) => `"${n}"`))} ${is} a space or a sign, which no name may`, `Call ${it} ${some(odd.map((n) => n.replace(/[^\p{L}\p{N}_.\\?]+/gu, "_")))} or the like, in the formulas that name ${it} too`)];
}

/** Cells with two notes. */
const notes = (doc: OpenDocument, m: WorkbookModel): Finding[] =>
  partsOf(doc, /spreadsheetml\.comments\+xml$/u).flatMap(({ name, t }) => {
    const refs = kids(t, t.root, "commentList").flatMap((l) => kids(t, l, "comment")).map((c) => attribute(t, c, "ref") ?? "");
    const twice = [...new Set(refs.filter((x, i) => refs.indexOf(x) !== i))];
    const s = m.sheets.find((x) => x.part !== null && relationshipsOf(doc, x.part).some((r) => r.part === name));
    return s === undefined || twice.length === 0 ? [] : [refused(`two notes ${s.name}`, `${homeOf(s)}, ${some(twice)}`, `${twice.length === 1 ? "the cell has" : "these cells have"} two notes`, "Join their words in one note")];
  });

/** `all`: what checks/sheet-package.ts says of the workbook. */
export function refusedLists(read: BookRead, all: readonly SheetStatement[]): Finding[] {
  const listed = lists(read);
  // The same list twice holds each merged range twice.
  const twice = listed.some((f) => f.key === "refused list twice mergeCells");
  const each = read.model.sheets.flatMap((s) => [...sheet(s), ...cells(read.doc, read.model, s, all)]);
  return [...listed, ...each.filter((f) => !twice || !f.key.startsWith("refused merges")), ...names(read.model), ...notes(read.doc, read.model)];
}
