// What a person does in a window beside typing, as edits a program gives: a list sorted, a sheet hidden or moved, rows
// and columns sized, panes frozen, filter buttons and choices set, a table made or sized, cells copied or moved. Each
// becomes what a save of ao's folder does for the line that asks the same.
import { apart, messagesSaid, type From, type SheetEdit } from "@agentic-office/service/ao/xlsx";
import { shownFormula, translateFormula } from "@agentic-office/service/core/formula";
import { isFilled } from "@agentic-office/service/core/regions";
import type { CellModel, SheetModel, WorkbookModel } from "@agentic-office/service/core/sml";
import { columnLetters, MAX_COLS, MAX_ROWS, type Area, type ValueInput } from "@agentic-office/types";
import { addressOf, cellSaid, cellsSaid, meets, type Place } from "./address.ts";
import type { List } from "./lists.ts";

type Loose = Readonly<Record<string, unknown>>;
const isText = (x: unknown): x is string => typeof x === "string";

/** What the plan of a call lends. */
export interface Host {
  readonly model: WorkbookModel;
  place(address: string): Place;
  list(name: string): List;
  headed(list: List, heading: string): number;
  /** A line put into the sheet's rules. */
  rule(sheet: SheetModel, text: string): void;
  /** The rules for what may be typed on a sheet, each with its line. */
  typing(sheet: SheetModel): readonly { readonly line: string; readonly text: string; readonly at: readonly Area[] }[];
  /** A line written another way, or taken out. */
  line(name: string, text: string): void;
  remove(name: string): void;
  set(sheet: string, row: number, col: number, value: ValueInput, from: From): void;
  /** Marks a cell as written by this edit. */
  takes(sheet: string, row: number, col: number): void;
  push(e: SheetEdit): void;
  from(sheet: string, after: string): From;
  /** Refuses what Protect Sheet keeps from changing: the sizes of its rows and columns, and which are hidden. */
  open(sheet: SheetModel): void;
  /** Refuses what changes the workbook's sheets where Protect Workbook is on. */
  unlocked(): void;
  refuse(code: string, said: string): never;
}

/** Cells copied or moved in one edit, at most: each is an edit of its own. */
const MOST_CELLS = 5000;

/** Reads an edit of a window; false for one of another kind. */
export function windowEdit(e: Loose, h: Host): boolean {
  if (isText(e["sort"])) sort(e["sort"], e["by"], h);
  else if (isText(e["hide"])) hidden(e["hide"], true, h);
  else if (isText(e["show"])) hidden(e["show"], false, h);
  else if (isText(e["moveSheet"])) moveSheet(e["moveSheet"], e["after"], h);
  else if (isText(e["freeze"])) freeze(e["freeze"], h);
  else if ("width" in e && isText(e["of"])) sized(e["of"], "width", e["width"], h);
  else if ("height" in e && isText(e["of"])) sized(e["of"], "height", e["height"], h);
  else if (isText(e["filter"])) filter(e["filter"], e["off"] === true, h);
  else if ("choices" in e && isText(e["of"])) ruled(e["of"], e["choices"] === null ? null : `takes one of: ${choicesSaid(e["choices"], h)}`, e, h);
  else if ("takes" in e && isText(e["of"])) ruled(e["of"], takesSaid(e["takes"], h), e, h);
  else if (isText(e["table"]) && isText(e["over"])) table(e["table"], e["over"], h);
  else if (isText(e["copy"]) && isText(e["to"])) copied(e["copy"], e["to"], h);
  else if (isText(e["move"]) && isText(e["to"])) moved(e["move"], e["to"], h);
  else return false;
  return true;
}

function sort(name: string, by: unknown, h: Host): void {
  const list = h.list(name);
  const all = Array.isArray(by) ? by : [by];
  const keys = (all.length === 0 ? [null] : all).map((b: unknown) => {
    const { heading, descending } = (isText(b) ? { heading: b } : (b ?? {})) as { readonly heading?: unknown; readonly descending?: unknown };
    if (!isText(heading) || (descending !== undefined && typeof descending !== "boolean")) h.refuse("edit_unread", '`by` is headings of the list in turn, each as "Fee" or { heading: "Fee", descending: true }.');
    return { col: h.headed(list, heading), descending: descending === true };
  });
  const { at, first, last, left, right } = list;
  h.push({ kind: "sort", sheet: at.name, op: { op: "sort_rows", sheet: at.key, rows: [first, last], cols: [left, right], by: keys }, from: h.from(at.name, "sorted") });
}

function hidden(name: string, isHidden: boolean, h: Host): void {
  const { sheet, area, whole } = h.place(name);
  if (area === null) {
    h.unlocked();
    return h.push({ kind: "tab", item: isHidden ? { hide: sheet.name } : { unhide: sheet.name }, from: h.from(sheet.name, isHidden ? "hidden" : "shown") });
  }
  h.open(sheet);
  if (whole === null) h.refuse("place_unread", `Whole rows, columns or a sheet are hidden and shown, as ${addressOf(sheet.name, "5:7")}, ${addressOf(sheet.name, "C:D")} or ${sheet.name}.`);
  h.push({ kind: "lines", sheet: sheet.name, axis: whole, spans: [whole === "rows" ? { first: area.top, last: area.bottom } : { first: area.left, last: area.right }], set: { hidden: isHidden }, from: h.from(sheet.name, "lines") });
}

function moveSheet(name: string, after: unknown, h: Host): void {
  h.unlocked();
  if (after !== null && !isText(after)) h.refuse("edit_unread", "`after` is the sheet it goes behind, or null for the first place.");
  const { sheet } = h.place(name);
  h.push({ kind: "tab", item: { move: sheet.name, after: after === null ? "" : h.place(after).sheet.name }, from: h.from(sheet.name, `${sheet.name} moved`) });
}

function freeze(name: string, h: Host): void {
  const { sheet, area } = h.place(name);
  h.push({ kind: "view", sheet: sheet.name, freeze: { rows: area === null ? 0 : area.top - 1, columns: area === null ? 0 : area.left - 1 }, print: null, from: h.from(sheet.name, "frozen") });
}

function sized(name: string, what: "width" | "height", size: unknown, h: Host): void {
  const { sheet, area, whole } = h.place(name);
  const most = what === "width" ? 255 : 409;
  if (size !== "fit" && !(typeof size === "number" && size > 0 && size <= most)) h.refuse("value_unread", `\`${what}\` is ${what === "width" ? "in characters" : "in points"}, up to ${most}, or "fit".`);
  if (area === null || whole !== (what === "width" ? "cols" : "rows"))
    h.refuse("place_unread", `\`of\` names whole ${what === "width" ? `columns, as ${addressOf(sheet.name, "B:D")}` : `rows, as ${addressOf(sheet.name, "5:7")}`}.`);
  h.open(sheet);
  const from = h.from(sheet.name, what);
  // Excel shows a hidden row or column that is given a size.
  const [axis, first, last] = what === "width" ? (["cols", area.left, area.right] as const) : (["rows", area.top, area.bottom] as const);
  const lines = axis === "cols" ? sheet.cols : sheet.rows;
  for (let n = first; n <= last; n++) if (lines.get(n)?.hidden === true) h.push({ kind: "lines", sheet: sheet.name, axis, spans: [{ first: n, last: n }], set: { hidden: false }, from });
  if (what === "width") h.push({ kind: "look", sheet: sheet.name, target: { range: `${columnLetters(area.left)}:${columnLetters(area.right)}`, width: size }, from });
  else h.push({ kind: "lines", sheet: sheet.name, axis: "rows", spans: [{ first: area.top, last: area.bottom }], set: { height: size }, from });
}

function filter(name: string, off: boolean, h: Host): void {
  const table = h.model.sheets.flatMap((s) => s.tables).find((t) => t.name.toLowerCase() === name.trim().toLowerCase());
  const ofTable = (own: string): never => h.refuse("filter_of_table", `${own} is an Excel table, whose filter buttons are its own: Excel alone takes them off and puts them back.`);
  if (table !== undefined) ofTable(table.name);
  const { sheet } = h.place(name);
  const had = sheet.autoFilter === null ? [] : [areaOf(sheet.autoFilter)];
  const from = h.from(sheet.name, "filter");
  if (off) {
    const [own] = sheet.tables;
    if (had.length === 0 && own !== undefined) ofTable(own.name);
    if (had.length > 0) h.push({ kind: "rule", sheet: sheet.name, rule: { kind: "filter", from: had, to: [] }, from });
    return;
  }
  const list = h.list(name);
  if (list.table !== null) ofTable(list.table);
  h.push({ kind: "rule", sheet: sheet.name, rule: { kind: "filter", from: had, to: [{ top: list.header ?? list.first, bottom: list.last, left: list.left, right: list.right }] }, from });
}

const areaOf = ({ top, bottom, left, right }: Area): Area => ({ top, bottom, left, right });

/** Puts a rule for what may be typed on cells, by the words of its line, or takes it off with null. */
function ruled(name: string, given: string | null, { hint, error }: Loose, h: Host): void {
  const { sheet, area } = h.place(name);
  if (area === null) h.refuse("place_unread", `\`of\` names the cells, as ${addressOf(sheet.name, "B2:B40")}.`);
  for (const text of [hint, error]) if (text !== undefined && text !== null && !(isText(text) && text.trim() !== "")) h.refuse("edit_unread", "`hint` and `error` are words, or null for none.");
  const said = cellsSaid(area);
  const within = (a: Area): boolean => a.top >= area.top && a.bottom <= area.bottom && a.left >= area.left && a.right <= area.right;
  // A cell has one rule: those that stand on these cells alone go, and one that reaches past them is named.
  const standing = h.typing(sheet).filter((r) => r.at.some((a) => meets(a, area)));
  const past = standing.find((r) => !r.at.every(within));
  if (past !== undefined) h.refuse("rule_overlaps", `A rule for what may be typed stands on ${past.at.map(cellsSaid).join(" ")} already, which reaches past ${said}: name those cells in \`of\`.`);
  const [own, ...others] = [...standing.filter((r) => r.at.map(cellsSaid).join(" ") === said), ...standing.filter((r) => r.at.map(cellsSaid).join(" ") !== said)];
  // The words beside the cells stay where the edit gives no other ones.
  const had = own === undefined ? null : apart(own.text.slice(own.text.indexOf(": ") + 2));
  const words = (now: unknown, was: string | null | undefined): string | null => (now === undefined ? (was ?? null) : isText(now) ? now.replace(/\r\n?/gu, "\n") : null);
  const asked = given === null ? null : apart(given);
  const text = asked === null ? null : `validation ${said}: ${asked.takes}${messagesSaid({ hint: words(hint, asked.hint ?? had?.hint), error: words(error, asked.error ?? had?.error) })}`;
  for (const r of text === null && own !== undefined ? [own, ...others] : others) h.remove(r.line);
  if (text === null) return;
  if (own === undefined) h.rule(sheet, text);
  else if (own.text !== text) h.line(own.line, text);
}

const KINDS = { whole: "a whole number", number: "a number", date: "a date", time: "a time", length: "a text whose length is" } as const;

/** What cells take, as the line of a rule has it. */
function takesSaid(given: unknown, h: Host): string | null {
  if (given === null) return null;
  if (isText(given) && given.trim() !== "") return /^takes\b/iu.test(given.trim()) ? given.trim() : `takes ${given.trim()}`;
  const refuse = (): never => h.refuse("edit_unread", '`takes` is one of { whole: { from: 1, to: 9 } }, { number }, { date: { from: "2027-01-01" } }, { time: { to: "17:30" } }, { length: { to: 20 } } and { formula: "=COUNTIF(B:B,B2)=1" }, the words that `read` has for a rule, or null for none.');
  const [[kind, of] = ["", undefined], more] = typeof given === "object" && given !== null ? Object.entries(given) : [];
  if (more !== undefined) refuse();
  if (kind === "formula") return isText(of) && of.trim() !== "" ? `takes what =${of.trim().replace(/^=/u, "")} allows` : refuse();
  if (!(kind in KINDS) || typeof of !== "object" || of === null) return refuse();
  const { from, to, not = false } = of as Loose;
  const bound = (x: unknown): string | null => {
    if (x === undefined) return null;
    if (isText(x) && (x.startsWith("=") || kind === "date" || kind === "time")) return x.trim();
    return typeof x === "number" && Number.isFinite(x) && kind !== "date" && kind !== "time" ? String(x) : refuse();
  };
  const [a, b] = [bound(from), bound(to)];
  const what = KINDS[kind as keyof typeof KINDS];
  if (a !== null && b !== null) return `takes ${what} ${a === b ? (not === true ? "not equal to" : "equal to") : `${not === true ? "not between" : "between"}`} ${a === b ? a : `${a} and ${b}`}`;
  if (a === null && b === null) return refuse();
  return a !== null ? `takes ${what} ${not === true ? "less than" : "at least"} ${a}` : `takes ${what} ${not === true ? "greater than" : "at most"} ${b ?? ""}`;
}

/** The choices as the line of a rule has them. */
function choicesSaid(given: unknown, h: Host): string {
  if (isText(given) && given.trim() !== "") {
    h.place(given);
    return `(from ${given})`;
  }
  if (!Array.isArray(given) || given.length === 0 || !given.every(isText)) h.refuse("edit_unread", '`choices` is a list of words, the cells that hold them, as "Lists!A2:A9", or null for none.');
  const words = given as string[];
  const bad = words.find((w) => /[,\n]/u.test(w) || w.trim() === "");
  if (bad !== undefined || words.join(",").length > 255)
    h.refuse("choices_unheld", `${bad === undefined ? "The choices are longer than the 255 characters Excel holds in a rule" : `"${bad}" cannot stand among choices, which a comma parts`}: put them in cells of their own and name those, as { choices: "Lists!A2:A9", of }.`);
  return words.join(", ");
}

function table(name: string, over: string, h: Host): void {
  const { sheet, area } = h.place(over);
  if (area === null) h.refuse("place_unread", `\`over\` names the table's cells with their headings, as ${addressOf(sheet.name, "A1:D20")}.`);
  const several = [...cellsIn(sheet, area)].find((c) => c.role === "spill_anchor" || c.role === "spill_member" || c.role === "array_master" || c.role === "array_member");
  if (several !== undefined) h.refuse("cells_filled", `${addressOf(sheet.name, cellSaid(several.at.row, several.at.col))} is one of several cells that one formula fills, which no Excel table holds: write a formula for each row in its place, or leave those cells out.`);
  h.push({ kind: "look", sheet: sheet.name, target: { range: cellsSaid(area), table: { name } }, from: h.from(sheet.name, `table ${name}`) });
}

/** What a cell holds, as an edit gives it; a formula with its "=". */
function heldBy(c: CellModel): ValueInput {
  if (c.formula !== null) return `=${shownFormula(c.formula.stored)}`;
  const v = c.input;
  return v.kind === "number" ? v.n : v.kind === "text" ? { text: v.s } : v.kind === "bool" ? v.b : null;
}

/** The cells an edit takes and where they go to; or why it names none. `h`: how it refuses. */
export function goes(name: string, to: string, moves: boolean, h: Pick<Host, "place" | "refuse">): { readonly from: Place & { readonly area: Area }; readonly to: SheetModel; readonly lands: Area; readonly down: number; readonly along: number } {
  const [source, target] = [h.place(name), h.place(to)];
  const { sheet, area } = source;
  if (area === null || target.area === null || source.whole !== null)
    h.refuse("place_unread", `\`${moves ? "move" : "copy"}\` names cells, as ${addressOf(sheet.name, "B2:C9")}, and \`to\` the first cell they go to; whole rows and columns are put in and taken out.`);
  const [down, along] = [target.area.top - area.top, target.area.left - area.left];
  const count = (area.bottom - area.top + 1) * (area.right - area.left + 1);
  if (count > MOST_CELLS) h.refuse("cells_many", `${addressOf(sheet.name, cellsSaid(area))} holds ${count.toLocaleString("en-US")} cells, and one edit takes up to ${MOST_CELLS.toLocaleString("en-US")}: name them in parts.`);
  const lands: Area = { top: area.top + down, bottom: area.bottom + down, left: area.left + along, right: area.right + along };
  if (lands.bottom > MAX_ROWS || lands.right > MAX_COLS) h.refuse("place_unread", `From ${cellSaid(lands.top, lands.left)} on there is no room for ${cellsSaid(area)}: a sheet ends at XFD1048576.`);
  return { from: { ...source, area }, to: target.sheet, lands, down, along };
}

/** Cells copied, their formulas by their distance as Excel copies them. */
function copied(name: string, to: string, h: Host): void {
  const { from: { sheet, area }, to: other, lands: there, down, along } = goes(name, to, false, h);
  if (down === 0 && along === 0 && other === sheet) return;
  const isIn = (a: Area, c: CellModel): boolean => c.at.row >= a.top && c.at.row <= a.bottom && c.at.col >= a.left && c.at.col <= a.right;
  // A formula that fills several cells is copied by its first one, and fills those there again.
  const whole = [...cellsIn(sheet, area)].flatMap((c) => (c.role === "spill_anchor" && c.formula?.spill != null ? [c.formula.spill] : []));
  const isFilledHere = (c: CellModel): boolean => c.role === "spill_member" && whole.some((a) => isIn(a, c));
  const odd = [...[...cellsIn(sheet, area)].filter((c) => c.role !== "spill_anchor" && !isFilledHere(c)), ...cellsIn(other, there)].find((c) => c.role !== "own");
  if (odd !== undefined) h.refuse("cells_filled", `${addressOf(nameOf(h.model, odd), cellSaid(odd.at.row, odd.at.col))} is one of several cells that a formula, a pivot table or a what-if table fills, and does not go alone${odd.role === "spill_member" ? ": name the cell of the formula too" : ""}.`);
  const joined = [...sheet.merges.filter((m) => meets(m, area)), ...other.merges.filter((m) => meets(m, there))][0];
  if (joined !== undefined) h.refuse("in_merged_cell", `${cellsSaid(joined)} are joined cells: part them first.`);
  const from = h.from(other.name, `${cellsSaid(area)} copied`);
  for (let row = area.top; row <= area.bottom; row++)
    for (let col = area.left; col <= area.right; col++) {
      const c = sheet.cells.get(row, col);
      const [r, k] = [row + down, col + along];
      const had = other.cells.get(r, k);
      if ((c?.xf ?? 0) !== (had?.xf ?? 0)) h.push({ kind: "look", sheet: other.name, target: { range: cellSaid(r, k), like: other === sheet ? cellSaid(row, col) : addressOf(sheet.name, cellSaid(row, col)) }, from });
      if ((c === undefined || !isFilled(c) || c.role === "spill_member") && (had === undefined || !isFilled(had))) continue;
      const value = c === undefined || c.role === "spill_member" ? null : heldBy(c);
      h.set(other.name, r, k, typeof value === "string" ? `=${translateFormula(value.slice(1), { row, col }, { row: r, col: k })?.text ?? value.slice(1)}` : value, from);
    }
}

/** Cells that the call has moved already (cuts.ts): no other edit of it writes where they stand now. */
function moved(name: string, to: string, h: Host): void {
  const { to: other, lands } = goes(name, to, true, h);
  for (let row = lands.top; row <= lands.bottom; row++) for (let col = lands.left; col <= lands.right; col++) h.takes(other.name, row, col);
}

const nameOf = (model: WorkbookModel, c: CellModel): string => model.sheets.find((s) => s.key === c.at.sheet)?.name ?? "";

function* cellsIn(sheet: SheetModel, a: Area): Iterable<CellModel> {
  for (const row of sheet.cells.rowNumbers()) if (row >= a.top && row <= a.bottom) for (const c of sheet.cells.row(row)) if (c.at.col >= a.left && c.at.col <= a.right) yield c;
}
