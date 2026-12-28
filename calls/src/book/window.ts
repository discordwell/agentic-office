// What a person does in a window beside typing, as edits a program gives: a list sorted, a sheet hidden or moved, rows
// and columns sized, panes frozen, filter buttons and choices set, a table made or sized, cells copied or moved. Each
// becomes what a save of ao's folder does for the line that asks the same.
import type { From, SheetEdit } from "@agentic-office/service/ao/xlsx";
import { printWith, refText, shownFormula, tokenizeFormula, translateFormula } from "@agentic-office/service/core/formula";
import { isFilled } from "@agentic-office/service/core/regions";
import type { CellModel, SheetModel, WorkbookModel } from "@agentic-office/service/core/sml";
import { columnLetters, quoteSheet, type Area, type ValueInput } from "@agentic-office/types";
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
  set(sheet: string, row: number, col: number, value: ValueInput, from: From): void;
  push(e: SheetEdit): void;
  from(sheet: string, after: string): From;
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
  else if ("choices" in e && isText(e["of"])) choices(e["of"], e["choices"], h);
  else if (isText(e["table"]) && isText(e["over"])) table(e["table"], e["over"], h);
  else if (isText(e["copy"]) && isText(e["to"])) carry(e["copy"], e["to"], false, h);
  else if (isText(e["move"]) && isText(e["to"])) carry(e["move"], e["to"], true, h);
  else return false;
  return true;
}

function sort(name: string, by: unknown, h: Host): void {
  const list = h.list(name);
  const keys = (Array.isArray(by) ? by : [by]).map((b: unknown) => {
    const { heading, descending } = (isText(b) ? { heading: b } : (b ?? {})) as { readonly heading?: unknown; readonly descending?: unknown };
    if (!isText(heading)) h.refuse("edit_unread", '`by` is headings of the list in turn, each as "Fee" or { heading: "Fee", descending: true }.');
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
  const from = h.from(sheet.name, what);
  if (what === "width") h.push({ kind: "look", sheet: sheet.name, target: { range: `${columnLetters(area.left)}:${columnLetters(area.right)}`, width: size }, from });
  else h.push({ kind: "lines", sheet: sheet.name, axis: "rows", spans: [{ first: area.top, last: area.bottom }], set: { height: size }, from });
}

function filter(name: string, off: boolean, h: Host): void {
  const place = h.place(name);
  const { sheet } = place;
  const had = sheet.autoFilter === null ? [] : [areaOf(sheet.autoFilter)];
  if (off && had.length === 0) return;
  let to: Area[] = [];
  if (!off) {
    const list = h.list(name);
    if (list.table !== null) h.refuse("filter_of_table", `${list.table} is an Excel table, which has filter buttons of its own.`);
    to = [{ top: list.header ?? list.first, bottom: list.last, left: list.left, right: list.right }];
  }
  h.push({ kind: "rule", sheet: sheet.name, rule: { kind: "filter", from: had, to }, from: h.from(sheet.name, "filter") });
}

const areaOf = ({ top, bottom, left, right }: Area): Area => ({ top, bottom, left, right });

function choices(name: string, given: unknown, h: Host): void {
  const { sheet, area } = h.place(name);
  if (area === null) h.refuse("place_unread", `\`of\` names the cells, as ${addressOf(sheet.name, "B2:B40")}.`);
  const said = cellsSaid(area);
  const nth = new Map<string, number>();
  // A cell has one list: those that stand on these cells alone go, and one that reaches past them is named.
  for (const v of sheet.validations) {
    const key = v.at.map(cellsSaid).join(" ");
    const n = nth.get(key) ?? 0;
    nth.set(key, n + 1);
    if (!v.at.some((a) => meets(a, area))) continue;
    const within = v.at.every((a) => a.top >= area.top && a.bottom <= area.bottom && a.left >= area.left && a.right <= area.right);
    if (!within) h.refuse("rule_overlaps", `A rule for what may be typed stands on ${key} already, which reaches past ${said}: name those cells in \`of\`.`);
    h.push({ kind: "rule", sheet: sheet.name, rule: { kind: "validation", from: v.at.map(areaOf), nth: n, to: [] }, from: h.from(sheet.name, `validation ${key}`) });
  }
  if (given === null) return;
  if (isText(given)) return h.rule(sheet, `validation ${said}: takes one of: (from ${given})`);
  if (!Array.isArray(given) || given.length === 0 || !given.every(isText)) h.refuse("edit_unread", '`choices` is a list of words, the cells that hold them, as "Lists!A2:A9", or null for none.');
  const words = given as string[];
  const bad = words.find((w) => /[,\n]/u.test(w) || w.trim() === "");
  if (bad !== undefined || words.join(",").length > 255)
    h.refuse("choices_unheld", `${bad === undefined ? "The choices are longer than the 255 characters Excel holds in a rule" : `"${bad}" cannot stand among choices, which a comma parts`}: put them in cells of their own and name those, as { choices: "Lists!A2:A9", of }.`);
  h.rule(sheet, `validation ${said}: takes one of: ${words.join(", ")}`);
}

function table(name: string, over: string, h: Host): void {
  const { sheet, area } = h.place(over);
  if (area === null) h.refuse("place_unread", `\`over\` names the table's cells with their headings, as ${addressOf(sheet.name, "A1:D20")}.`);
  h.push({ kind: "look", sheet: sheet.name, target: { range: cellsSaid(area), table: { name } }, from: h.from(sheet.name, `table ${name}`) });
}

/** What a cell holds, as an edit gives it; a formula with its "=". */
function heldBy(c: CellModel): ValueInput {
  if (c.formula !== null) return `=${shownFormula(c.formula.stored)}`;
  const v = c.input;
  return v.kind === "number" ? v.n : v.kind === "text" ? { text: v.s } : v.kind === "bool" ? v.b : null;
}

/** Cells copied, their formulas by their distance as Excel copies them, or moved, the formulas that read them after them. */
function carry(name: string, to: string, moves: boolean, h: Host): void {
  const [source, target] = [h.place(name), h.place(to)];
  const { sheet, area } = source;
  if (area === null || target.area === null || source.whole !== null)
    h.refuse("place_unread", `\`${moves ? "move" : "copy"}\` names cells, as ${addressOf(sheet.name, "B2:C9")}, and \`to\` the first cell they go to; whole rows and columns are put in and taken out.`);
  const [down, along] = [target.area.top - area.top, target.area.left - area.left];
  const count = (area.bottom - area.top + 1) * (area.right - area.left + 1);
  if (count > MOST_CELLS) h.refuse("cells_many", `${addressOf(sheet.name, cellsSaid(area))} holds ${count.toLocaleString("en-US")} cells, and one edit takes up to ${MOST_CELLS.toLocaleString("en-US")}: name them in parts.`);
  if (down === 0 && along === 0 && target.sheet === sheet) return;
  const there: Area = { top: area.top + down, bottom: area.bottom + down, left: area.left + along, right: area.right + along };
  const odd = [...cellsIn(sheet, area), ...cellsIn(target.sheet, there)].find((c) => c.role !== "own");
  if (odd !== undefined) h.refuse("cells_filled", `${addressOf(nameOf(h.model, odd), cellSaid(odd.at.row, odd.at.col))} is one of several cells that a formula, a pivot table or a what-if table fills, and does not go alone.`);
  const joined = [...sheet.merges.filter((m) => meets(m, area)), ...target.sheet.merges.filter((m) => meets(m, there))][0];
  if (joined !== undefined) h.refuse("in_merged_cell", `${cellsSaid(joined)} are joined cells: part them first.`);
  const from = h.from(target.sheet.name, `${cellsSaid(area)} ${moves ? "moved" : "copied"}`);
  const holds = new Map<string, { readonly sheet: SheetModel; readonly row: number; readonly col: number; readonly value: ValueInput }>();
  const put = (on: SheetModel, row: number, col: number, value: ValueInput): void => void holds.set(`${on.key}!${row},${col}`, { sheet: on, row, col, value });
  const into = (text: string, host: SheetModel, lands = host): string => following(text, host, lands, sheet, area, target.sheet, down, along, h.model);
  if (moves) for (const c of cellsIn(sheet, area)) if (isFilled(c)) put(sheet, c.at.row, c.at.col, null);
  for (let row = area.top; row <= area.bottom; row++)
    for (let col = area.left; col <= area.right; col++) {
      const c = sheet.cells.get(row, col);
      const [r, k] = [row + down, col + along];
      const had = target.sheet.cells.get(r, k);
      if ((c === undefined || !isFilled(c)) && (had === undefined || !isFilled(had))) continue;
      const value = c === undefined ? null : heldBy(c);
      const text = typeof value === "string" ? (moves ? into(value.slice(1), sheet, target.sheet) : (translateFormula(value.slice(1), { row, col }, { row: r, col: k })?.text ?? value.slice(1))) : null;
      put(target.sheet, r, k, text === null ? value : `=${text}`);
    }
  // Every other formula that reads just cells that moved reads them where they are.
  if (moves)
    for (const s of h.model.sheets)
      for (const n of s.cells.rowNumbers())
        for (const c of s.cells.row(n)) {
          if (c.formula === null || c.role !== "own" || holds.has(`${s.key}!${c.at.row},${c.at.col}`)) continue;
          const had = shownFormula(c.formula.stored);
          const now = into(had, s);
          if (now !== had) put(s, c.at.row, c.at.col, `=${now}`);
        }
  for (const x of holds.values()) h.set(x.sheet.name, x.row, x.col, x.value, from);
  for (let row = area.top; row <= area.bottom; row++)
    for (let col = area.left; col <= area.right; col++) {
      const c = sheet.cells.get(row, col);
      const had = target.sheet.cells.get(row + down, col + along);
      if ((c?.xf ?? 0) !== (had?.xf ?? 0))
        h.push({ kind: "look", sheet: target.sheet.name, target: { range: cellSaid(row + down, col + along), like: target.sheet === sheet ? cellSaid(row, col) : addressOf(sheet.name, cellSaid(row, col)) }, from });
    }
}

const nameOf = (model: WorkbookModel, c: CellModel): string => model.sheets.find((s) => s.key === c.at.sheet)?.name ?? "";

function* cellsIn(sheet: SheetModel, a: Area): Iterable<CellModel> {
  for (const row of sheet.cells.rowNumbers()) if (row >= a.top && row <= a.bottom) for (const c of sheet.cells.row(row)) if (c.at.col >= a.left && c.at.col <= a.right) yield c;
}

/**
 * A formula of `host` with each reference to nothing but moved cells at where they go; `lands`: the sheet it stands on
 * then, where one that names no sheet gets that of its own.
 */
function following(text: string, host: SheetModel, lands: SheetModel, from: SheetModel, area: Area, to: SheetModel, down: number, along: number, model: WorkbookModel): string {
  const t = tokenizeFormula(text);
  if (!t.ok) return text;
  const named = (name: string): SheetModel | undefined => model.sheets.find((s) => s.name.toLowerCase() === name.toLowerCase());
  const sheetOf = (s: SheetModel) => ({ book: null, first: s.name, last: null, quoted: quoteSheet(s.name) !== s.name });
  return printWith(t.tokens, (k) => {
    const { prefix: p, target: g } = k;
    const stays = p !== null || lands === host || g.kind === "name" || g.kind === "structured" || g.kind === "error" ? null : refText(sheetOf(host), g);
    if ((g.kind !== "cell" && g.kind !== "area") || (p !== null && (p.book !== null || p.last !== null || p.first === null))) return stays;
    if ((p === null || p.first === null ? host : named(p.first)) !== from) return stays;
    const ends = g.kind === "cell" ? [g.a] : [g.a, g.b];
    if (!ends.every((c) => c.row.n >= area.top && c.row.n <= area.bottom && c.col.n >= area.left && c.col.n <= area.right)) return stays;
    const moved = <C extends (typeof ends)[number]>(c: C): C => ({ ...c, row: { ...c.row, n: c.row.n + down }, col: { ...c.col, n: c.col.n + along } });
    const next = g.kind === "cell" ? { ...g, a: moved(g.a) } : { ...g, a: moved(g.a), b: moved(g.b) };
    return refText(p === null && to === lands ? null : sheetOf(to), next);
  });
}
