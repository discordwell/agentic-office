// A call's edits as a save reads them: those by line as the folder's files with the lines written, those by address as
// the save's own edits. The edit that each line and each of the save's edits comes from is kept, since a save answers
// by line.
import { sheetPath } from "@agentic-office/service/folder/xlsx";
import { asTyped, linkGoes, lineText, lineWords, typedPlain, unescaped, type From, type SheetEdit } from "@agentic-office/service/ao/xlsx";
import { shownFormula, translateFormula } from "@agentic-office/service/core/formula";
import { freeName, nameWhy } from "@agentic-office/service/core/sheet-ops";
import type { Cut } from "@agentic-office/service/core/refs";
import { isFilled } from "@agentic-office/service/core/regions";
import { remarksIn, type Note as CellNote, type SheetModel, type WorkbookModel } from "@agentic-office/service/core/sml";
import { columnLetters, MAX_COLS, MAX_ROWS, parseA1, type Area, type ValueInput } from "@agentic-office/types";
import type { Note, Refusal } from "../types.ts";
import { addressOf, cellSaid, cellsSaid, isPlace, placeOf, type Place } from "./address.ts";
import { ofCell, ofGiven, RowsBy } from "./doubles.ts";
import { Unread, valueGiven } from "./given.ts";
import { bookLines, type Laid } from "./lines.ts";
import { columnKeys, listChosen, listsOf, type List } from "./lists.ts";
import type { Reader } from "./reader.ts";
import type { InMemory } from "./session.ts";
import type { BookEdit, BookRow } from "./types.ts";
import { windowEdit, type Host } from "./window.ts";

/** A call's edits, each with its place among those given. */
export type Numbered = readonly (readonly [number, BookEdit])[];

export interface Planned {
  /** The files that change, by their path, as they are to be. */
  readonly files: ReadonlyMap<string, string>;
  /** The edits that no line of the files asks. */
  readonly beside: readonly SheetEdit[];
  readonly refused: readonly Refusal[];
  /** What the edits left out, and why. */
  readonly notes: readonly Note[];
  /** Cells to be moved first, and the edits to be planned anew then: rows go where they stand. */
  readonly room: readonly { readonly k: number; readonly cut: Cut }[];
  /** The edit that something the save says a line of a file asked comes from, and every one where its lines are of several. */
  editOf(from: Origin): number | undefined;
  editsOf(from: Origin): readonly number[];
  /** Tells it of the files a step made first leaves, in whose lines the save answers from then on. */
  follow(kept: ReadonlyMap<string, string>): void;
}

/** Where in the folder's files something the save wrote comes from. */
type Origin = Pick<From, "file" | "lines" | "gone"> & Partial<Pick<From, "before">>;

/** What the edits make of one file: a line's new ones, null where it goes, and those put in after it. */
class FileEdits {
  readonly #base: readonly string[];
  readonly #own = new Map<number, { readonly edit: number; readonly lines: readonly string[] | null }>();
  readonly #after = new Map<number, { readonly edit: number; readonly line: string }[]>();
  /** The edit each line comes from: of the file as it is to be, and as it was laid out. Both from 1. */
  readonly now: Map<number, number> = new Map();
  readonly was: Map<number, number> = new Map();
  /** As it was before a step of the save laid the file out anew. */
  readonly #before: ReadonlyMap<number, number>[] = [];

  constructor(text: string) {
    this.#base = text.replace(/\n$/u, "").split("\n");
  }

  get lines(): readonly string[] {
    return this.#base;
  }

  write(at: number, edit: number, text: string | null): void {
    const had = this.#own.get(at);
    if (had !== undefined) throw new Unread("line_twice", `Edit ${had.edit} writes this line already: give each line one edit.`);
    this.#own.set(at, { edit, lines: text === null ? null : text.split("\n") });
    this.was.set(at + 1, edit);
  }

  after(at: number, edit: number, text: string): void {
    this.#after.set(at, [...(this.#after.get(at) ?? []), ...text.split("\n").map((line) => ({ edit, line }))]);
  }

  /** The edit a line comes from, by its number now or before a step. */
  editAt(line: number): number | undefined {
    return this.now.get(line) ?? this.#before.map((b) => b.get(line)).find((edit) => edit !== undefined) ?? this.was.get(line);
  }

  /** The lines of another text of the file that are its own by their words, in order. */
  follow(text: string): void {
    const own = this.text().split("\n").flatMap((l, k) => {
      const edit = this.now.get(k + 1);
      return edit === undefined ? [] : [[l.trim(), edit] as const];
    });
    this.#before.unshift(new Map(this.now));
    this.now.clear();
    for (const [k, l] of text.split("\n").entries()) {
      const n = own.findIndex(([words]) => words === l.trim());
      if (n < 0) continue;
      this.now.set(k + 1, own[n]?.[1] ?? 0);
      own.splice(n, 1);
    }
  }

  text(): string {
    const out: string[] = [];
    const put = (line: string, edit: number | undefined): void => {
      out.push(line);
      if (edit !== undefined) this.now.set(out.length, edit);
    };
    for (const [at, line] of this.#base.entries()) {
      const own = this.#own.get(at);
      if (own === undefined) put(line, undefined);
      else for (const l of own.lines ?? []) put(l, own.edit);
      for (const a of this.#after.get(at) ?? []) put(a.line, a.edit);
    }
    return `${out.join("\n")}\n`;
  }
}

const FILES = { looks: "format.md", rules: "format.md", charts: "charts.md" } as const;

/** What parts a row's cells in its line. */
const BAR = /(?<!\\)\|/u;

/** Who makes the call, and when. */
export interface By {
  readonly author: string;
  readonly now: Date;
}

/** What a program gives as an edit, which may come from no typed language. */
type Loose = Readonly<Record<string, unknown>>;
const isText = (x: unknown): x is string => typeof x === "string";

class Plan {
  readonly #model: WorkbookModel;
  readonly #now: InMemory;
  readonly #reader: Reader;
  #byName: ReadonlyMap<string, Laid> | null = null;
  #bySheet: ReadonlyMap<string, Laid> | null = null;
  readonly #files = new Map<string, FileEdits>();
  readonly #from = new Map<Origin, number>();
  /** The sheets the call renames and adds: by the new name, the one the file has, or null. */
  readonly #names = new Map<string, string | null>();
  /** The cells an edit by address writes, by the edit. */
  readonly #cells = new Map<string, number>();
  /** Those it writes a comment on. */
  readonly #remarks = new Map<string, number>();
  readonly #by: By;
  readonly beside: SheetEdit[] = [];
  readonly notes: Note[] = [];
  readonly room: { readonly k: number; readonly cut: Cut }[] = [];
  /** The edits that cells were moved for. */
  readonly #hasRoom: ReadonlySet<number>;
  #edit = 0;

  constructor(now: InMemory, edits: Numbered, reader: Reader, by: By, hasRoom: ReadonlySet<number>) {
    this.#hasRoom = hasRoom;
    this.#by = by;
    this.#now = now;
    this.#reader = reader;
    this.#model = now.book.model;
    for (const [, e] of edits) {
      const { renameSheet, to, addSheet } = e as Loose;
      if (isText(renameSheet) && isText(to)) this.#names.set(to.toLowerCase(), renameSheet);
      if (isText(addSheet)) this.#names.set(addSheet.toLowerCase(), null);
    }
  }

  read(edit: number, given: BookEdit): void {
    this.#edit = edit;
    const e = given as Loose;
    if (isText(e["line"]) && isText(e["text"])) this.#line(e["line"], e["text"]);
    else if (isText(e["after"]) && isText(e["text"])) this.#after(e["after"], this.#there(e["text"]));
    else if (isText(e["into"]) && isText(e["text"])) this.#into(e["into"], (e["part"] ?? "cells") === "cells" ? this.#there(e["text"]) : e["text"], e["part"]);
    else if (isText(e["remove"])) this.#remove(e["remove"], e["breaks"] === true);
    else if (Array.isArray(e["rows"]) && isText(e["into"])) this.#rowsInto(e["rows"] as BookRow[], e["into"], e["once"]);
    else if (Array.isArray(e["rows"]) && isText(e["after"])) this.#rowsAfter(e["rows"] as BookRow[], e["after"], e["once"]);
    else if (isText(e["removeDoubles"])) this.#removeDoubles(e["removeDoubles"], e["by"], e["breaks"] === true);
    else if (isText(e["cell"]) && "value" in e) this.#cell(e["cell"], valueGiven(e["value"], e["cell"]));
    else if (isText(e["cell"]) && isText(e["typed"])) this.#cell(e["cell"], this.#typed(e["typed"], e["cell"]));
    else if (isText(e["cell"]) && isText(e["formula"])) this.#cell(e["cell"], formulaGiven(e["formula"]));
    else if (isText(e["cell"]) && (isText(e["comment"]) || e["comment"] === null)) this.#comment(e["cell"], e["comment"]);
    else if (isText(e["answer"]) && isText(e["text"])) this.#answer(e["answer"], e["text"]);
    else if (isText(e["cells"]) && Array.isArray(e["values"])) this.#values(e["cells"], e["values"]);
    else if (isText(e["cells"]) && isText(e["formula"])) this.#fill(e["cells"], formulaGiven(e["formula"]));
    else if (isText(e["addSheet"])) this.#addSheet(e["addSheet"], e);
    else if (isText(e["renameSheet"]) && isText(e["to"])) this.#renameSheet(e["renameSheet"], e["to"]);
    else if (!windowEdit(e, this.#host())) throw new Unread("edit_unread", "An edit is one of { line, text }, { after, text }, { into, text }, { remove }, { cell, value }, { cell, typed }, { cell, formula }, { cell, comment }, { answer, text }, { cells, values }, { cells, formula }, { rows, into }, { rows, after }, { removeDoubles, by }, { sort, by }, { copy, to }, { move, to }, { hide }, { show }, { freeze }, { width, of }, { height, of }, { filter }, { choices, of }, { takes, of }, { table, over }, { name, refers }, { addSheet }, { renameSheet, to } and { moveSheet, after }.");
  }

  /** What the edits of a window take of this plan. */
  #host(): Host {
    return {
      model: this.#model,
      place: (address) => this.#place(address),
      list: (name) => this.#list(name, false),
      headed: (list, heading) => this.#headed(list, heading),
      rule: (sheet, text) => this.#into(sheet.name, text, "rules"),
      typing: (sheet) => [...this.#lines.values()].filter((l) => l.part === "rules" && l.sheet === sheet.name && l.text.startsWith("validation ")).map((l) => ({ line: l.line, text: l.text.trim(), at: l.areas })),
      line: (name, text) => this.#line(name, text),
      remove: (name) => this.#remove(name),
      set: (sheet, row, col, value, from) => this.#set(sheet, row, col, value, from),
      takes: (sheet, row, col) => this.#takes(sheet, cellSaid(row, col)),
      push: (e) => void this.beside.push(e),
      from: (sheet, after) => this.#fromHere(sheet, after),
      unlocked: () => this.#unlocked(),
      open(sheet) {
        if (sheet.protected) throw new Unread("protected_sheet", `The sheet ${sheet.name} is protected, which keeps its rows and columns as they are: turn Protect Sheet off in Excel first.`);
      },
      refuse(code, said) {
        throw new Unread(code, said);
      },
    };
  }

  /** What a person typed, as a value. */
  #typed(words: string, at: string): ValueInput {
    const { region, year } = this.#reader;
    const t = asTyped(words, region, year);
    if ("text" in t) return { text: t.text };
    if ("not" in t)
      throw t.not === "formula"
        ? new Unread("typed_formula", `"${words}" for ${at} is a formula: give it as { cell: "${at}", formula }, with the functions' English names and commas between what they take.`)
        : new Unread("typed_unsettled", `How Excel reads "${words}" in that country is not settled here: give ${at} its value, as { cell: "${at}", value: 12.5 } or { cell: "${at}", value: { date: "2027-04-03" } }.`);
    const read = typedPlain(t.words);
    if (t.words === "") return null;
    if (read.kind === "problem") throw new Unread("typed_unsettled", `"${words}" for ${at} is no value a workbook holds.`);
    return read.kind === "text" ? { text: words } : read.value;
  }

  /** A line's text with the words of another country in it as ao writes them; `was`: the line as `read` gave it. */
  #there(text: string, was?: string): string {
    const { country, region, year } = this.#reader;
    if (country === null) return text;
    const there = (words: string, had: string | undefined): string => {
      if (words.trim() === (had ?? "").trim()) return words;
      const own = lineWords(words, region, year);
      if (own === null)
        throw new Unread("value_ambiguous", `"${words.trim()}" is one value as \`read\` writes it and another as it is typed in the country given: write { cell, value } for what a program has, or { cell, typed } for what a person typed.`);
      return own === words ? words : words.replace(words.trim(), () => own);
    };
    const [before, rowBefore] = [was?.split("\n") ?? [], (was ?? "").split(BAR)];
    return text
      .split("\n")
      .map((line, k) => {
        const row = /^(\s*(?:\+|\d+)\s*)\|/u.exec(line);
        if (row !== null) {
          const [head = "", ...cells] = line.split(BAR);
          const same = head.trim() === rowBefore[0]?.trim();
          return [head, ...cells.map((c, i) => there(c, same ? rowBefore[i + 1] : undefined))].join("|");
        }
        const cell = /^(\s*[A-Za-z]{1,3}\d{1,7}(?::[A-Za-z]{1,3}\d{1,7})?:)(.*)$/su.exec(line);
        const old = /^\s*[A-Za-z]{1,3}\d{1,7}(?::[A-Za-z]{1,3}\d{1,7})?:(.*)$/su.exec(before[k] ?? "")?.[1];
        return cell === null ? line : `${cell[1] ?? ""}${there(cell[2] ?? "", old)}`;
      })
      .join("\n");
  }

  /** The files with the edits made. */
  files(): Map<string, string> {
    return new Map([...this.#files].map(([path, f]) => [path, f.text()]));
  }

  /** The edits of cells in a row or column that another edit takes out. */
  onRemoved(): Refusal[] {
    const gone = this.beside.flatMap((e) => (e.kind === "delete" ? [e] : []));
    if (gone.length === 0) return [];
    const out = new Map<number, Refusal>();
    for (const e of this.beside) {
      const at = e.kind === "set" || e.kind === "note" ? e.at : e.kind === "fill" ? e.range : null;
      const p = at === null || (e.kind === "set" && e.under !== undefined) ? null : parseA1(at);
      const edit = this.#from.get(e.from);
      if (p?.ok !== true || edit === undefined || !("sheet" in e)) continue;
      const by = gone.find((d) => d.sheet === e.sheet && (d.axis === "rows" ? d.first <= p.range.top && p.range.bottom <= d.last : d.first <= p.range.left && p.range.right <= d.last));
      if (by === undefined) continue;
      const line = by.axis === "rows" ? `row ${p.range.top}` : `column ${columnLetters(p.range.left)}`;
      out.set(edit, { edit, code: "cell_removed", said: `Edit ${this.#from.get(by.from)} takes ${line} of ${e.sheet} out, and ${at} with it: leave one of the two out.` });
    }
    return [...out.values()];
  }

  /** The files as a step made first leaves them hold the same lines at other places. */
  follow(kept: ReadonlyMap<string, string>): void {
    for (const [path, text] of kept) {
      const file = this.#files.get(path);
      if (file !== undefined) file.follow(text);
    }
  }

  editsOf(from: Origin): number[] {
    const own = this.#from.get(from);
    if (own !== undefined) return [own];
    const file = this.#files.get(from.file);
    // A line that is gone may be named by what it held.
    const lines = from.lines.length === 0 && from.before !== undefined && from.before !== "" ? [file?.was.get(file.lines.indexOf(from.before) + 1)] : from.lines.map((at) => (from.gone === true ? file?.was.get(at) : file?.editAt(at)));
    return lines.filter((edit) => edit !== undefined);
  }

  #file(path: string): FileEdits {
    const f = this.#files.get(path) ?? new FileEdits(this.#now.layout.files.get(path)?.text ?? "");
    this.#files.set(path, f);
    return f;
  }

  #fromHere(sheet: string, after: string): From {
    const from: From = { file: sheetPath(sheet), lines: [], before: "", after };
    this.#from.set(from, this.#edit);
    return from;
  }

  /** The cells or the sheet an address names, by the names the file has or the call gives. */
  #place(address: string): Place {
    const at = address.lastIndexOf("!");
    const name = (at < 0 ? address : address.slice(0, at)).trim().replace(/^'(.*)'$/su, "$1").replaceAll("''", "'");
    const had = this.#names.get(name.toLowerCase());
    const known = this.#model.sheets.some((s) => s.name.toLowerCase() === name.toLowerCase());
    const place = placeOf(this.#model, known || had === undefined || had === null ? address : at < 0 ? had : addressOf(had, address.slice(at + 1)));
    if (!isPlace(place)) throw new Unread(place.code, place.said);
    return place;
  }

  /** The sheet a cell is on, a new one of the call too, and the cells. */
  #cellsOn(address: string): { readonly sheet: string; readonly model: SheetModel | null; readonly area: Area } {
    const at = address.lastIndexOf("!");
    const name = at < 0 ? null : address.slice(0, at).trim().replace(/^'(.*)'$/su, "$1").replaceAll("''", "'");
    const known = name !== null && this.#model.sheets.some((s) => s.name.toLowerCase() === name.toLowerCase());
    if (name !== null && !known && this.#names.get(name.toLowerCase()) === null) {
      const [any] = this.#model.sheets;
      const p = placeOf(this.#model, addressOf(any?.name ?? "", address.slice(at + 1)));
      if (isPlace(p) && p.area !== null) return { sheet: name, model: null, area: p.area };
    }
    const { sheet, area } = this.#place(address);
    if (area === null) throw new Unread("address_unread", `${address} is a sheet: name its cells too, as ${addressOf(sheet.name, "B7")}.`);
    return { sheet: sheet.name, model: sheet, area };
  }

  /** The lines by their names: laid out only for an edit that names one, as those of a large book take a while. */
  get #lines(): ReadonlyMap<string, Laid> {
    return (this.#byName ??= new Map(this.#now.lines.lines.map((l) => [l.line, l])));
  }

  /** The sheets' own lines. */
  get #sheets(): ReadonlyMap<string, Laid> {
    return (this.#bySheet ??= new Map(bookLines(this.#model).map((l) => [l.line, l])));
  }

  /** The line a name stands for, also as an address written another way. */
  #laidLine(name: string): Laid | undefined {
    const own = this.#sheets.get(name) ?? this.#lines.get(name);
    if (own !== undefined) return own;
    const m = /^((?:list|note|link|looks|rules|charts):)?(.*)$/su.exec(name);
    const place = placeOf(this.#model, m?.[2] ?? name);
    if (!isPlace(place)) return undefined;
    const said = place.area === null ? place.sheet.name : addressOf(place.sheet.name, cellsSaid(place.area));
    return this.#lines.get(`${m?.[1] ?? ""}${said}`);
  }

  #known(name: string): Laid {
    const line = this.#laidLine(name);
    if (line === undefined)
      throw new Unread("line_unknown", `The file has no line ${name}. The names are those \`read\` gives for the same bytes; a cell is written by its address too, as { cell: "Hires!B7", value: 12 }.`);
    if (line.part === "names")
      throw new Unread("names_read_only", "Defined names and tables are not changed by their lines: give { name: \"Rate\", refers: \"=0.19\" }, or { table: \"Fees\", over: \"Hires!A1:D20\" }.");
    return line;
  }

  /** The file a line stands in. */
  #path = (l: Laid): string => (l.file === "sheet" ? sheetPath(l.sheet ?? "") : l.file);

  #line(name: string, text: string): void {
    const line = this.#laidLine(name);
    // A cell that stands in its row's line has none of its own: its text is written on one.
    if (line === undefined && name.includes("!")) {
      const { sheet, model, area } = this.#cellsOn(name);
      const cell = cellsSaid(area);
      const words = text.startsWith(`${cell}:`) ? text.slice(cell.length + 1).trim() : text.trim();
      if (!cell.includes(":") || words.startsWith("=")) {
        const held = model?.cells.get(area.top, area.left);
        const was = held === undefined ? undefined : `${cell}: ${lineText(held, this.#model)}`;
        return this.#into(sheet, this.#there(`${cell}: ${words}`, was), "cells");
      }
    }
    const own = this.#known(name);
    const said = own.line.startsWith("note:") ? /^\s*note on [A-Z]+\d+(?: by (?:"[^"]*"|(?:(?!: ).)*))?:(.*)$/su.exec(text) : null;
    // What a comment's line says is written by whoever writes the line.
    if (said !== null) {
      const { model, area } = this.#cellsOn(own.line.slice("note:".length));
      const notes = model?.notes.filter((n) => n.at.row === area.top && n.at.col === area.left) ?? [];
      const words = unescaped(said[1]?.trim() ?? "");
      // Given back as `read` has it. A comment with answers has the words of several people on its line.
      if (this.#now.lines.lines.some((l) => l.line === own.line && l.text.trim() === text.trim())) return;
      if (notes.flatMap(remarksIn).length < 2) return this.#comment(own.line.slice("note:".length), words);
      const at = own.line.slice("note:".length);
      throw new Unread("comment_answered", `The comment on ${at} has answers, and its line holds the words of all: give { cell: "${at}", comment } for other words for the first, or { answer: "${at}", text } for one more answer.`);
    }
    if (own.line.startsWith("list:"))
      throw new Unread("heading_line", "This line says where the list stands, and is not written: write its rows, or put rows into the list with { rows, into }.");
    if (own.part === "cells") this.#ownName(text);
    // A sheet's number and a cell's address may be left out: the line's name says them.
    const start = own.part === "sheets" ? /^\d+\. /u : own.line === addressOf(own.sheet ?? "", own.key) ? /^\s*[A-Z]+\d+(?::[A-Z]+\d+)?:/iu : null;
    const whole = start === null || start.test(text) ? text : `${own.key}${own.part === "sheets" ? "." : ":"} ${text}`;
    const words = own.part === "cells" ? this.#there(whole, own.text) : whole;
    // Protect Workbook leaves a sheet's printing and panes to change, and nothing of what the tabs show.
    const tab = (t: string): string => `${t.replace(/^\d+\. /u, "").split(" · ")[0]}${/ · hidden\b/u.test(t)}`;
    if (own.part === "sheets" && tab(words) !== tab(own.text)) this.#unlocked();
    this.#file(this.#path(own)).write(own.at, this.#edit, words);
  }

  /** Refuses a comment's line that signs new words with another name than the caller's; somebody's own words may go with their name. */
  #ownName(text: string): void {
    for (const line of text.split("\n")) {
      const [, quoted, plain, words = ""] = /^\s*note on [A-Z]+\d+ by (?:"([^"]*)"|((?:(?!: ).)*)):(.*)$/su.exec(line) ?? [];
      const name = (quoted ?? plain)?.trim();
      if (name === undefined || name === this.#by.author.trim()) continue;
      const said = unescaped(words.trim());
      if (!this.#model.sheets.some((s) => s.notes.some((n) => n.author.trim() === name && n.text.trim() === said)))
        throw new Unread("comment_name", `A comment stands under the name of whoever writes it, and this line signs new words with the name ${name}: leave the name out, as "note on B3: …", or give { cell, comment }.`);
    }
  }

  #after(name: string, text: string): void {
    this.#ownName(text);
    const own = this.#known(name);
    if (own.part === "sheets") this.#unlocked();
    // A row's comments and links stand under it, and what goes after the row goes after them.
    let last = own;
    if (own.file === "sheet" && !/^(?:note|link|list):/u.test(own.line))
      for (const l of this.#now.lines.lines)
        if (l.file === "sheet" && l.sheet === own.sheet && l.at === last.at + 1 && /^(?:note|link):/u.test(l.line)) last = l;
    this.#file(this.#path(own)).after(last.at, this.#edit, text);
  }

  #into(name: string, text: string, given: unknown): void {
    const part = given ?? "cells";
    const isNew = this.#names.get(name.toLowerCase()) === null;
    const sheet = isNew ? null : this.#place(name).sheet;
    const title = sheet?.name ?? name;
    if (part === "cells") return this.#intoCells(title, sheet, text);
    if (part !== "looks" && part !== "rules" && part !== "charts")
      throw new Unread("part_unknown", "`part` is \"cells\", \"looks\", \"rules\" or \"charts\".");
    const file = this.#file(FILES[part]);
    const head = file.lines.indexOf(`## ${title}`);
    if (head < 0) return file.after(file.lines.length - 1, this.#edit, `## ${title}\n${text}`);
    let end = head;
    while (end + 1 < file.lines.length && !(file.lines[end + 1] ?? "").startsWith("## ")) end++;
    file.after(end, this.#edit, text);
  }

  #intoCells(title: string, sheet: SheetModel | null, text: string): void {
    this.#ownName(text);
    const file = this.#file(sheetPath(title));
    const rows = text.split("\n").filter((l) => /^\s*\+ ?\|/u.test(l));
    const others = text.split("\n").filter((l) => !/^\s*\+ ?\|/u.test(l));
    if (others.length > 0) file.after(file.lines.length - 1, this.#edit, others.join("\n"));
    if (rows.length === 0) return;
    const blocks = sheet === null ? [] : (this.#now.layout.sheets.get(sheetPath(sheet.name))?.blocks ?? []);
    const [only, second] = blocks;
    // A list this short is read cell by cell, and has no line of a whole row to write one like.
    const [list, other] = sheet === null || only !== undefined ? [] : listsOf(this.#model, sheet);
    if (list !== undefined && other === undefined)
      throw new Unread("list_unclear", `${title} is read cell by cell, so a row is given to its list by its values: { into: "${title}", rows: [[…]] }.`);
    if (only === undefined || second !== undefined)
      throw new Unread("list_unclear", `${title} holds ${blocks.length === 0 ? "no list" : `${blocks.length} lists`}, so it is not said where the row goes: name the row it goes after, as { after: "${addressOf(title, "5:5")}", text }.`);
    this.#after(addressOf(title, `${only.data.last}:${only.data.last}`), rows.join("\n"));
  }

  #remove(name: string, isMeant = false): void {
    const breaks = isMeant ? { breaks: true as const } : {};
    // An address alone says what goes: no line is looked for, as all of them would be laid out for that.
    const line = /^(?:note|link|looks|rules|charts|names):/u.test(name) ? this.#laidLine(name) : undefined;
    if (line !== undefined && line.part !== "cells" && line.part !== "sheets") {
      const own = this.#known(name);
      return this.#file(this.#path(own)).write(own.at, this.#edit, null);
    }
    const beside = /^(note|link):(.*)$/su.exec(line?.line ?? name);
    if (beside !== null) {
      if (beside[1] === "note") return this.#comment(beside[2] ?? "", null);
      const { sheet, model, area } = this.#cellsOn(beside[2] ?? "");
      const had = model?.hyperlinks.find((h) => h.at.top === area.top && h.at.left === area.left);
      const expect = had === undefined ? null : linkGoes(had);
      return void this.beside.push({ kind: "note", sheet, at: cellsSaid(area), text: null, expect, link: true, from: this.#fromHere(sheet, "") });
    }
    const list = /^list:(.*)$/su.exec(name)?.[1];
    const { sheet, area, whole } = this.#place(list ?? name);
    if (area === null) {
      this.#unlocked();
      const used = sheet.used === null ? "" : cellsSaid(sheet.used);
      return void this.beside.push({ kind: "tab", item: { delete: sheet.name, expect: used }, ...breaks, from: this.#fromHere(sheet.name, `${sheet.name} removed`) });
    }
    const from = this.#fromHere(sheet.name, `${cellsSaid(area)} removed`);
    if (whole === "rows" || list !== undefined) return void this.beside.push({ kind: "delete", sheet: sheet.name, axis: "rows", first: area.top, last: area.bottom, ...breaks, from });
    if (whole === "cols") return void this.beside.push({ kind: "delete", sheet: sheet.name, axis: "cols", first: area.left, last: area.right, ...breaks, from });
    for (const row of sheet.cells.rowNumbers())
      if (row >= area.top && row <= area.bottom)
        for (const c of sheet.cells.row(row))
          if (c.at.col >= area.left && c.at.col <= area.right && isFilled(c)) this.#set(sheet.name, row, c.at.col, null, from);
  }

  /** `goes`: the row it is put in under, or that its row is one of the list right above. */
  #set(sheet: string, row: number, col: number, value: ValueInput, from: From, goes?: number | "ofList"): void {
    const under = typeof goes === "number" ? goes : undefined;
    const at = cellSaid(row, col);
    const merge = under === undefined ? this.#mergeOver(sheet, row, col) : undefined;
    // An empty value for a cell that shows nothing of its own asks for nothing.
    if (merge !== undefined && value === null) return;
    if (merge !== undefined)
      throw new Unread("in_merged_cell", `${addressOf(sheet, at)} is under the merged cells ${cellsSaid(merge)}, which show what ${cellSaid(merge.top, merge.left)} holds: write that cell, or one outside them.`);
    this.#takes(sheet, at, under !== undefined);
    const departure = !(typeof value === "string" && value.startsWith("="));
    this.beside.push({ kind: "set", sheet, at, value, expect: null, departure, from, ...(goes === undefined ? {} : goes === "ofList" ? { ofList: true } : { under: { axis: "rows", after: goes } }) });
  }

  /** Marks a cell as written by this edit, where no other one writes it; `isNew`: it is one of a new row. */
  #takes(sheet: string, at: string, isNew = false): void {
    const key = `${sheet.toLowerCase()}!${at}`;
    const had = this.#cells.get(key);
    if (had !== undefined && !isNew) throw new Unread("cell_twice", `Edit ${had} writes ${addressOf(sheet, at)} already: give each cell one edit.`);
    this.#cells.set(key, this.#edit);
  }

  /** The merge that covers a cell but for its first one. */
  #mergeOver(sheet: string, row: number, col: number): Area | undefined {
    return this.#model.sheets
      .find((s) => s.name === sheet)
      ?.merges.find((m) => m.top <= row && row <= m.bottom && m.left <= col && col <= m.right && (row !== m.top || col !== m.left));
  }

  #cell(address: string, value: ValueInput): void {
    const { sheet, area } = this.#cellsOn(address);
    if (area.top !== area.bottom || area.left !== area.right)
      throw new Unread("cell_unread", `${address} is more than one cell: write them as { cells: "${address}", ${typeof value === "string" ? "formula" : "values"} }.`);
    this.#set(sheet, area.top, area.left, value, this.#fromHere(sheet, `${cellsSaid(area)}: ${saidValue(value)}`));
  }

  #values(address: string, values: readonly unknown[]): void {
    const { sheet, area } = this.#cellsOn(address);
    const [high, wide] = [area.bottom - area.top + 1, area.right - area.left + 1];
    const widths = values.map((r) => (Array.isArray(r) ? r.length : -1));
    if (values.length !== high || widths.some((w) => w !== wide))
      throw new Unread("values_misfit", `${address} is ${high} rows of ${wide} cells, and \`values\` holds ${values.length} rows${widths.includes(-1) ? ", not each an array" : ` of ${[...new Set(widths)].join(" and ")}`}: give an array for each row, a value or null for each cell.`);
    const from = this.#fromHere(sheet, `${cellsSaid(area)} written`);
    for (const [r, row] of (values as readonly (readonly unknown[])[]).entries())
      for (const [c, value] of row.entries()) this.#set(sheet, area.top + r, area.left + c, valueGiven(value, cellSaid(area.top + r, area.left + c)), from);
  }

  #fill(address: string, formula: string): void {
    const { sheet, model, area: asked } = this.#cellsOn(address);
    // Whole columns and rows are filled as far as the sheet holds something.
    const area = { ...asked, bottom: Math.min(asked.bottom, Math.max(asked.top, asked.bottom === MAX_ROWS ? (model?.used?.bottom ?? 1) : asked.bottom)), right: Math.min(asked.right, Math.max(asked.left, asked.right === MAX_COLS ? (model?.used?.right ?? 1) : asked.right)) };
    const range = cellsSaid(area);
    const from = this.#fromHere(sheet, `${range}: ${formula}`);
    if (!range.includes(":")) return this.#set(sheet, area.top, area.left, formula, from);
    // A fill runs along one column or one row: a block is filled column by column.
    const columns = area.top === area.bottom ? [area] : Array.from({ length: area.right - area.left + 1 }, (_, k) => ({ ...area, left: area.left + k, right: area.left + k }));
    for (const a of columns) {
      const moved = translateFormula(formula.slice(1), { row: area.top, col: area.left }, { row: a.top, col: a.left });
      this.beside.push({ kind: "fill", sheet, range: cellsSaid(a), formula: moved === null ? formula : `=${moved.text}`, expect: null, from });
    }
  }

  /** The one cell an address names for a comment, and what is said on it; an address may be a comment's line, "note:Hires!B7". */
  #remarked(address: string): { readonly sheet: string; readonly at: string; readonly notes: readonly CellNote[] } {
    const { sheet, model, area } = this.#cellsOn(address.replace(/^note:/u, ""));
    const at = cellsSaid(area);
    if (at.includes(":")) throw new Unread("cell_unread", `${address} is more than one cell, and a comment stands on one, as ${addressOf(sheet, cellSaid(area.top, area.left))}.`);
    const key = `${sheet.toLowerCase()}!${at}`;
    const had = this.#remarks.get(key);
    if (had !== undefined) throw new Unread("cell_twice", `Edit ${had} writes the comment on ${addressOf(sheet, at)} already: give each cell one edit, and answer it in a call after this one.`);
    this.#remarks.set(key, this.#edit);
    return { sheet, at, notes: model?.notes.filter((n) => n.at.row === area.top && n.at.col === area.left) ?? [] };
  }

  /** A comment by whoever calls. Over their own it is other words for it, and another person's goes for it, of which a note tells. */
  #comment(address: string, given: string | null): void {
    const { sheet, at, notes } = this.#remarked(address);
    const [first] = notes;
    if (given !== null && given.trim() === "") throw new Unread("text_empty", "A comment has words: null takes the one that stands there out.");
    const was = notes.flatMap(remarksIn);
    const isOwn = first !== undefined && first.author.trim() === this.#by.author.trim();
    if (!isOwn) {
      this.#says(sheet, at, given, first);
      if (given === null || was.length === 0) return;
      const said = was.map((r) => `${r.author.trim() === "" ? "Somebody without a name" : r.author.trim()} wrote "${r.text}"`).join(", and ");
      const name = this.#by.author.trim();
      return void this.notes.push({ code: "comment_replaced", line: `note:${addressOf(sheet, at)}`, said: `The comment on ${addressOf(sheet, at)} is ${name === "" ? "nobody's by name" : `by ${name}`} now, in place of what stood there: ${said}. To leave that and answer it, give { answer: "${addressOf(sheet, at)}", text }.` });
    }
    const [head, next] = [first.heads?.[0]?.at === 0 ? first.heads[0].from : 0, first.heads?.find((h) => h.at > 0)?.at];
    // The whole of a note may be given, with the writer's name over it and the answers under it, which stay.
    let words = given?.replace(/\r\n?/gu, "\n") ?? null;
    if (words !== null && head > 0 && words.startsWith(first.text.slice(0, head))) words = words.slice(head);
    if (words !== null && next !== undefined && words.endsWith(`\n${first.text.slice(next)}`)) words = words.slice(0, -(first.text.length - next + 1));
    if (words === was[0]?.text) return;
    this.#says(sheet, at, words, first);
    // Another program may have left an answer as plain words of the note.
    const own = was[0]?.text ?? "";
    const lost = words === null || first.threaded ? null : /\n(\S[^\n]{0,60}):\n(?=[^\n])/u.exec(own);
    if (lost !== null && words?.includes(lost[0]) !== true)
      this.notes.push({ code: "comment_replaced", line: `note:${addressOf(sheet, at)}`, said: `The comment on ${addressOf(sheet, at)} has other words, and what stood under "${lost[1]}:" went with the old ones, which may have been somebody's answer: ${own.slice(lost.index + 1)}` });
  }

  #answer(address: string, text: string): void {
    const { sheet, at, notes } = this.#remarked(address);
    const [first] = notes;
    if (first === undefined) throw new Unread("comment_unknown", `${addressOf(sheet, at)} has no comment to answer: write one with { cell: "${addressOf(sheet, at)}", comment }.`);
    if (text.trim() === "") throw new Unread("text_empty", "An answer has words.");
    this.#says(sheet, at, text, first, true);
  }

  #says(sheet: string, at: string, given: string | null, first: CellNote | undefined, answers = false): void {
    const text = given?.replace(/\r\n?/gu, "\n") ?? null;
    const by = { author: this.#by.author, date: this.#by.now.toISOString().slice(0, 22) };
    this.beside.push({ kind: "note", sheet, at, text, expect: first?.text ?? null, by, ...(answers ? { answer: true } : {}), from: this.#fromHere(sheet, `note on ${at}: ${text ?? ""}`) });
  }

  #list(into: string, adds = true, rows: readonly BookRow[] = []): List {
    const all = this.#model.sheets.flatMap((s) => listsOf(this.#model, s));
    const table = all.find((l) => l.table?.toLowerCase() === into.trim().toLowerCase());
    if (table !== undefined) return table;
    if (this.#names.get(into.trim().toLowerCase()) === null)
      throw new Unread("list_unknown", `${into} is a sheet this call adds, which holds no list yet: write its headings and rows as { cells: "${addressOf(into.trim(), "A1:B3")}", values }, or add the rows in a call after this one.`);
    const place = this.#place(into);
    const chosen = listChosen(all, into, place);
    if (!("code" in chosen)) return chosen;
    // Of several it is the only one that has a column for each value of the rows.
    const fitting = chosen.code === "list_unclear" && rows.length > 0 ? listChosen(all.filter((l) => l.at === place.sheet && this.#fits(l, rows)), into, place) : chosen;
    if (!("code" in fitting)) return fitting;
    throw new Unread(chosen.code, chosen.code === "list_unknown" && adds ? `${chosen.said.replace("under headings", "under headings to add to")}: write the cells by their addresses, as { cells, values }.` : chosen.code === "list_unknown" ? `${chosen.said}. Rows with no headings are sorted by a line, as { into: "${this.#place(into).sheet.name}", text: "sort rows 2 to 9 by A" }.` : `${chosen.said}, by an address in it.`);
  }

  /** The column under a heading. */
  #headed(list: List, heading: string, more = ""): number {
    const keys = columnKeys(list);
    const key = keys.indexOf(heading.trim());
    if (key >= 0) return list.left + key;
    const fold = (t: string): string => t.trim().toLowerCase();
    const found = list.headings.flatMap((h, k) => (fold(h.text) === fold(heading) ? [k] : []));
    const [k] = found;
    if (k !== undefined && found.length === 1) return list.left + k;
    throw new Unread("heading_unknown", `${found.length === 0 ? "No column" : "More than one column"} of the list is headed "${heading}": its headings are ${keys.join(", ")}${keys.some((t, n) => t !== list.headings[n]?.text.trim()) ? ", a column's letters where its heading is empty or stands twice" : ""}.${more}`);
  }

  /** The columns by whose values a row is told from the others: those under `headings`, or all. */
  #tellingRows(list: List, headings: unknown, what: string): number[] {
    if (headings === undefined) return list.headings.map((_, k) => list.left + k);
    if (!Array.isArray(headings) || headings.length === 0 || !headings.every(isText)) throw new Unread("edit_unread", `\`${what}\` is a list of headings, as ["${list.headings.find((h) => h.text !== "")?.text ?? "No."}"].`);
    return headings.map((h: string) => this.#headed(list, h));
  }

  /** The given rows without those that the list has already, or that are given twice; a note says which. */
  #onceOnly(list: List, values: Map<number, ValueInput>[], once: unknown): Map<number, ValueInput>[] {
    if (once === undefined) return values;
    const cols = this.#tellingRows(list, once, "once");
    // A column that fills itself has its value only once the row is there.
    const filled = cols.find((col) => list.headings[col - list.left]?.formula != null && values.some((v) => !v.has(col)));
    if (filled !== undefined) throw new Unread("once_worked_out", `The column ${columnKeys(list)[filled - list.left] ?? columnLetters(filled)} fills itself by a formula, so that a new row has no value under it to look for: name in \`once\` the headings it is worked out from.`);
    const rows = new RowsBy(this.#model, list, cols);
    return values.filter((row, n) => {
      const had = rows.has(row, -1 - n);
      if (had === undefined) return true;
      const given = had < 0;
      const others = given ? [] : [...row].flatMap(([col, v]) => (cols.includes(col) || v === null || ofGiven(v, this.#model.date1904) === ofCell(list.at.cells.get(had, col)) ? [] : [`${list.headings[col - list.left]?.text ?? columnLetters(col)}: ${saidValue(v)} given, ${rows.shown(had, col) || "nothing"} there`]));
      const where = given ? `is row ${-1 - had} of the same \`rows\` again` : `is in the list already, as row ${had}`;
      this.notes.push({ code: "row_there", line: given ? null : addressOf(list.at.name, `${had}:${had}`), said: `Row ${n} of \`rows\` ${where}, and was not added${others.length === 0 ? "" : `. The two differ: ${others.join("; ")}`}.` });
      return false;
    });
  }

  /** Takes out each row that is one before it again, and names what only the row that goes held. */
  #removeDoubles(name: string, by: unknown, isMeant: boolean): void {
    const list = this.#list(name);
    const rows = new RowsBy(this.#model, list, this.#tellingRows(list, by, "by"));
    const { at, left, right } = list;
    for (const { row, first } of rows.again) {
      if (at.cells.row(row).some((c) => isFilled(c) && (c.at.col < left || c.at.col > right)))
        throw new Unread("list_beside", `Row ${row} of ${at.name} is row ${first} again, and holds something beside the list too, which would go with it: empty the cells ${cellsSaid({ top: row, bottom: row, left, right })} in its place, or move what stands beside.`);
      const only = rows.only(row, first);
      this.beside.push({ kind: "delete", sheet: at.name, axis: "rows", first: row, last: row, ...(isMeant ? { breaks: true as const } : {}), from: this.#fromHere(at.name, `row ${row} removed`) });
      this.notes.push({ code: "double_removed", line: addressOf(at.name, `${row}:${row}`), said: `Row ${row} was row ${first} again and is taken out${only.length === 0 ? "" : `. Only it held ${only.join("; ")}`}.` });
    }
  }

  /** Each row's values by its column's number. */
  #byColumn(list: List, rows: readonly BookRow[]): Map<number, ValueInput>[] {
    const texts = list.headings.map((h) => h.text.trim());
    const named = (heading: string): number => this.#headed(list, heading, " A row can also be an array, in the order of the columns.");
    return rows.map((row, n) => {
      if (typeof row !== "object" || row === null) throw new Unread("row_unread", `Row ${n} of \`rows\` is neither an object by headings nor an array.`);
      const cells: [number, unknown][] = Array.isArray(row) ? row.map((v: unknown, k) => [list.left + k, v]) : Object.entries(row).map(([h, v]) => [named(h), v]);
      if (Array.isArray(row) && row.length > list.headings.length)
        throw new Unread("row_misfit", `Row ${n} of \`rows\` holds ${row.length} values, and the list has ${list.headings.length} columns: ${texts.join(", ")}.`);
      return new Map(cells.flatMap(([col, v]) => (v === null || v === undefined ? [] : [[col, valueGiven(v, columnLetters(col))] as const])));
    });
  }

  /** Whether a list has a column for each value of the rows. */
  #fits(list: List, rows: readonly BookRow[]): boolean {
    try {
      return this.#byColumn(list, rows).length > 0;
    } catch (error) {
      if (error instanceof Unread) return false;
      throw error;
    }
  }

  #rowsInto(rows: readonly BookRow[], into: string, once: unknown): void {
    const list = this.#list(into, true, rows);
    const values = this.#onceOnly(list, this.#byColumn(list, rows), once);
    if (values.length === 0) return;
    const { at, last, left, right } = list;
    const lists = listsOf(this.#model, at).filter((l) => l.left !== left && (l.header ?? l.first) <= last + 1 && (list.header ?? list.first) <= l.last);
    const besideList = (row: number): boolean => row > last || lists.some((l) => l.first <= row && row <= l.last);
    const filled = (own: boolean, row: number): boolean => at.cells.row(row).some((c) => isFilled(c) && (c.at.col >= left && c.at.col <= right) === own);
    // A row put in is one of the whole sheet, and moves what stands beside the list: its rows go into the empty ones under
    // its last where there is something. Where there is no room, a row that parts no other list is put in all the same.
    const beside = at.cells.rowNumbers().some((row) => row >= list.first && row <= last + 1 && filled(false, row) && besideList(row));
    const parts = filled(false, last + 1) || lists.some((l) => (l.total ?? l.last) > last);
    const count = values.length;
    const next = at.cells.rowNumbers().find((row) => row > last && filled(true, row));
    const hasRoom = next === undefined || next - last > count;
    // A protected sheet takes no new rows: what its owner left open under the list is written.
    if (!at.protected && !(beside && (hasRoom || parts))) return this.#insert(list, last, values);
    if (!hasRoom) {
      // Its own total, and what stands under that, goes down as a person moves it, past the other list's rows.
      let bottom = next;
      for (const row of at.cells.rowNumbers()) if (row > bottom && row <= bottom + count && filled(true, row)) bottom = row;
      if (!at.protected && list.table === null && !this.#hasRoom.has(this.#edit)) return void this.room.push({ k: this.#edit, cut: { sheet: at.key, area: { top: last + 1, bottom, left, right }, to: at.key, down: count - (next - last - 1), along: 0 } });
      throw new Unread("list_beside", `${addressOf(at.name, list.cells)} has ${next - last - 1} empty rows under it, and a row put in would part the list beside it, which goes on there: write the rows where there is room, as { cells, values }.`);
    }
    const from = this.#fromHere(at.name, `${count} rows under row ${last}`);
    for (const [n, row] of values.entries()) for (const [col, value] of row) this.#set(at.name, last + 1 + n, col, value, from, "ofList");
    for (let col = left; col <= right; col++) {
      const range = cellsSaid({ top: last + 1, bottom: last + count, left: col, right: col });
      // A table fills its formula columns itself, as its rows join it. A balance goes on from the row above, whatever its first row holds.
      const [own, over] = [last, last - 1].map((row) => at.cells.get(row, col));
      const formula = list.table === null && own?.role === "own" && (last <= list.first + 1 || over?.formula?.relative === own.formula?.relative) ? own.formula?.stored : undefined;
      if (formula !== undefined)
        for (const [n, row] of values.entries()) {
          const text = row.has(col) ? null : translateFormula(formula, { row: last, col }, { row: last + 1 + n, col });
          if (text !== null) this.#set(at.name, last + 1 + n, col, `=${shownFormula(text.text)}`, from, "ofList");
        }
      if (!at.protected) this.beside.push({ kind: "look", sheet: at.name, target: { range, like: cellSaid(last, col) }, from });
    }
  }

  #rowsAfter(rows: readonly BookRow[], after: string, once: unknown): void {
    const { sheet, area, whole } = this.#place(after);
    if (area === null || whole !== "rows" || area.top !== area.bottom)
      throw new Unread("row_unknown", `\`after\` names one row, as ${addressOf(sheet.name, "5:5")}.`);
    const row = area.top;
    const lists = listsOf(this.#model, sheet).filter((l) => (l.header ?? l.first) <= row && row <= l.last);
    // Of two side by side it is the only one whose headings, or as many columns, the rows have.
    const fitting = lists.length > 1 ? lists.filter((l) => this.#fits(l, rows)) : lists;
    const [list, second] = fitting.length > 0 ? fitting : lists;
    if (list === undefined || second !== undefined) {
      const ends = lists.find((l) => l.last === row);
      const how = ends === undefined ? `put it in with { into: "${sheet.name}", text: "insert 1 row after ${row}" } and write its cells` : `rows go to the end of one of them with { rows, into: "${addressOf(sheet.name, ends.cells)}" }`;
      throw new Unread(list === undefined ? "list_unknown" : "list_unclear", `Row ${row} of ${sheet.name} is in ${list === undefined ? "no list, so its columns have no headings" : `${lists.length} lists side by side`}: ${how}.`);
    }
    const values = this.#onceOnly(list, this.#byColumn(list, rows), once);
    if (values.length > 0) this.#insert(list, row, values);
  }

  /** Rows put in after row `after`. One of a column that a formula runs down takes its value once the row is in. */
  #insert(list: List, after: number, rows: readonly ReadonlyMap<number, ValueInput>[]): void {
    const sheet = list.at.name;
    const filled = new Set(list.headings.flatMap((h, k) => (h.formula === null ? [] : [list.left + k])));
    const from = this.#fromHere(sheet, `${rows.length} rows after row ${after}`);
    const had = this.beside.find((e) => e.kind === "insert" && e.sheet === sheet && e.axis === "rows" && e.after === after);
    if (had !== undefined)
      throw new Unread("rows_twice", `Edit ${this.#from.get(had.from)} puts rows in under row ${after} already: give them all in one edit's \`rows\`.`);
    const values = rows.map((row) => Object.fromEntries([...row].filter(([col]) => !filled.has(col)).map(([col, v]) => [columnLetters(col), v])));
    this.beside.push({ kind: "insert", sheet, axis: "rows", after, count: rows.length, values, header: null, formula: null, numberFormat: null, ofList: true, from });
    for (const [n, row] of rows.entries()) for (const [col, v] of row) if (filled.has(col)) this.#set(sheet, after + 1 + n, col, v, from, after);
  }

  /** Refuses what changes the workbook's sheets where Protect Workbook is on. */
  #unlocked(): void {
    if (this.#now.locked)
      throw new Unread("protected_workbook", "Protect Workbook is on, so no sheet is added, renamed, moved or taken out: turn it off in Excel first.");
  }

  /** Refuses a name no sheet can have, or that this call gives twice. */
  #named(name: string): void {
    this.#unlocked();
    const why = nameWhy(this.#model, name);
    if (why === null && !/[\n\r]/u.test(name)) return;
    const said = why === null ? "it holds a line break" : NAME_WHY[why];
    throw new Unread("sheet_name_invalid", `"${name}" cannot name a sheet, as ${said}: "${freeName(this.#model, name.replace(/[\n\r]+/gu, " "))}" can.`);
  }

  #addSheet(name: string, { after, copyOf, empty }: Loose): void {
    this.#named(name);
    const of = isText(copyOf) ? this.#place(copyOf).sheet.name : null;
    const beside = isText(after) ? this.#place(after).sheet.name : (this.#model.sheets.at(-1)?.name ?? "");
    if (!PLAIN_NAME.test(name)) {
      const like = of === null ? {} : { like: { of, empty: empty === true } };
      return void this.beside.push({ kind: "tab", item: { add: name, after: beside }, ...like, from: this.#fromHere(name, `${name} added`) });
    }
    const line = `${name}${of === null ? "" : ` · copy of ${of}${empty === true ? ", figures empty" : ""}`}`;
    this.#file("book.md").after(this.#known(beside).at, this.#edit, line);
  }

  #renameSheet(name: string, to: string): void {
    const { sheet } = this.#place(name);
    // Its own name in other capitals is no other sheet's.
    if (to.toLowerCase() !== sheet.name.toLowerCase()) this.#named(to);
    else this.#unlocked();
    const line = this.#known(sheet.name);
    if (!PLAIN_NAME.test(to) || /[\n\r]/u.test(to))
      return void this.beside.push({ kind: "tab", item: { rename: sheet.name, to }, from: this.#fromHere(sheet.name, `${sheet.name} renamed to ${to}`) });
    const start = `${line.key}. ${line.line}`;
    this.#file("book.md").write(line.at, this.#edit, `${line.key}. ${to}${line.text.slice(start.length)}`);
  }
}

/** A name that a sheet's own line holds as it is: its words end at " · ", and a number before it is the line's. */
const PLAIN_NAME = /^(?!\d+\. )(?!\s)(?!.* · )(?!.*\s$).+$/u;
const NAME_WHY: Readonly<Record<NonNullable<ReturnType<typeof nameWhy>>, string>> = {
  empty: "it is empty",
  too_long: "it is longer than Excel's 31 characters",
  bad_character: "Excel takes none of : \\ / ? * [ ] in one",
  apostrophe: "it begins or ends with an apostrophe",
  reserved: "Excel keeps that name for itself",
  taken: "the workbook has a sheet of that name",
};

const saidValue = (v: ValueInput): string => (v === null ? "" : typeof v === "object" ? String(Object.values(v)[0]) : String(v));

/** A formula with its "=", which may be left out. */
function formulaGiven(text: string): string {
  const f = text.trim().replace(/^=/u, "").trim();
  if (f === "") throw new Unread("formula_unread", "The formula is empty: to empty a cell write { cell, value: null }.");
  return `=${f}`;
}

/** The edits as a save reads them. One that cannot be read is refused, and the others are planned without it. `hasRoom`: the edits that cells were moved for. */
export function planned(now: InMemory, edits: Numbered, reader: Reader, by: By, hasRoom: ReadonlySet<number> = new Set()): Planned {
  const plan = new Plan(now, edits, reader, by, hasRoom);
  const refused: Refusal[] = [];
  for (const [k, e] of edits)
    try {
      plan.read(k, e);
    } catch (error) {
      if (!(error instanceof Unread)) throw error;
      refused.push({ edit: k, code: error.code, said: error.message });
    }
  if (refused.length === 0) refused.push(...plan.onRemoved());
  return { files: refused.length > 0 ? new Map() : plan.files(), beside: plan.beside, refused, notes: plan.notes, room: plan.room, editOf: (from) => plan.editsOf(from)[0], editsOf: (from) => plan.editsOf(from), follow: (kept) => plan.follow(kept) };
}
