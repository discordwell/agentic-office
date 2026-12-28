// What stands in an OpenDocument workbook (.ods): each sheet's values, the formulas, its notes, and the workbook's
// pictures, charts, text boxes and names. Cells and rows alike are written once with how often they stand there.
import type { CellValue, ErrorValue } from "@agentic-office/contracts";
import { isOwnName, place, type BookCell, type BookSheet, type BookStands } from "./book-types.ts";
import { isElsewhere, odfParts, UNSHOWN } from "./odf.ts";
import type { OldRead } from "./types.ts";
import { walkXml } from "./walk.ts";
import { wordsIn } from "./words.ts";

type Attr = (name: string) => string | undefined;

const DAY_MS = 86_400_000;
const ERROR = /^#(?:NULL!|DIV\/0!|VALUE!|REF!|NAME\?|NUM!|N\/A)$/u;
const isError = (s: string): s is ErrorValue => ERROR.test(s);
const PASSED = new Set([...UNSHOWN, "table:tracked-changes"]);
/** A drawing's kinds that hold words of their own. */
const SHAPE = /^draw:(?:text-box|custom-shape|rect|ellipse|line|polygon|path)$/u;

/** A day as its number, counted from 30 December 1899, and a time of day as a part of one. */
function dayNumber(iso: string): number | null {
  const m = /^(-?\d+)-(\d\d)-(\d\d)(?:T(\d\d):(\d\d):(\d\d(?:\.\d+)?))?/u.exec(iso);
  if (m === null) return null;
  const days = (Date.UTC(Number(m[1]), Number(m[2]) - 1, Number(m[3])) - Date.UTC(1899, 11, 30)) / DAY_MS;
  return days + (Number(m[4] ?? 0) * 3600 + Number(m[5] ?? 0) * 60 + Number(m[6] ?? 0)) / 86_400;
}

function lengthNumber(iso: string): number | null {
  const m = /^(-?)P(?:(\d+)D)?T?(?:(\d+)H)?(?:(\d+)M)?(?:([\d.]+)S)?/u.exec(iso);
  if (m === null) return null;
  const n = Number(m[2] ?? 0) + (Number(m[3] ?? 0) * 3600 + Number(m[4] ?? 0) * 60 + Number(m[5] ?? 0)) / 86_400;
  return m[1] === "-" ? -n : n;
}

/** What a cell holds by its attributes, and by its words where it is a text; null for an empty one. */
function valueOf(attr: Attr, words: string): CellValue | null {
  const type = attr("calcext:value-type") ?? attr("office:value-type");
  const asNumber = (n: number | null): CellValue | null => (n === null ? null : { kind: "number", n });
  if (type === "error" || (type === "string" && isError(words) && attr("table:formula") !== undefined))
    return { kind: "error", e: isError(words) ? words : "#VALUE!" };
  if (type === "float" || type === "percentage" || type === "currency") return asNumber(Number(attr("office:value")));
  if (type === "date") return asNumber(dayNumber(attr("office:date-value") ?? ""));
  if (type === "time") return asNumber(lengthNumber(attr("office:time-value") ?? ""));
  if (type === "boolean") return { kind: "bool", b: attr("office:boolean-value") === "true" };
  const s = attr("office:string-value") ?? words;
  return s === "" ? null : { kind: "text", s };
}

/** The cell being read: its paragraphs' words, and those of a note on it. */
interface Open {
  readonly attr: Attr;
  readonly times: number;
  readonly lines: string[];
  readonly note: string[] | null;
}

interface MutableSheet {
  readonly name: string;
  readonly hidden: boolean;
  readonly cells: Map<string, BookCell>;
  readonly notes: Map<string, string>;
  readonly clock: ReadonlySet<string>;
}

class OdsReader {
  readonly sheets: MutableSheet[] = [];
  readonly names: string[] = [];
  readonly boxes: string[] = [];
  readonly #hiddenStyles: ReadonlySet<string>;
  pictures = 0;
  charts = 0;
  linked = 0;
  others = new Set<string>();
  /** The sheet being read; null in the copy the file keeps of another file's. */
  #sheet: MutableSheet | null = null;
  #row = 0;
  #rowTimes = 1;
  #col = 0;
  #cell: Open | null = null;
  #inNote = false;
  #inWords = 0;
  #shapes = 0;
  #framed = 0;
  /** Cells of the row being read, put down once for each time it stands there. */
  #held: { readonly col: number; readonly cell: BookCell | null; readonly note: string | null }[] = [];

  constructor(hiddenStyles: ReadonlySet<string>) {
    this.#hiddenStyles = hiddenStyles;
  }

  open(name: string, attr: Attr): boolean {
    if (PASSED.has(name)) return false;
    const times = (of: string): number => Number(attr(`table:number-${of}-repeated`) ?? 1);
    if (name === "table:table") this.#table(attr);
    else if (name === "table:table-source") this.#isCopy();
    else if (name === "table:table-row") [this.#row, this.#rowTimes, this.#col, this.#held] = [this.#row + this.#rowTimes, times("rows"), 0, []];
    else if (name === "table:table-cell" || name === "table:covered-table-cell")
      this.#cell = { attr, times: times("columns"), lines: [], note: null };
    else if (name === "office:annotation") [this.#cell, this.#inNote] = [this.#cell === null ? null : { ...this.#cell, note: [] }, true];
    else if (name === "text:p") {
      this.#inWords++;
      this.#line();
    }
    else if (name === "text:s") this.text(" ".repeat(Number(attr("text:c") ?? 1)));
    else if (name === "text:line-break") this.text("\n");
    else if (name === "table:named-range") this.#name(attr);
    else return this.#drawing(name, attr);
    return true;
  }

  #name(attr: Attr): void {
    const [name, use] = [attr("table:name") ?? "", attr("table:range-usable-as") ?? ""];
    if (!isOwnName(name) && !use.split(" ").includes("hidden")) this.names.push(name.toLowerCase());
  }

  /** The sheet begun last is a copy the file keeps of another file's. */
  #isCopy(): void {
    this.sheets.pop();
    this.#sheet = null;
  }

  #table(attr: Attr): void {
    const hidden = this.#hiddenStyles.has(attr("table:style-name") ?? "");
    [this.#row, this.#rowTimes] = [0, 1];
    this.#sheet = { name: attr("table:name") ?? "", hidden, cells: new Map(), notes: new Map(), clock: new Set() };
    this.sheets.push(this.#sheet);
  }

  #drawing(name: string, attr: Attr): boolean {
    if (SHAPE.test(name)) this.#shapes++;
    if (name === "draw:frame") this.#framed = 0;
    if (name === "draw:object") {
      this.charts++;
      this.#framed = 1;
      return false;
    }
    if (name === "draw:image" && ++this.#framed === 1) {
      this.pictures++;
      if (isElsewhere(attr("xlink:href"))) this.linked++;
    }
    return true;
  }

  #line(): void {
    if (this.#shapes > 0) this.boxes.push(" ");
    else if (this.#inNote) this.#cell?.note?.push("");
    else this.#cell?.lines.push("");
  }

  text(s: string): void {
    // Between two elements a file set in lines for a person has blanks.
    if (this.#inWords === 0) return;
    if (this.#shapes > 0) {
      this.boxes.push(s);
      return;
    }
    const lines = this.#inNote ? this.#cell?.note : this.#cell?.lines;
    if (lines !== undefined && lines !== null && lines.length > 0) lines[lines.length - 1] += s;
  }

  close(name: string): void {
    if (name === "text:p") this.#inWords--;
    if (SHAPE.test(name)) this.#shapes--;
    else if (name === "office:annotation") this.#inNote = false;
    else if (name === "table:table-cell" || name === "table:covered-table-cell") this.#putCell();
    else if (name === "table:table-row") this.#putRow();
  }

  #putCell(): void {
    const c = this.#cell;
    if (c === null) return;
    const formula = c.attr("table:formula")?.replace(/^(?:of|oooc|msoxl):/u, "") ?? null;
    const value = valueOf(c.attr, c.lines.join("\n"));
    if (formula !== null) for (const m of formula.matchAll(/'([a-z]+:[^']+)'#/giu)) this.others.add(m[1] ?? "");
    const cell = value === null ? null : { value, formula };
    for (let k = 1; k <= c.times && (cell !== null || c.note !== null); k++)
      this.#held.push({ col: this.#col + k, cell, note: c.note?.join("\n") ?? null });
    this.#col += c.times;
    this.#cell = null;
  }

  #putRow(): void {
    const sheet = this.#sheet;
    if (sheet === null || this.#held.length === 0) return;
    for (let k = 0; k < this.#rowTimes; k++)
      for (const { col, cell, note } of this.#held) {
        if (cell !== null) sheet.cells.set(place(this.#row + k, col), cell);
        if (note !== null) sheet.notes.set(place(this.#row + k, col), note);
      }
  }
}

/** The styles of sheets that are hidden: the display of a table's properties. */
function hiddenStyles(xml: string): Set<string> {
  const out = new Set<string>();
  let style = "";
  walkXml(xml, {
    open(name, attr) {
      if (name === "office:body") return false;
      if (name === "style:style") style = attr("style:name") ?? "";
      if (name === "style:table-properties" && attr("table:display") === "false") out.add(style);
      return true;
    },
    close: () => undefined,
    text: () => undefined,
  });
  return out;
}

export function odsStands(bytes: Uint8Array): OldRead<BookStands> {
  const odf = odfParts(bytes);
  if (!odf.ok) return odf.read;
  const reader = new OdsReader(hiddenStyles(odf.parts.content));
  const ok = walkXml(odf.parts.content, {
    open: (name, attr) => reader.open(name, attr),
    close: (name) => reader.close(name),
    text: (s) => reader.text(s),
  });
  if (!ok) return { kind: "unread", why: "its content.xml is damaged" };
  const sheets: BookSheet[] = reader.sheets;
  return {
    kind: "read",
    stands: {
      sheets,
      from1904: false,
      pictures: reader.pictures,
      charts: reader.charts,
      boxes: wordsIn(reader.boxes.join("")),
      names: reader.names,
      linked: reader.linked,
      others: reader.others.size,
      macros: odf.parts.macros,
    },
  };
}
