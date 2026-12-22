// The lines of cells a workbook's formulas look along, by what their cells hold, and what a line calls a thing since a
// save that called it by another word before.
import type { CellAt, RangeAt } from "@agentic-office/types";
import { formatA1 } from "@agentic-office/types";
import { takes, validationAt, valueOf } from "../../core/regions/index.ts";
import type { CellModel, SheetModel, WorkbookModel } from "../../core/sml/index.ts";
import { soughtIn, type Asks, type Sought } from "./sought.ts";

export type Value = Sought["value"];

/** Cells of lines read for one check; past them none more is said to be missing. */
const CELLS = 1_000_000;

export const wordOf = (v: Value): string => (v.kind === "number" ? String(v.n) : v.s);
/** A value as a lookup tells it from others: capitals aside, a number from its text. */
const keyOf = (v: Value, strict: boolean): string => `${strict ? v.kind : ""} ${wordOf(v).toLowerCase()}`;
export const plain = (s: string): string => s.replace(/[\s\u00a0]+/gu, " ").trim();
export const lineKey = (r: RangeAt): string => [r.sheet, r.top, r.left, r.bottom, r.right].join(" ");
/** The column or the row a line is part of. */
export const laneOf = (r: RangeAt): string => (r.left === r.right ? `${r.sheet} column ${r.left}` : `${r.sheet} row ${r.top}`);

/** The cells of each line of a workbook, by what they hold. */
export class Lines {
  readonly model: WorkbookModel;
  readonly #known = new Map<string, ReadonlyMap<string, readonly CellModel[]>>();
  readonly #found = new Map<string, unknown>();
  #read = 0;
  #sought: readonly Sought[] | null = null;

  constructor(model: WorkbookModel) {
    this.model = model;
  }

  /** What stands in the line, by `key`; null once too many cells were read. */
  #by(line: RangeAt, kind: string, key: (v: Value) => string): ReadonlyMap<string, readonly CellModel[]> | null {
    const name = `${kind} ${lineKey(line)}`;
    const known = this.#known.get(name);
    if (known !== undefined) return known;
    this.#read += (line.bottom - line.top + 1) * (line.right - line.left + 1);
    if (this.#read > CELLS) return null;
    const out = Map.groupBy(this.cells(line), (c) => {
      const v = valueOf(c);
      return v?.kind === "text" || v?.kind === "number" ? key(v) : "";
    });
    this.#known.set(name, out);
    return out;
  }

  /** What `find` gives for a line and a word, worked out once: a column's every row looks for the same. */
  once<T>(name: string, find: () => T): T {
    if (!this.#found.has(name)) this.#found.set(name, find());
    return this.#found.get(name) as T;
  }

  /** What each formula of the workbook looks for. */
  get sought(): readonly Sought[] {
    return (this.#sought ??= soughtIn(this.model));
  }
  /** Whether what a formula looks for is there; so it is of a line that was not read. */
  finds(s: Asks): boolean {
    return this.having(s.line, s.value, s.strict)?.length !== 0;
  }

  sheet(line: Pick<RangeAt, "sheet">): SheetModel | undefined {
    return this.model.sheets.find((s) => s.key === line.sheet);
  }

  cells(line: RangeAt): CellModel[] {
    const sheet = this.sheet(line);
    const out: CellModel[] = [];
    for (let row = line.top; row <= line.bottom; row++)
      for (let col = line.left; col <= line.right; col++) {
        const c = sheet?.cells.get(row, col);
        if (c !== undefined) out.push(c);
      }
    return out;
  }

  /** The cells that hold the value; null where the line was not read. */
  having(line: RangeAt, v: Value, strict: boolean): readonly CellModel[] | null {
    const all = this.#by(line, strict ? "strict" : "any", (x) => keyOf(x, strict));
    return all === null ? null : (all.get(keyOf(v, strict)) ?? []);
  }

  /** Those that hold it but for its blanks, or as a text of the number it is. */
  near(line: RangeAt, v: Value): readonly CellModel[] {
    return this.#by(line, "plain", (x) => plain(wordOf(x)).toLowerCase())?.get(plain(wordOf(v)).toLowerCase()) ?? [];
  }

  a1(at: CellAt): string {
    return formatA1({ top: at.row, bottom: at.row, left: at.col, right: at.col }, this.sheet(at)?.name ?? null);
  }

  area(line: RangeAt): string {
    return formatA1(line, this.sheet(line)?.name ?? null);
  }
}

/** Another word for `was`, or null: what the cells that said it say now. */
export interface Renamed {
  readonly word: string;
  /** Every one of them says it, and more than one. */
  readonly all: boolean;
}

/** What else stands in the row of a cell of a column, or in the column of one of a header row. */
function besides(lines: Lines, line: RangeAt, { row, col }: CellAt): string[] {
  const sheet = lines.sheet(line);
  const own = (c: CellModel): string[] => {
    const v = c.formula === null ? valueOf(c) : null;
    return v?.kind === "text" || v?.kind === "number" ? [wordOf(v)] : [];
  };
  if (line.left === line.right) return (sheet?.cells.row(row) ?? []).filter((c) => c.at.col !== col).flatMap(own);
  const rows = Array.from({ length: 20 }, (_, k) => sheet?.cells.get(row + 1 + k, col));
  return rows.flatMap((c) => (c === undefined ? [] : own(c)));
}

const askKey = ({ line, value, strict }: Asks): string => `${lineKey(line)} ${keyOf(value, strict)}`;

/** What the cells of the line that held the value hold since: the cell with the same beside it, or at the same place. */
export const renamedIn = (was: Lines, now: Lines, from: Asks, to: Asks): Renamed | null =>
  now.once(`renamed ${askKey(from)} in ${lineKey(to.line)}`, () => renaming(was, now, from, to));

function renaming(was: Lines, now: Lines, from: Asks, to: Asks): Renamed | null {
  const held = was.having(from.line, from.value, from.strict) ?? [];
  const cells = now.cells(to.line);
  const by = Map.groupBy(cells, (c) => besides(now, to.line, c.at).join("\n"));
  const same = was.cells(from.line).length === cells.length;
  const words = held.map(({ at }) => {
    const mine = besides(was, from.line, at);
    const [one, ...others] = mine.length === 0 ? [] : (by.get(mine.join("\n")) ?? []);
    const cell = one !== undefined && others.length === 0 ? one : same ? now.sheet(to.line)?.cells.get(at.row, at.col) : undefined;
    const v = cell === undefined ? null : valueOf(cell);
    return v?.kind === "text" || v?.kind === "number" ? wordOf(v) : null;
  });
  const [word] = new Set(words.filter((w) => w !== null && plain(w) !== ""));
  if (word == null || words.some((w) => w !== null && w !== word)) return null;
  // =IF(B2>6,"Deep","Shallow") gives its other answer: no new name.
  if (held.some((c) => c.formula?.stored.toLowerCase().includes(`"${word.toLowerCase()}"`))) return null;
  const before = was.having(from.line, { kind: "text", s: word }, false) ?? [];
  return before.length > 0 ? null : { word, all: words.length > 1 && !words.includes(null) };
}

const STATE =
  /^(?:open|done|yes|no|ok|new|late|ready|sent|paid|due|draft|final|active|inactive|pending|live|lost|won|hold|on hold|in progress|to ?do|x|✓|✔|\p{L}+ed|not \p{L}+|offen|erledigt|bezahlt|fertig|ja|nein|neu|oui|non|payé|fait|sí|si|pagado|hecho|abierto|cerrado|klaar|betaald|open|gesloten|ge\p{L}+t)$/iu;
/** Under such a header, words for where a thing stands: "in review", "with the printer", "awaiting reply". */
const STAGE = /^(?:in|on|at|with|under|for|to|out|not|part|half|awaiting|waiting|needs?) \p{L}/iu;
const OF_STATES = /(?<!\p{L})(?:status|state|stage|phase|progress|done|paid|priority|result|outcome|stand|statut|état|estado|stato|erledigt|bezahlt)(?!\p{L})/iu;

/**
 * Whether the cells that held the value go from one state to the next where they hold `word` now: by the words, by a
 * drop-down that offered both, or by a header above them where a word of the column is one of a state. A header alone
 * tells nothing: "State" stands over what a thing is made of too.
 */
export const ofStates = (was: Lines, from: Asks, word: string): boolean =>
  was.once(`states ${askKey(from)} to ${word}`, () => goesOn(was, from, word));

function goesOn(was: Lines, from: Asks, word: string): boolean {
  const { sheet: key, left, top } = from.line;
  const sheet = was.sheet(from.line);
  const [first] = was.having(from.line, from.value, from.strict) ?? [];
  if (sheet === undefined || first === undefined) return false;
  const above = was.cells({ sheet: key, left, right: left, top: Math.max(1, top - 1), bottom: first.at.row - 1 });
  const textOf = (c: CellModel): string => {
    const v = valueOf(c);
    return v?.kind === "text" ? v.s : "";
  };
  const head = above.find((c) => OF_STATES.test(textOf(c)))?.at.row;
  const words = head === undefined ? [] : [word, ...was.cells(from.line).filter((c) => c.at.row > head).map(textOf)];
  const headed = words.some((w) => STATE.test(w) || STAGE.test(w));
  const drop = validationAt(sheet, first.at.row, first.at.col);
  const offered = drop !== null && takes(was.model, sheet, drop, { kind: "text", s: word }) !== false;
  return headed || offered || [wordOf(from.value), word].some((w) => STATE.test(w));
}
