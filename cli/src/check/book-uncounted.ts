// A list that formulas add up by the words of one of its columns, SUMIF(Hires!B2:B25, A2, …), where each word of the
// column had its formula, and one that was written since has none: a slip of the pen, "Punts" for "Punt", or a new name
// with no row in the summary. Its figures are in the list's total and in none of the parts. And the other way round, a
// word of the summary written anew that stands in no row of the list, so that its figure comes to 0. In a summary that is
// new, such a word where the list has one so like it that nobody meant another.
import { sheetsNow, type Finding } from "@agentic-office/service/ao/check";
import { callsOf, functionName, tokenizeFormula, type FormulaRef } from "@agentic-office/service/core/formula";
import { takes, validationAt } from "@agentic-office/service/core/regions";
import type { CellModel, SheetModel, WorkbookModel } from "@agentic-office/service/core/sml";
import { columnLetters, formatA1, type Area } from "@agentic-office/types";
import { oldOf } from "./book-columns.ts";
import { cellsOn, listed } from "./book-places.ts";
import type { BookLook } from "./parts.ts";

/** Which argument of each function is the first range it picks rows by, the words it asks for right behind it. */
const RANGE: Readonly<Record<string, number>> = { SUMIF: 0, COUNTIF: 0, AVERAGEIF: 0, SUMIFS: 1, COUNTIFS: 0, AVERAGEIFS: 1, MAXIFS: 1, MINIFS: 1 };
const ONE_RANGE = new Set(["SUMIF", "COUNTIF", "AVERAGEIF"]);
/** What is no plain word but a rule: ">10", "<>", "Pu*". */
const RULE = /^[<>=]|[*?~]/u;
/** Formulas read; a workbook with more is no summary of a few names. */
const MOST = 4000;
/** Words named; past these they are counted. */
const NAMED = 3;
/** Letters of a word that make it the beginning of another by no chance. */
const SHORT = 4;

interface Place {
  readonly sheet: SheetModel;
  readonly cell: CellModel;
}
/** A column that formulas pick rows by, and the words they ask for. */
interface Picked {
  readonly sheet: SheetModel;
  readonly col: number;
  top: number;
  bottom: number;
  /** The rows each formula reads, "6 19": two lists may stand one under the other, with others between them. */
  readonly spans: Set<string>;
  /** Each with the formula that asks for it, and the cell that holds it, null for one that stands in the formula. */
  readonly words: { readonly text: string; readonly at: Place | null; readonly by: Place }[];
  /** One asks by a rule, or for what a formula works out: which rows it takes is not known. */
  isOpen: boolean;
}

/** The one column of a sheet a reference reads. */
function columnOf(model: WorkbookModel, on: SheetModel, ref: FormulaRef | undefined): { readonly sheet: SheetModel; readonly area: Area } | null {
  const named = (key: SheetModel["key"] | null): SheetModel | undefined => (key === null ? on : model.sheets.find((s) => s.key === key));
  if (ref?.kind === "range" && ref.range.left === ref.range.right) {
    const sheet = named(ref.sheet);
    return sheet === undefined ? null : { sheet, area: ref.range };
  }
  if (ref?.kind === "whole_cols" && ref.first === ref.last) {
    const sheet = named(ref.sheet);
    return sheet === undefined ? null : { sheet, area: { top: 1, bottom: Infinity, left: ref.first, right: ref.first } };
  }
  if (ref?.kind !== "structured" || ref.column === null || ref.toColumn !== null || ref.item !== "data") return null;
  const lower = (t: string | null): string => (t ?? "").toLowerCase();
  const [found] = model.sheets.flatMap((sheet) => sheet.tables.flatMap((t) => (lower(t.name) === lower(ref.table) ? [{ sheet, t }] : [])));
  const k = found?.t.columns.findIndex((c) => lower(c.name) === lower(ref.column)) ?? -1;
  if (found === undefined || k < 0) return null;
  const { range, header, totals } = found.t;
  return { sheet: found.sheet, area: { top: range.top + (header ? 1 : 0), bottom: range.bottom - (totals ? 1 : 0), left: range.left + k, right: range.left + k } };
}

function pickedIn(model: WorkbookModel): Picked[] {
  const out = new Map<string, Picked>();
  const asking = model.sheets.flatMap((sheet) => sheet.cells.rowNumbers().flatMap((r) => sheet.cells.row(r).flatMap((cell) => (cell.formula?.functions.some((x) => RANGE[x] !== undefined) === true ? [{ sheet, cell }] : []))));
  if (asking.length > MOST) return [];
  for (const by of asking) {
    const refs = by.cell.formula?.refs ?? [];
    const read = tokenizeFormula(by.cell.formula?.stored ?? "");
    if (!read.ok) continue;
    const { list, text } = read.tokens;
    for (const call of callsOf(list)) {
      const func = list[call.func];
      const fn = func?.kind === "func" ? functionName(func.name) : "";
      const from = RANGE[fn];
      if (from === undefined) continue;
      const sole = (k: number): (typeof list)[number] | undefined => {
        const own = list.slice(...(call.args[k] ?? [0, 0])).filter((t) => t.kind !== "space");
        return own.length === 1 ? own[0] : undefined;
      };
      const refOf = (k: number): FormulaRef | undefined => {
        const one = sole(k);
        return one?.kind === "ref" ? refs.find((r) => r.span[0] >= one.start && r.span[1] <= one.end) : undefined;
      };
      for (let k = from; k + 1 < (ONE_RANGE.has(fn) ? 2 : call.args.length); k += 2) {
        const range = columnOf(model, by.sheet, refOf(k));
        if (range === null) continue;
        const { sheet, area } = range;
        const key = `${sheet.key} ${area.left}`;
        const picked = out.get(key) ?? { ...{ sheet, col: area.left, top: area.top, bottom: area.bottom }, spans: new Set<string>(), words: [], isOpen: false };
        out.set(key, picked);
        picked.spans.add(`${area.top} ${area.bottom}`);
        [picked.top, picked.bottom] = [Math.min(picked.top, area.top), Math.max(picked.bottom, area.bottom)];
        const [one, ref] = [sole(k + 1), refOf(k + 1)];
        const on = ref?.kind !== "cell" ? undefined : ref.sheet === null ? by.sheet : model.sheets.find((s) => s.key === ref.sheet);
        const cell = ref?.kind === "cell" ? on?.cells.get(ref.range.top, ref.range.left) : undefined;
        const at = on === undefined || cell === undefined || cell.formula !== null ? null : { sheet: on, cell };
        const word = one?.kind === "string" ? text.slice(one.start + 1, one.end - 1).replaceAll('""', '"') : at?.cell.input.kind === "text" ? at.cell.input.s : null;
        if (word === null || word.trim() === "" || RULE.test(word)) picked.isOpen = true;
        else picked.words.push({ text: word, at, by });
      }
    }
  }
  return [...out.values()].filter((p) => !p.isOpen);
}

const lower = (t: string): string => t.toLowerCase();
/** The column's typed words, each with its cell; `isWhole`: none of its cells is worked out by a formula. */
function wordsIn({ sheet, col, spans }: Picked): { readonly held: readonly { readonly text: string; readonly cell: CellModel }[]; readonly isWhole: boolean } {
  const read = [...spans].map((s) => s.split(" ").map(Number));
  const cells = sheet.cells.rowNumbers().flatMap((r) => (read.some(([top = 0, bottom = 0]) => r >= top && r <= bottom) ? (sheet.cells.get(r, col) ?? []) : []));
  return { held: cells.flatMap((cell) => (cell.input.kind === "text" && cell.formula === null && cell.input.s.trim() !== "" ? [{ text: cell.input.s, cell }] : [])), isWhole: cells.every((c) => c.formula === null) };
}
/** The heading over the column, which a range of the whole column takes in. */
const headOf = ({ sheet, col, top }: Picked): string => {
  for (const r of [top - 1, top]) {
    const input = sheet.cells.get(r, col)?.input;
    if (input?.kind === "text") return input.s;
  }
  return "";
};

const rangeOf = ({ sheet, col, top, bottom }: Picked): string =>
  Number.isFinite(bottom) ? formatA1({ top, left: col, bottom, right: col }, sheet.name) : `column ${columnLetters(col)} of "${sheet.name}"`;

/** "Punt" for "Punts", "punt " or "Pnut": the one word that differs in a letter or in spaces alone. */
function meant(text: string, words: readonly string[]): string | null {
  const bare = (t: string): string => lower(t).replace(/[^\p{L}\p{N}]+/gu, "");
  const near = (a: string, b: string): boolean => {
    if (a === b) return true;
    const [short, long] = a.length <= b.length ? [a, b] : [b, a];
    if (short.length < 4 || long.length - short.length > 1) return false;
    let k = 0;
    while (k < short.length && short[k] === long[k]) k++;
    return short.slice(k) === long.slice(k + 1) || (short.length === long.length && (short.slice(k + 1) === long.slice(k + 1) || (short[k] === long[k + 1] && short[k + 1] === long[k] && short.slice(k + 2) === long.slice(k + 2))));
  };
  const those = [...new Set(words)].filter((w) => near(bare(w), bare(text)));
  return those.length === 1 ? (those[0] ?? null) : null;
}

const quoted = (words: readonly string[]): string => {
  const own = [...new Set(words)];
  return own.length > NAMED ? `${own.slice(0, NAMED).map((w) => `"${w}"`).join(", ")} and ${own.length - NAMED} more` : listed(own.map((w) => `"${w}"`));
};
const placed = (at: readonly Place[]): string => listed([...Map.groupBy(at, (p) => p.sheet)].map(([s, ps]) => cellsOn(s.name, ps.map((p) => p.cell.at))));

/** Of a summary that is new: a word it asks for that no row of the list has, "Partly", beside "Part", which it asks for nowhere. */
function misspelt(model: WorkbookModel, p: Picked): Finding[] {
  const { held, isWhole } = wordsIn(p);
  if (!isWhole) return [];
  const asked = new Set(p.words.map((w) => lower(w.text)));
  const has = new Set(held.map((h) => lower(h.text)));
  const free = [...new Map(held.map((h) => [lower(h.text), h.text] as const)).values()].filter((t) => !asked.has(lower(t)) && t !== headOf(p));
  const range = rangeOf(p);
  const begins = (t: string, by: string): boolean => by.length >= SHORT && lower(t).startsWith(lower(by)) && !/\s/u.test(t.slice(by.length).trim());
  const list = held[0] === undefined ? null : validationAt(p.sheet, held[0].cell.at.row, p.col);
  const isOffered = (word: string): boolean => list?.type === "list" && takes(model, p.sheet, list, { kind: "text", s: word }) !== false;
  const none = Map.groupBy(p.words.filter((w) => !has.has(lower(w.text))), (w) => lower(w.text));
  // Where most have no row, the formulas look each of their own list up in one of a few.
  if (none.size * 2 > asked.size) return [];
  return [...none.values()].flatMap((ws): Finding[] => {
    const [w] = ws;
    // One code is as like another as can be.
    if (w === undefined || /\d/u.test(w.text)) return [];
    const near = free.filter((t) => meant(w.text, [t]) !== null || begins(t, w.text) || begins(w.text, t));
    const [word] = near;
    if (word === undefined || near.length !== 1 || isOffered(w.text)) return [];
    const by = placed([...new Map(ws.map((x) => [x.by.cell, x.by] as const)).values()]);
    return [
      {
        key: `asks for no row ${p.sheet.name} ${w.text}`,
        at: w.at === null ? by : placed([w.at]),
        seen: `it ${w.at === null ? "asks for" : "holds"} "${w.text}", which stands in no row of ${range}${w.at === null ? "" : `, where ${by} look${ws.length === 1 ? "s" : ""} for it`}: "${word}" stands there, and no formula asks for that`,
        fix: "Write the word as the list has it",
        rank: 1,
      },
    ];
  });
}

/**
 * Whether the formulas leave other words out on purpose: they count words typed in them, "Yes" and "Maybe", and nothing
 * adds these up, or a formula beside them has the rest, the whole list less theirs.
 */
function leavesOthers(p: Picked): boolean {
  const cells = [...new Set(p.words.map((w) => w.by.cell))];
  const own = [...new Set(p.words.map((w) => w.by.sheet))].flatMap((on) => on.cells.rowNumbers().flatMap((r) => on.cells.row(r).map((cell) => ({ on, cell }))));
  const readers = own.filter(({ cell }) => cell.formula !== null && !cells.includes(cell)).flatMap(({ on, cell }) => {
    const refs = (cell.formula?.refs ?? []).flatMap((r) => (r.kind === "range" || r.kind === "cell" ? [{ sheet: r.sheet ?? on.key, ...r.range }] : r.kind === "whole_cols" ? [{ sheet: r.sheet ?? on.key, top: 1, bottom: Infinity, left: r.first, right: r.last }] : []));
    const reads = cells.filter(({ at }) => refs.some((r) => r.sheet === at.sheet && r.top <= at.row && r.bottom >= at.row && r.left <= at.col && r.right >= at.col)).length;
    return reads === 0 ? [] : [{ reads, isRest: refs.some((r) => r.sheet === p.sheet.key && r.top <= p.top && r.bottom >= p.bottom) }];
  });
  const isCounted = p.words.every((w) => w.at === null && w.by.cell.formula?.functions.every((f) => /^COUNTIFS?$/iu.test(f)) === true);
  return readers.some((r) => r.isRest) || (isCounted && !readers.some((r) => r.reads > 1));
}

export function uncounted({ was, now }: BookLook): Finding[] {
  const all = pickedIn(now.model).filter((p) => new Set(p.words.map((w) => lower(w.text))).size > 1);
  if (all.length === 0) return [];
  const olds = was === null ? [] : pickedIn(was.model);
  const from = new Map(was === null ? [] : [...sheetsNow(was.model, now.model)].map(([a, b]) => [b, a] as const));
  /** Whether other words stood in the cell; rows that moved under a formula have a line of their own. */
  const isAnew = ({ sheet, cell }: Place): boolean => {
    const had = from.get(sheet);
    const before = had === undefined ? undefined : oldOf(had, sheet)(cell)?.input;
    return before?.kind === "text" && cell.input.kind === "text" && before.s !== cell.input.s;
  };
  return all.flatMap((p): Finding[] => {
    const head = headOf(p);
    const old = olds.find((o) => o.sheet === from.get(p.sheet) && (head === "" ? o.col === p.col : headOf(o) === head));
    if (old === undefined) return misspelt(now.model, p);
    const [had, has] = [wordsIn(old), wordsIn(p)];
    const missed = (at: Picked, held: typeof has.held): typeof has.held => held.filter((h) => h.text !== head && !at.words.some((w) => lower(w.text) === lower(h.text)));
    // One that left rows out on purpose may do so with the next.
    if (missed(old, had.held).length > 0) return [];
    const stood = new Set(had.held.map((h) => lower(h.text)));
    const none = missed(p, has.held);
    const fresh = none.filter(({ text, cell }) => {
      const rule = validationAt(p.sheet, cell.at.row, cell.at.col);
      return !stood.has(lower(text)) && (rule === null || takes(now.model, p.sheet, rule, { kind: "text", s: text }) !== false);
    });
    const range = rangeOf(p);
    const asked = p.words.map((w) => w.text);
    const out: Finding[] = [];
    if (fresh.length > 0) {
      const [first] = fresh;
      const one = fresh.length === 1;
      const as = new Set(fresh.map((f) => meant(f.text, asked)));
      const [word] = as;
      if ([...as].some((w) => w !== null) || !leavesOthers(p)) out.push({
        key: `uncounted ${p.sheet.name} ${[...new Set(fresh.map((f) => f.text))].join("|")}`,
        at: cellsOn(p.sheet.name, fresh.map((f) => f.cell.at)),
        seen: `${one ? "it holds" : "they hold"} ${quoted(fresh.map((f) => f.text))}, which no formula that picks the column's rows by their word asks for: ${placed(p.words.map((w) => w.by))} ask for ${quoted(asked)}, so ${one ? "this row is" : "these rows are"} in none of their figures`,
        fix: as.size === 1 && word != null && word !== first?.text ? `Write "${word}" there, or give the word a row of its own beside those formulas` : "Give the word a row of its own beside those formulas, or write it as one of them asks for it",
        rank: 1,
      });
    }
    const held = new Set(has.held.map((h) => lower(h.text)));
    const idle = has.isWhole ? p.words.filter((w) => w.at !== null && !held.has(lower(w.text)) && isAnew(w.at)) : [];
    const lost = [...new Set(none.filter((h) => stood.has(lower(h.text))).map((h) => h.text))];
    if (idle.length > 0 && lost.length > 0) {
      const at = [...new Map(idle.flatMap((w) => (w.at === null ? [] : [[w.at.cell, w.at] as const]))).values()];
      const one = at.length === 1;
      out.push({
        key: `asks for none ${p.sheet.name} ${[...new Set(idle.map((w) => w.text))].join("|")}`,
        at: placed(at),
        seen: `${one ? "it holds" : "they hold"} ${quoted(idle.map((w) => w.text))} now, which stands in no row of ${range}, where ${placed(idle.map((w) => w.by))} look${new Set(idle.map((w) => w.by.cell)).size === 1 ? "s" : ""} for it: ${quoted(lost)} still stand${lost.length === 1 ? "s" : ""} there and ${lost.length === 1 ? "is" : "are"} counted by none`,
        fix: "Write the word as the list has it, or change it in the list's rows too",
        rank: 1,
      });
    }
    return out;
  });
}
