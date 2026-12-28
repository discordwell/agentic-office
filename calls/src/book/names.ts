// Names given to cells or formulas, changed or taken out: written into the workbook before the call's other edits,
// which may use them, and every formula that uses one is worked out anew.
import { formulaCells, nameOf, type AsOfWhich } from "@agentic-office/service/core/calc";
import { printWith, refText, storedFormula, tokenizeFormula, type Target, type Token } from "@agentic-office/service/core/formula";
import { checkFormula } from "@agentic-office/service/core/sheet-ops";
import { namesSet, type NameSet } from "@agentic-office/service/core/sheet-write";
import { readWorkbook, type WorkbookModel } from "@agentic-office/service/core/sml";
import { replaceParts } from "@agentic-office/service/core";
import { formatA1, parseA1, quoteSheet } from "@agentic-office/types";
import type { Note, Refusal } from "../types.ts";
import { addressOf, cellSaid, cellsSaid } from "./address.ts";
import type { Numbered } from "./plan.ts";
import type { Reader } from "./reader.ts";
import { refusalSaid, sentence } from "./said.ts";
import { workedOut, type InMemory } from "./session.ts";

export interface Named {
  readonly at: InMemory;
  /** The other edits. */
  readonly left: Numbered;
  /** The edit that asked for each name, in small letters. */
  readonly of: ReadonlyMap<string, number>;
  /** Of the formulas that read these names, those that ao cannot work out. */
  readonly notes: readonly Note[];
}

/** Why Excel takes no such name; null for one it takes. */
function nameWhy(name: string): string | null {
  if (!/^[\p{L}_\\][\p{L}\p{N}_.\\?]*$/u.test(name)) return "it begins with a letter or _ and holds letters, digits, _ and points, with no space";
  if (name.length > 255) return "it is longer than 255 characters";
  if (parseA1(name).ok || /^(?:r|c|r\d*c\d*)$/iu.test(name)) return "it reads as a cell";
  return null;
}

/** What a name is to stand for, as a file holds it; or why it cannot. */
function standsFor(refers: string, model: WorkbookModel): { readonly formula: string } | { readonly why: string } {
  const place = refers.trim().startsWith("=") ? null : parseA1(refers.trim());
  if (place !== null) {
    if (!place.ok || place.sheet === null) return { why: `"${refers}" names no cells: they are named with their sheet, as "${quoteSheet(model.sheets[0]?.name ?? "Hires")}!B2:B40", and a formula begins with "="` };
    const sheet = model.sheets.find((s) => s.name.toLowerCase() === place.sheet?.toLowerCase());
    if (sheet === undefined) return { why: `the workbook has no sheet ${place.sheet}` };
    return { formula: `${quoteSheet(sheet.name)}!${formatA1(place.range, null).replace(/([A-Z]+)?(\d+)?/gu, (_, c: string | undefined, r: string | undefined) => `${c === undefined ? "" : `$${c}`}${r === undefined ? "" : `$${r}`}`)}` };
  }
  const typed = refers.trim();
  const [first] = model.sheets;
  const read = tokenizeFormula(typed.slice(1).trim());
  if (typed.length < 2 || first === undefined || !read.ok) return { why: `"${refers}" is no formula Excel reads` };
  const bare = read.tokens.list.find((k) => isPlace(k) && k.prefix === null);
  if (bare !== undefined) return { why: `${read.tokens.text.slice(bare.start, bare.end)} in it says no sheet, and a name is used on any: write it with its sheet` };
  const check = (formula: string): ReturnType<typeof checkFormula> => checkFormula(formula, { sheet: first.key, row: 1, col: 1 }, model, "the name", undefined, 1, true);
  // Cells in several places, parted by commas, are what a name may stand for and no cell's formula.
  const places = read.tokens.list.filter((k) => k.kind !== "space").every((k, n) => (n % 2 === 0 ? isPlace(k) : k.kind === "comma")) && read.tokens.list.some((k) => k.kind === "comma");
  const checked = places ? { ok: true as const, stored: printWith(read.tokens, () => null) } : check(typed);
  // A name may stand for a whole column, which no cell's formula fills.
  const isWhole = !checked.ok && checked.reason.code === "formula_invalid" && checked.reason.problem === "fills_whole_lines";
  if (!checked.ok && !isWhole) return { why: refusalSaid(checked.reason).replace(/\.$/u, "") };
  const stored = tokenizeFormula(checked.ok ? checked.stored : storedFormula(read.tokens.text));
  if (!stored.ok) return { why: `"${refers}" is no formula Excel reads` };
  // A reference with no $ at all would count from whichever cell uses the name: it means these cells.
  return { formula: printWith(stored.tokens, (k) => refText(k.prefix, fixed(k.target))) };
}

const isPlace = (k: Token): k is Extract<Token, { kind: "ref" }> => k.kind === "ref" && ["cell", "area", "rows", "cols"].includes(k.target.kind);

/** A reference with a $ before each of its parts, where it has none. */
function fixed(t: Target): Target {
  const cell = <C extends { readonly row: { readonly abs: boolean }; readonly col: { readonly abs: boolean } }>(c: C): C => ({ ...c, row: { ...c.row, abs: true }, col: { ...c.col, abs: true } });
  const isFree = (c: { readonly row: { readonly abs: boolean }; readonly col: { readonly abs: boolean } }): boolean => !c.row.abs && !c.col.abs;
  if (t.kind === "cell") return isFree(t.a) ? { ...t, a: cell(t.a) } : t;
  if (t.kind === "area") return isFree(t.a) && isFree(t.b) ? { ...t, a: cell(t.a), b: cell(t.b) } : t;
  if (t.kind === "rows" || t.kind === "cols") return !t.a.abs && !t.b.abs ? { ...t, a: { ...t.a, abs: true }, b: { ...t.b, abs: true } } : t;
  return t;
}

/** The file with the names the edits give, and the edits that are left; or the refusals. */
export async function withNames(from: InMemory, edits: Numbered, reader: Reader, limitMs: number): Promise<Named | { readonly refused: Refusal[] }> {
  const own = edits.flatMap(([k, e]) => ("name" in e && "refers" in e ? [{ k, name: e.name, refers: e.refers }] : []));
  if (own.length === 0) return { at: from, left: edits, of: new Map(), notes: [] };
  const refused: Refusal[] = [];
  const sets: NameSet[] = [];
  const of = new Map<string, number>();
  const { doc, model } = from.book;
  /** The formulas and names that read a name themselves. */
  const users = (name: string): string[] => {
    const reads = (formula: string): boolean => {
      const t = tokenizeFormula(formula);
      return t.ok && t.tokens.list.some((x) => x.kind === "ref" && x.target.kind === "name" && x.target.name.toLowerCase() === name.toLowerCase());
    };
    const cells = formulaCells(model).filter((c) => c.formula !== null && reads(c.formula.stored)).map((c) => addressOf(model.sheets.find((s) => s.key === c.at.sheet)?.name ?? "", cellSaid(c.at.row, c.at.col)));
    const beside = model.sheets.flatMap((s) => [
      ...s.conditional.filter((c) => c.rules.some((x) => x.formulas.some(reads))).map((c) => `the colour rule on ${addressOf(s.name, c.at.map(cellsSaid).join(" "))}`),
      ...s.validations.filter((v) => [v.formula1, v.formula2 ?? ""].some(reads)).map((v) => `the rule for what may be typed into ${addressOf(s.name, v.at.map(cellsSaid).join(" "))}`),
      ...s.charts.filter((c) => c.series.some((x) => [x.name, x.values, x.categories].some((f) => f !== null && reads(f)))).map((c) => `chart ${c.n} on ${s.name}`),
    ]);
    return [...cells, ...beside, ...model.names.filter((n) => reads(n.formula)).map((n) => `the name ${n.name}`)];
  };
  // A name may use another one that the call gives.
  const given = own.flatMap(({ name, refers }) => (typeof name === "string" && refers !== null && !model.names.some((n) => n.name.toLowerCase() === name.toLowerCase()) ? [{ name, scope: null, formula: "0", refs: [], hidden: false, builtin: null, src: { start: 0, end: 0 } }] : []));
  const known: WorkbookModel = { ...model, names: [...model.names, ...given] };
  for (const { k, name, refers } of own) {
    const no = (code: string, said: string): void => void refused.push({ edit: k, code, said });
    if (typeof name !== "string" || (refers !== null && typeof refers !== "string")) {
      no("edit_unread", '`name` is a name and `refers` what it stands for, as "Hires!B2:B40" or "=0.19", or null to take the name out.');
      continue;
    }
    const had = model.names.find((n) => n.scope === null && n.name.toLowerCase() === name.toLowerCase());
    const alone = had === undefined ? model.sheets.find((s) => model.names.some((n) => n.scope === s.key && n.name.toLowerCase() === name.toLowerCase())) : undefined;
    const [why, to] = [nameWhy(name), refers === null ? null : standsFor(refers, known)];
    if (of.has(name.toLowerCase())) no("name_twice", `Edit ${of.get(name.toLowerCase())} gives the name ${name} already.`);
    else if (refers === null && had !== undefined && users(name).length > 0) {
      const [first = "", ...more] = users(name);
      no("name_used", `${had.name} is read by ${first}${more.length === 0 ? "" : ` and ${more.length} more`}: write ${more.length === 0 ? "that" : "those"} another way first, in a call of its own.`);
    } else if (alone !== undefined) no("name_of_sheet", `${name} is a name of the sheet ${alone.name} alone, which Excel's Name Manager changes: give another one for the whole workbook.`);
    else if (refers === null && had === undefined) no("name_unknown", `The workbook has no name ${name}.`);
    else if (why !== null) no("name_unfit", `"${name}" is no name Excel takes: ${why}.`);
    else if (model.sheets.some((s) => s.tables.some((t) => t.name.toLowerCase() === name.toLowerCase()))) no("name_taken", `${name} is the name of a table.`);
    else if (to !== null && "why" in to) no("formula_invalid", `${name} cannot stand for that: ${to.why}.`);
    else {
      of.set(name.toLowerCase(), k);
      sets.push({ name: had?.name ?? name, formula: to === null ? null : to.formula });
    }
  }
  if (refused.length > 0) return { refused };
  const made = replaceParts(doc, namesSet(doc, model, sets));
  const read = made.ok ? readWorkbook(made.doc) : null;
  if (!made.ok || read?.ok !== true) return { refused: [{ edit: own[0]?.k ?? null, code: "core_fault", said: "The names could not be written, which is a fault of ao and not of the edit." }] };
  const uses = (formula: string, on: number, deep = 0): boolean => {
    const t = tokenizeFormula(formula);
    return t.ok && deep < 12 && t.tokens.list.some((k) => {
      if (k.kind !== "ref" || k.target.kind !== "name") return false;
      if (of.has(k.target.name.toLowerCase())) return true;
      const n = nameOf(model, k.target.name, on as (typeof model.sheets)[number]["key"]);
      return n !== undefined && uses(n.formula, on, deep + 1);
    });
  };
  const reads: AsOfWhich = (c) => c.formula !== null && uses(c.formula.stored, c.at.sheet);
  const { at, older } = await workedOut(from, reader, formulaCells(read.model).filter((c) => c.cached === null || reads(c, read.model)).map((c) => c.at), limitMs, { doc: made.doc, model: read.model }, reads);
  const still = [...older].filter(([, why]) => why.code !== "no_value");
  const [first, ...more] = still;
  const notes: Note[] = first === undefined ? [] : [{ code: "values_kept", line: first[0], said: `${more.length === 0 ? `The formula in ${first[0]} reads a name that stands for something else now, and keeps` : `${still.length} formulas read a name that stands for something else now, the first in ${first[0]}, and keep`} the value it had: ${sentence(first[1].why)} Excel works it out as it opens the file.` }];
  return { at, left: edits.filter(([k]) => !own.some((x) => x.k === k)), of, notes };
}
