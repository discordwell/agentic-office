// Names given to cells or formulas, changed or taken out: written into the workbook before the call's other edits,
// which may use them, and every formula that uses one is worked out anew.
import { formulaCells, nameOf } from "@agentic-office/service/core/calc";
import { printTokens, storedFormula, tokenizeFormula } from "@agentic-office/service/core/formula";
import { namesSet, type NameSet } from "@agentic-office/service/core/sheet-write";
import { readWorkbook } from "@agentic-office/service/core/sml";
import { replaceParts } from "@agentic-office/service/core";
import { formatA1, parseA1, quoteSheet } from "@agentic-office/types";
import type { Refusal } from "../types.ts";
import { addressOf, cellSaid } from "./address.ts";
import type { Numbered } from "./plan.ts";
import type { Reader } from "./reader.ts";
import { workedOut, type InMemory } from "./session.ts";

export interface Named {
  readonly at: InMemory;
  /** The other edits. */
  readonly left: Numbered;
  /** The edit that asked for each name, in small letters. */
  readonly of: ReadonlyMap<string, number>;
}

/** Why Excel takes no such name; null for one it takes. */
function nameWhy(name: string): string | null {
  if (!/^[\p{L}_\\][\p{L}\p{N}_.\\?]*$/u.test(name)) return "it begins with a letter or _ and holds letters, digits, _ and points, with no space";
  if (name.length > 255) return "it is longer than 255 characters";
  if (parseA1(name).ok || /^(?:r|c|r\d*c\d*)$/iu.test(name)) return "it reads as a cell";
  return null;
}

/** What a name is to stand for, as a file holds it; or why it cannot. */
function standsFor(refers: string, at: InMemory): { readonly formula: string } | { readonly why: string } {
  const { model } = at.book;
  const place = refers.trim().startsWith("=") ? null : parseA1(refers.trim());
  if (place !== null) {
    if (!place.ok || place.sheet === null) return { why: `"${refers}" names no cells: they are named with their sheet, as "${quoteSheet(model.sheets[0]?.name ?? "Hires")}!B2:B40", and a formula begins with "="` };
    const sheet = model.sheets.find((s) => s.name.toLowerCase() === place.sheet?.toLowerCase());
    if (sheet === undefined) return { why: `the workbook has no sheet ${place.sheet}` };
    return { formula: `${quoteSheet(sheet.name)}!${formatA1(place.range, null).replace(/([A-Z]+)?(\d+)?/gu, (_, c: string | undefined, r: string | undefined) => `${c === undefined ? "" : `$${c}`}${r === undefined ? "" : `$${r}`}`)}` };
  }
  const stored = storedFormula(refers.trim().slice(1).trim());
  const read = tokenizeFormula(stored);
  if (stored === "" || !read.ok) return { why: `"${refers}" is no formula Excel reads` };
  const bare = read.tokens.list.find((k) => k.kind === "ref" && k.prefix === null && (k.target.kind === "cell" || k.target.kind === "area" || k.target.kind === "rows" || k.target.kind === "cols"));
  if (bare !== undefined) return { why: `${read.tokens.text.slice(bare.start, bare.end)} in it says no sheet, and a name is used on any: write it with its sheet` };
  const lost = read.tokens.list.find((k) => k.kind === "ref" && k.prefix?.book === null && k.prefix.first !== null && k.prefix.first !== "" && !model.sheets.some((s) => s.name.toLowerCase() === (k.prefix?.first ?? "").toLowerCase()));
  return lost === undefined ? { formula: printTokens(read.tokens) } : { why: `the workbook has no sheet ${read.tokens.text.slice(lost.start, lost.end).split("!")[0] ?? ""}` };
}

/** The file with the names the edits give, and the edits that are left; or the refusals. */
export async function withNames(from: InMemory, edits: Numbered, reader: Reader, limitMs: number): Promise<Named | { readonly refused: Refusal[] }> {
  const own = edits.flatMap(([k, e]) => ("name" in e && "refers" in e ? [{ k, name: e.name, refers: e.refers }] : []));
  if (own.length === 0) return { at: from, left: edits, of: new Map() };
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
    return [...cells, ...model.names.filter((n) => reads(n.formula)).map((n) => `the name ${n.name}`)];
  };
  for (const { k, name, refers } of own) {
    const no = (code: string, said: string): void => void refused.push({ edit: k, code, said });
    if (typeof name !== "string" || (refers !== null && typeof refers !== "string")) {
      no("edit_unread", '`name` is a name and `refers` what it stands for, as "Hires!B2:B40" or "=0.19", or null to take the name out.');
      continue;
    }
    const had = model.names.find((n) => n.scope === null && n.name.toLowerCase() === name.toLowerCase());
    const [why, to] = [nameWhy(name), refers === null ? null : standsFor(refers, from)];
    if (of.has(name.toLowerCase())) no("name_twice", `Edit ${of.get(name.toLowerCase())} gives the name ${name} already.`);
    else if (refers === null && had !== undefined && users(name).length > 0) {
      const [first = "", ...more] = users(name);
      no("name_used", `${had.name} is read by ${first}${more.length === 0 ? "" : ` and ${more.length} more`}: write ${more.length === 0 ? "that" : "those"} another way first, in a call of its own.`);
    } else if (refers === null && had === undefined) no("name_unknown", `The workbook has no name ${name}.`);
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
  const { at } = await workedOut(from, reader, (c) => c.cached === null || (c.formula !== null && uses(c.formula.stored, c.at.sheet)), limitMs, { doc: made.doc, model: read.model });
  return { at, left: edits.filter(([k]) => !own.some((x) => x.k === k)), of };
}
