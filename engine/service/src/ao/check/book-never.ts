// Tests in formulas whose answer is settled before any cell is read: a band asked for after a wider one that holds it,
// `IF(D2>200,"A",IF(D2>300,"B","C"))`; an OR that everything passes and an AND that nothing does; `20<D2<30`, which holds
// TRUE against 30; and a SUMIFS that asks one cell for two words. No error tells of any of them.
import type { CellValue } from "@agentic-office/contracts";
import { formatA1, type CellAt } from "@agentic-office/types";
import { childrenOf, inner, literalValue, Places } from "../../core/calc/index.ts";
import { functionName, type FormulaNode, type Tokens } from "../../core/formula/index.ts";
import { valueOf } from "../../core/regions/index.ts";
import type { CellModel, WorkbookModel } from "../../core/sml/index.ts";
import { treesIn } from "./book-lookups.ts";
import { cut, type Finding } from "./things.ts";

type Cells = (sheet: string, cells: readonly CellAt[]) => string;
type Value = number | string;
/** What a cell may hold: null for an empty one, which is equal to 0 and to "" alike. */
type Held = Value | null;
/** One test of one thing, `D2>200`: what is held against what. */
interface Test {
  readonly of: string;
  readonly op: string;
  readonly to: Value;
}
type Said = Pick<Finding, "seen" | "fix"> & { readonly why: string };

const OPS: Readonly<Record<string, (a: number) => boolean>> = { "=": (a) => a === 0, "<>": (a) => a !== 0, "<": (a) => a < 0, ">": (a) => a > 0, "<=": (a) => a <= 0, ">=": (a) => a >= 0 };
const TURNED: Readonly<Record<string, string>> = { "<": ">", ">": "<", "<=": ">=", ">=": "<=" };
/** Letters of a formula, or of what it gives, that are shown. */
const [SHOWN, GIVEN] = [70, 24];

const slice = (n: FormulaNode, t: Tokens): string => t.text.slice(t.list[n.from]?.start, t.list[n.to - 1]?.end).trim();
const nodes = (n: FormulaNode): FormulaNode[] => [n, ...childrenOf(n).flatMap(nodes)];
const typedIn = (n: FormulaNode, t: Tokens): Value | null => { const v = literalValue(inner(n), t); return v?.kind === "number" ? v.n : v?.kind === "text" ? v.s.toLowerCase() : null; };

/** Excel's order: any text is more than any number. */
const against = (held: Held, b: Value, a: Value = held ?? (typeof b === "number" ? 0 : "")): number => (typeof a === typeof b ? (a < b ? -1 : Number(a > b)) : typeof a === "string" ? 1 : -1);
const passes = (v: Held, { op, to }: Test): boolean => OPS[op]?.(against(v, to)) === true;
/** Values such that each answer the tests can give together is given for one of them. */
function samples(tests: readonly Test[]): Held[] {
  const ns = [...new Set(tests.flatMap(({ to }) => (typeof to === "number" ? [to] : [])))].toSorted((a, b) => a - b);
  const words = tests.flatMap(({ to }) => (typeof to === "string" ? [to] : []));
  const between = ns.flatMap((n, k) => [n, k + 1 < ns.length ? (n + (ns[k + 1] ?? n)) / 2 : n + 1]);
  return [null, (ns[0] ?? 0) - 1, ...between, ...words, ...words.map((w) => `${w}\uffff`), "\u0001"];
}

function testIn(n: FormulaNode, t: Tokens): Test | null {
  const x = inner(n);
  if (x.kind !== "binary" || OPS[x.op] === undefined) return null;
  const [left, right] = [typedIn(x.left, t), typedIn(x.right, t)];
  const [thing, to] = right === null ? [x.right, left] : [x.left, right];
  if (to === null || (left !== null && right !== null) || /RAND/iu.test(slice(thing, t))) return null;
  return { of: slice(inner(thing), t).replace(/[$\s]/gu, "").toUpperCase(), op: right === null ? (TURNED[x.op] ?? x.op) : x.op, to };
}
/** The tests of an AND or an OR on one thing. */
const together = (args: readonly (FormulaNode | null)[], t: Tokens): Test[][] => [...Map.groupBy(args.flatMap((a) => (a === null ? [] : (testIn(a, t) ?? []))), (x) => x.of).values()].filter((x) => x.length > 1);

/** Whether a value passes a test or an AND or OR of tests, all of one thing; null where more is asked. */
function answers(n: FormulaNode, t: Tokens): { readonly tests: readonly Test[]; readonly is: (v: Held) => boolean } | null {
  const one = testIn(n, t);
  if (one !== null) return { tests: [one], is: (v) => passes(v, one) };
  const x = inner(n);
  const name = x.kind === "call" ? functionName(x.name) : "";
  if (x.kind !== "call" || (name !== "AND" && name !== "OR")) return null;
  const tests = x.args.map((a) => (a === null ? null : testIn(a, t)));
  const known = tests.flatMap((a) => a ?? []);
  if (known.length !== tests.length || new Set(known.map((a) => a.of)).size !== 1) return null;
  return { tests: known, is: (v) => (name === "AND" ? known.every((a) => passes(v, a)) : known.some((a) => passes(v, a))) };
}

/** The tests of an IF with others in its last place, or of an IFS, in their order, each with what it gives. */
function askedInTurn(n: FormulaNode): { readonly test: FormulaNode; readonly gives: FormulaNode | null }[] {
  const x = inner(n);
  if (x.kind !== "call") return [];
  const [test, gives, otherwise] = x.args;
  if (functionName(x.name) === "IFS") return x.args.flatMap((a, k) => (k % 2 === 0 && a !== null ? [{ test: a, gives: x.args[k + 1] ?? null }] : []));
  if (functionName(x.name) !== "IF" || test == null) return [];
  return [{ test, gives: gives ?? null }, ...(otherwise == null ? [] : askedInTurn(otherwise))];
}
function neverReached(n: FormulaNode, t: Tokens): Said | null {
  const all = askedInTurn(n).map((a) => ({ ...a, can: answers(a.test, t) }));
  for (const [k, { test, gives, can }] of all.entries()) {
    const before = can === null ? [] : all.slice(0, k).filter((b) => b.can?.tests[0]?.of === can.tests[0]?.of);
    if (can === null || before.length === 0) continue;
    const values = samples([...can.tests, ...before.flatMap((b) => b.can?.tests ?? [])]);
    if (values.some((v) => can.is(v) && !before.some((b) => b.can?.is(v) === true))) continue;
    const said = gives === null ? "" : slice(gives, t);
    const wide = before.find((b) => values.every((v) => !can.is(v) || b.can?.is(v) === true));
    if (said === "" || before.some((b) => b.gives !== null && slice(b.gives, t) === said)) continue;
    const [own, first] = [slice(test, t), wide === undefined ? null : slice(wide.test, t)];
    const isSame = first?.replace(/\s/gu, "") === own.replace(/\s/gu, "");
    return { why: "reached", seen: `\`${cut(own, SHOWN)}\` is asked for after ${first === null ? "tests that leave nothing for it" : isSame ? "the same test" : `\`${cut(first, SHOWN)}\`, which takes all of it`}: ${cut(said, GIVEN)} is never given`, fix: isSame ? "Put one of the two right, or take it out" : "Ask for the narrower one first" };
  }
  return null;
}

function settled(n: FormulaNode, t: Tokens): Said | null {
  const name = n.kind === "call" ? functionName(n.name) : "";
  if (n.kind === "call" && (name === "AND" || name === "OR")) {
    const tests = together(n.args, t).find((own) => samples(own).every((v) => (name === "AND" ? !own.every((x) => passes(v, x)) : own.some((x) => passes(v, x)))));
    if (tests === undefined) return null;
    const said = `\`${cut(slice(n, t), SHOWN)}\` is ${name === "AND" ? "FALSE" : "TRUE"} whatever ${tests[0]?.of ?? ""} holds`;
    return name === "AND" ? { why: "none", seen: `${said}, as nothing passes both tests`, fix: "Write OR where one of them is enough, or turn the signs round" } : { why: "all", seen: `${said}, as everything passes one test or the other`, fix: "Write AND where both have to be so" };
  }
  if (n.kind !== "binary" || OPS[n.op] === undefined || n.left.kind !== "binary" || OPS[n.left.op] === undefined) return null;
  const to = typedIn(n.right, t);
  if (to === null) return null;
  const isSo = n.op === ">" || n.op === ">=" || n.op === "<>";
  return { why: "chained", seen: `\`${cut(slice(n, t), SHOWN)}\` holds the TRUE or FALSE of \`${cut(slice(n.left, t), SHOWN)}\` against ${slice(n.right, t)}: the answer is ${isSo ? "TRUE" : "FALSE"} whatever stands there`, fix: `Write AND(${slice(n.left, t)},${slice(n.left.right, t)}${n.op}${slice(n.right, t)})` };
}

/** `worked`: what formulas without a value come to. `cellsOn` says cells as a person does. */
export function neverSo(model: WorkbookModel, isNew: (c: CellModel) => boolean, cellsOn: Cells, worked: ReadonlyMap<CellModel, CellValue>): Finding[] {
  const places = new Places(model);
  const sheets = new Map(model.sheets.map((s) => [s.key, s]));
  /** A plain word that a condition asks for, typed or in a cell. */
  const wordIn = (n: FormulaNode | null | undefined, t: Tokens, at: CellAt): string | null => {
    if (n == null) return null;
    const typed = typedIn(n, t);
    const range = typed === null ? places.range(inner(n), t, at) : null;
    const cell = range === null || range.top !== range.bottom || range.left !== range.right ? null : places.cell(range);
    const v = cell === null ? null : (worked.get(cell) ?? valueOf(cell));
    const word = typeof typed === "string" ? typed : v?.kind === "text" ? v.s.toLowerCase() : null;
    return word === null || word.trim() === "" || /^[<>=]|[*?~]/u.test(word) ? null : word;
  };
  function bothAsked(n: FormulaNode, t: Tokens, at: CellAt): Said | null {
    const name = n.kind === "call" ? functionName(n.name) : "";
    const from = /^(?:SUM|AVERAGE|MAX|MIN)IFS$/u.test(name) ? 1 : name === "COUNTIFS" ? 0 : null;
    if (n.kind !== "call" || from === null) return null;
    const asks = n.args.flatMap((a, k) => { const word = k >= from && (k - from) % 2 === 0 ? wordIn(n.args[k + 1], t, at) : null; return a === null || word === null ? [] : [{ range: slice(a, t).replace(/[$\s]/gu, ""), word }]; });
    for (const [range, own] of Map.groupBy(asks, (a) => a.range)) {
      const [first, second] = [...new Set(own.map((a) => a.word))];
      if (first !== undefined && second !== undefined) return { why: "both", seen: `${name} asks the cells of ${range} for "${cut(first, GIVEN)}" and for "${cut(second, GIVEN)}" at once, and none holds both: ${name.startsWith("AVERAGE") ? "it gives an error" : "it comes to 0"}`, fix: "Take one for each word and add them up" };
    }
    return null;
  }

  const found = treesIn(model, /IFS?\(|AND\(|OR\(|[<>=][^<>=]+[<>=]/iu, isNew).flatMap(({ cell, cells, root, t }) => {
    for (const n of nodes(root)) {
      const said = settled(n, t) ?? neverReached(n, t) ?? bothAsked(n, t, cell.at);
      if (said !== null) return [{ cell, cells, said }];
    }
    return [];
  });
  return [...Map.groupBy(found, ({ cell, said }) => `${cell.at.sheet} ${cell.at.col} ${said.why}`)].flatMap(([key, all]): Finding[] => {
    const [first] = all;
    if (first === undefined) return [];
    const one = formatA1({ top: first.cell.at.row, bottom: first.cell.at.row, left: first.cell.at.col, right: first.cell.at.col }, null);
    const cells = [...new Set(all.flatMap((f) => f.cells.map((c) => c.at)))];
    return [{ key: `never ${key}`, at: cellsOn(sheets.get(first.cell.at.sheet)?.name ?? "", cells), seen: `${first.said.seen}${cells.length > 1 ? ` (${one})` : ""}`, fix: first.said.fix, rank: 1 }];
  });
}
