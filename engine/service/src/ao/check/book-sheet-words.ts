// A sheet that a formula names in words, `INDIRECT("'"&A3&"'!B4")` or `HYPERLINK("#'Income'!A1")`, and that was renamed
// or taken out: neither Excel nor a script writes such words anew, and no reference of the formula shows it. What an old
// file asked for in vain already is its own, as a list of twelve months of which some have no sheet yet.
import { quoteSheet, type CellAt } from "@agentic-office/types";
import { allCells, childrenOf, inner, literalValue, Places } from "../../core/calc/index.ts";
import { expressionOf, functionName, tokenizeFormula, type FormulaNode, type Tokens } from "../../core/formula/index.ts";
import { valueOf } from "../../core/regions/index.ts";
import type { CellModel, WorkbookModel } from "../../core/sml/index.ts";
import { sheetsNow } from "./book-things.ts";
import type { Finding } from "./things.ts";

const NAMES = /\b(?:INDIRECT|HYPERLINK)\(/iu;
/** Formulas read; a workbook of more is read so far. */
const FORMULAS = 20_000;
/** The sheet at the head of an address in words. */
const SHEET = /^(?:'((?:[^']|'')+)'|([^'!#[\]]+))!/u;
/** The sheet that an address in words names, and whether it stands between quotation marks there; null where it names none. */
export function sheetAt(address: string): { readonly name: string; readonly quoted: boolean } | null {
  const m = SHEET.exec(address);
  return m === null ? null : { name: (m[1]?.replaceAll("''", "'") ?? m[2] ?? "").trim(), quoted: m[1] !== undefined };
}

/** What an expression of typed words and single cells comes to, and the cell its words come from; null for one ao does not work out. */
function wordsOf(n: FormulaNode, t: Tokens, at: CellAt, places: Places): { readonly text: string; readonly from: readonly CellModel[] } | null {
  const x = inner(n);
  const v = literalValue(x, t);
  if (v !== null) return v.kind === "text" ? { text: v.s, from: [] } : v.kind === "number" ? { text: String(v.n), from: [] } : null;
  if (x.kind === "binary" && x.op === "&") {
    const [a, b] = [wordsOf(x.left, t, at, places), wordsOf(x.right, t, at, places)];
    return a === null || b === null ? null : { text: a.text + b.text, from: [...a.from, ...b.from] };
  }
  const r = places.range(x, t, at);
  const cell = r === null || r.top !== r.bottom || r.left !== r.right ? null : places.cell(r);
  const held = cell === null ? null : valueOf(cell);
  return cell === null || held === null || (held.kind !== "text" && held.kind !== "number") ? null : { text: held.kind === "text" ? held.s : String(held.n), from: [cell] };
}

/** A call that takes a place in words. */
export interface InWords {
  readonly cell: CellModel;
  readonly fn: "INDIRECT" | "HYPERLINK";
  readonly text: string;
  /** The cells that its words come from. */
  readonly from: readonly CellModel[];
}
interface Named extends InWords {
  readonly sheet: string;
}

export function placesInWords(model: WorkbookModel): InWords[] {
  const places = new Places(model);
  const out: InWords[] = [];
  let read = 0;
  for (const cell of allCells(model)) {
    const stored = cell.formula?.stored ?? "";
    if (!NAMES.test(stored)) continue;
    if (++read > FORMULAS) break;
    const tokens = tokenizeFormula(stored);
    const root = tokens.ok ? expressionOf(tokens.tokens) : null;
    if (!tokens.ok || root === null) continue;
    const walk = (n: FormulaNode): void => {
      const fn = n.kind === "call" ? functionName(n.name) : "";
      const [first] = n.kind === "call" ? n.args : [];
      if ((fn === "INDIRECT" || fn === "HYPERLINK") && first != null) {
        const said = wordsOf(first, tokens.tokens, cell.at, places);
        if (said !== null) out.push({ cell, fn, ...said });
      }
      childrenOf(n).forEach(walk);
    };
    walk(root);
  }
  return out;
}

const namedIn = (model: WorkbookModel): Named[] =>
  placesInWords(model).flatMap((w) => {
    const at = sheetAt(w.fn === "INDIRECT" ? w.text : w.text.startsWith("#") ? w.text.slice(1) : "");
    return at === null ? [] : [{ ...w, sheet: at.name }];
  });

export function sheetWordsBehind(was: WorkbookModel, now: WorkbookModel, cellsOn: (sheet: string, cells: readonly CellAt[]) => string): Finding[] {
  const own = new Set(now.sheets.map((s) => s.name.toLowerCase()));
  if (was.sheets.every((s) => own.has(s.name.toLowerCase()))) return [];
  const to = new Map([...sheetsNow(was, now)].map(([a, b]) => [a.name.toLowerCase(), b.name] as const));
  const had = new Map(was.sheets.map((s) => [s.name.toLowerCase(), s.name] as const));
  const lost = namedIn(now).filter(({ sheet }) => had.has(sheet.toLowerCase()) && !own.has(sheet.toLowerCase()));
  return [...Map.groupBy(lost, (l) => `${l.fn} ${l.sheet.toLowerCase()} ${l.cell.at.sheet}`)].flatMap(([key, all]): Finding[] => {
    const [first] = all;
    if (first === undefined) return [];
    const name = to.get(first.sheet.toLowerCase());
    const one = all.length === 1;
    const [from] = first.from.filter((c) => valueOf(c)?.kind === "text" && first.sheet.toLowerCase().includes((valueOf(c) as { s: string }).s.toLowerCase()));
    const cell = from === undefined ? null : cellsOn(now.sheets.find((s) => s.key === from.at.sheet)?.name ?? "", [from.at]);
    return [
      {
        key: `sheet words ${key}`,
        at: cellsOn(now.sheets.find((s) => s.key === first.cell.at.sheet)?.name ?? "", all.map((l) => l.cell.at)),
        seen: `${one ? "its formula names" : "their formulas name"} the sheet "${had.get(first.sheet.toLowerCase()) ?? first.sheet}" in words, and that sheet ${name === undefined ? "is gone" : `is called "${name}" now`}: ${first.fn === "INDIRECT" ? "the INDIRECT comes to #REF!" : `${one ? "its link leads" : "their links lead"} nowhere`}`,
        fix: name === undefined ? `Take ${one ? "it" : "them"} out, or name the sheet that holds it now` : cell === null ? `Write ${quoteSheet(name)} in ${one ? "it" : "them"}` : `Write "${name}" in ${cell}, where the formula takes the name from, or leave the sheet its old name`,
        rank: 1,
      },
    ];
  });
}
