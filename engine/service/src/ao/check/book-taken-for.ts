// Values that a formula takes for another kind, with no error to tell of it: a number or a day held against a text,
// `D2>"300"`, which is one answer in every row; a day in a condition as signs, ">=01/02/2031", which each computer reads
// in its own order; empty cells that MONTH takes for January; and words with a space too many, which no COUNTIF counts.
import type { CellValue } from "@agentic-office/contracts";
import { formatA1, type CellAt, type RangeAt } from "@agentic-office/types";
import { childrenOf, inner, literalValue, Places } from "../../core/calc/index.ts";
import { functionName, type FormulaNode, type Tokens } from "../../core/formula/index.ts";
import { isFilled, valueOf } from "../../core/regions/index.ts";
import type { CellModel, WorkbookModel } from "../../core/sml/index.ts";
import { figureIn } from "../xlsx/figure-in.ts";
import { callsIn, treesIn } from "./book-lookups.ts";
import { cut, type Finding } from "./things.ts";

type Cells = (sheet: string, cells: readonly CellAt[]) => string;
interface Taken {
  readonly why: string;
  readonly cell: CellModel;
  readonly cells: readonly CellModel[];
  readonly seen: string;
  readonly fix: string;
}
/** Cells read of one range. */
const LONG = 20_000;
/** Cells named; past these they are counted. */
const NAMED = 3;

const one = ({ at }: Pick<CellModel, "at">): string => formatA1({ top: at.row, bottom: at.row, left: at.col, right: at.col }, null);
const a1 = (r: RangeAt): string => formatA1(r, null);
const sizeOf = (r: RangeAt): number => (r.bottom - r.top + 1) * (r.right - r.left + 1);
const nodes = (n: FormulaNode): FormulaNode[] => [n, ...childrenOf(n).flatMap(nodes)];
const wordsIn = (n: FormulaNode | null | undefined, t: Tokens): string | null => { const v = n == null ? null : literalValue(inner(n), t); return v?.kind === "text" ? v.s : null; };

/** Which way a comparison of a number with a text goes in Excel, in which every text is more than any number. */
const ALWAYS: Readonly<Record<string, readonly [numberFirst: string, textFirst: string]>> = { ">": ["FALSE", "TRUE"], ">=": ["FALSE", "TRUE"], "<": ["TRUE", "FALSE"], "<=": ["TRUE", "FALSE"], "=": ["FALSE", "FALSE"], "<>": ["TRUE", "TRUE"] };

/** By which argument each function is given its first condition, the range of it right before; more follow in twos. */
const ASKS: Readonly<Record<string, number>> = { COUNTIF: 1, SUMIF: 1, AVERAGEIF: 1, COUNTIFS: 1, SUMIFS: 2, AVERAGEIFS: 2, MAXIFS: 2, MINIFS: 2 };
const SEVERAL = /IFS$/u;
const DAY = /^\s*(?:[<>]=?|=|<>)\s*(\d{1,2})\/(\d{1,2})\/(\d{4})\s*$/u;
const tidy = (s: string): string => s.replace(/[\s\u00a0\u200b]+/gu, " ").trim().toLowerCase();

/** `worked`: what formulas without a value come to. `cellsOn` says cells as a person does. */
export function takenFor(model: WorkbookModel, isNew: (c: CellModel) => boolean, cellsOn: Cells, worked: ReadonlyMap<CellModel, CellValue>): Finding[] {
  const places = new Places(model);
  const sheets = new Map(model.sheets.map((s) => [s.key, s]));
  const valueIn = (c: CellModel): CellValue | null => worked.get(c) ?? valueOf(c);
  function cellsOf(range: RangeAt): CellModel[] {
    const [cells, out] = [sheets.get(range.sheet)?.cells, [] as CellModel[]];
    for (let row = range.top; row <= range.bottom; row++) for (let col = range.left; col <= range.right; col++) { const c = cells?.get(row, col); if (c !== undefined && isFilled(c)) out.push(c); }
    return out;
  }
  const read = (n: FormulaNode | null | undefined, t: Tokens, at: CellAt): RangeAt | null => {
    const range = n == null ? null : places.range(inner(n), t, at);
    const cutTo = range === null ? null : places.cut({ kind: "cells", range }, "down");
    return cutTo?.kind === "cells" && sizeOf(cutTo.range) <= LONG ? cutTo.range : null;
  };

  const against = treesIn(model, /[<>=]\s*"[^"]|"\s*[<>=]/u, isNew).flatMap(({ cell, cells, root, t }): Taken[] =>
    nodes(root).flatMap((n): Taken[] => {
      const goes = n.kind === "binary" ? ALWAYS[n.op] : undefined;
      if (n.kind !== "binary" || goes === undefined) return [];
      const [left, right] = [wordsIn(n.left, t), wordsIn(n.right, t)];
      const words = right ?? left;
      const range = words === null || (left !== null && right !== null) ? null : read(right === null ? n.right : n.left, t, cell.at);
      const kind = words === null ? null : figureIn(words);
      if (words === null || range === null || kind === null) return [];
      const held = cellsOf(range);
      if (held.length === 0 || held.some((c) => valueIn(c)?.kind !== "number")) return [];
      const what = kind === "number" ? "a number" : kind === "date" ? "a day" : "a time";
      return [{ why: "text", cell, cells, seen: `\`${n.op}\` holds ${a1(range)}, ${what}, against the text "${cut(words, 24)}", and to Excel every text is more than any number: the answer is ${goes[right === null ? 1 : 0]} whatever stands there`, fix: kind === "number" ? `Write ${words.trim()} without the quotation marks` : kind === "date" ? "Write the day as DATE(year,month,day)" : "Write the time as TIME(hour,minute,0)" }];
    }).slice(0, 1),
  );

  const asked = callsIn(model, /IFS?\(/iu, isNew).flatMap(({ cell, cells, name, args, t }): Taken[] => {
    const from = ASKS[name];
    if (from === undefined) return [];
    const at = SEVERAL.test(name) ? args.flatMap((_, k) => (k >= from && (k - from) % 2 === 0 ? [k] : [])) : [from];
    return at.flatMap((k): Taken[] => {
      const asks = args[k];
      const typed = wordsIn(asks, t);
      const [, d = "", m = ""] = DAY.exec(typed ?? "") ?? [];
      if (typed !== null && d !== "" && d !== m) {
        const isPlain = Number(d) <= 12 && Number(m) <= 12;
        return [{ why: "day", cell, cells, seen: `the condition "${typed}" is read in the order of days and months that each computer is set to: ${isPlain ? "another day on one set to the other order" : "on one set to the other order it is no day, and nothing fits it"}`, fix: `Write the day as DATE, "${/^\s*([<>=]+)/u.exec(typed)?.[1] ?? "="}"&DATE(year,month,day)` }];
      }
      const held = typed === null && asks != null ? read(asks, t, cell.at) : null;
      const [source] = held !== null && sizeOf(held) === 1 ? cellsOf(held) : [];
      const own = source === undefined ? null : valueIn(source);
      const words = typed ?? (own?.kind === "text" ? own.s : null);
      const range = words === null ? null : read(args[k - 1], t, cell.at);
      if (words === null || range === null || tidy(words) === "" || /^[<>=]|[*?~]/u.test(words)) return [];
      const left = cellsOf(range).filter((c) => { const v = valueIn(c); return v?.kind === "text" && v.s.toLowerCase() !== words.toLowerCase() && tidy(v.s) === tidy(words); });
      const [first] = left;
      const v = first === undefined ? null : valueIn(first);
      if (first === undefined || v?.kind !== "text") return [];
      const names = [...left.slice(0, NAMED).map(one), ...(left.length > NAMED ? [`${left.length - NAMED} more`] : [])];
      const listed = names.length === 1 ? names[0] : `${names.slice(0, -1).join(", ")} and ${names.at(-1)}`;
      return [{ why: `space ${tidy(words)}`, cell, cells, seen: `rows of "${cut(words, 32)}" in ${a1(range)} are passed over, ${listed}, where the same words stand with a space more or less: "${v.s.length > 32 ? cut(v.s, 32) : v.s}"`, fix: `Put the words right in ${left.length === 1 ? "that cell" : "those cells"}, or, where the list is to stay as it is, say in your reply that ${left.length === 1 ? "it is" : "they are"} not counted` }];
    }).slice(0, 1);
  });

  const empties = treesIn(model, /SUMPRODUCT\(.*MONTH\(/iu, isNew).flatMap(({ cell, cells, root, t }): Taken[] => {
    const all = nodes(root);
    const ranges = [...new Set(all.flatMap((n) => { const r = n.kind === "leaf" ? places.range(n, t, cell.at) : null; return r === null || sizeOf(r) === 1 ? [] : [a1(r)]; }))];
    if (ranges.length !== 1 || /YEAR\(|<>|LEN\(|ISNUMBER\(|N\(/iu.test(cell.formula?.stored ?? "")) return [];
    return all.flatMap((n): Taken[] => {
      const month = n.kind === "binary" && n.op === "=" ? inner(n.left) : null;
      const range = month?.kind === "call" && functionName(month.name) === "MONTH" && month.args[0] != null ? places.range(inner(month.args[0]), t, cell.at) : null;
      if (n.kind !== "binary" || range === null || sizeOf(range) > LONG) return [];
      const typed = literalValue(inner(n.right), t);
      const held = typed === null ? places.range(inner(n.right), t, cell.at) : null;
      const source = held === null || sizeOf(held) !== 1 ? null : places.cell(held);
      const asks = typed ?? (source === null ? null : valueIn(source));
      const days = cellsOf(range);
      const none = sizeOf(range) - days.length;
      if (asks?.kind !== "number" || asks.n !== 1 || none === 0 || days.length === 0) return [];
      return [{ why: "month", cell, cells: [cell], seen: `MONTH takes an empty cell for January, and ${none === 1 ? "one cell" : `${none} cells`} of ${a1(range)} ${none === 1 ? "is" : "are"} empty: each is counted`, fix: `Ask for a filled cell too, *(${a1(range)}<>"")` }];
    }).slice(0, 1);
  });

  return [...Map.groupBy([...against, ...asked, ...empties], (f) => `${f.cell.at.sheet} ${f.cell.at.col} ${f.why}`)].flatMap(([key, all]): Finding[] => {
    const [first] = all;
    if (first === undefined) return [];
    return [{ key: `taken for ${key}`, at: cellsOn(sheets.get(first.cell.at.sheet)?.name ?? "", [...new Set(all.flatMap((f) => f.cells.map((c) => c.at)))]), seen: first.seen, fix: first.fix, rank: first.why === "day" ? 2 : 1 }];
  });
}
