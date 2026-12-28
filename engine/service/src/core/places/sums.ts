// The sums of a table whose rows a list repeated: Word works a formula field out only when somebody asks it to, so one
// that adds up the cells above or beside it, =SUM(ABOVE), would go on showing what the template came to.
import { amountOf } from "../totals.ts";
import { attr, child, children, type Named } from "../wml/index.ts";
import type { XmlSplice } from "../xml/index.ts";
import { pictured, plainNumber } from "./pictures.ts";
import { Words } from "./put.ts";
import { switchOf } from "./shown.ts";
import { atomsIn, type Atom } from "./words.ts";

interface Cell {
  readonly el: number;
  /** Its first column of the grid. */
  readonly at: number;
  readonly text: string;
}

const wordsOf = (atoms: readonly Atom[]): string => atoms.flatMap((a) => (a.kind === "text" ? [a.text] : [])).join("");

function cellsOf(n: Named, row: number): Cell[] {
  let at = 0;
  return children(n, row)
    .flatMap((c) => (n.name[c] === "w:sdt" ? children(n, child(n, c, "w:sdtContent")) : [c]))
    .filter((c) => n.name[c] === "w:tc")
    .map((el) => {
      const pr = child(n, el, "w:tcPr");
      const span = pr < 0 ? -1 : child(n, pr, "w:gridSpan");
      const cell = { el, at, text: wordsOf(atomsIn(n, el)) };
      at += span < 0 ? 1 : Number(attr(n, span, "w", "val") ?? 1) || 1;
      return cell;
    });
}

const rowsOf = (n: Named, table: number): number[] =>
  children(n, table).flatMap((c) => (n.name[c] === "w:tr" ? [c] : n.name[c] === "w:sdt" ? children(n, child(n, c, "w:sdtContent")).filter((r) => n.name[r] === "w:tr") : []));

const placesIn = (amounts: readonly string[]): number => Math.max(0, ...amounts.map((t) => /[.,](\d{1,2})(?!\d)\D*$/u.exec(t)?.[1]?.length ?? 0));

/** The amounts next to a cell on the side its formula names, as far as the first empty one. */
function amounts(cells: readonly (string | undefined)[]): string[] {
  const until = cells.findIndex((t) => t === undefined || t.trim() === "");
  return cells.slice(0, until < 0 ? cells.length : until).flatMap((t) => (t !== undefined && /\d/u.test(t) && amountOf(t) !== null ? [t] : []));
}

/** The splices that bring each sum of the tables up to date, and how many other formulas stay as they were. */
export function sumsIn(n: Named, tables: readonly number[], lid: string): { readonly splices: readonly XmlSplice[]; readonly left: number } {
  const words = new Words(n);
  let left = 0;
  for (const table of tables) {
    const rows = rowsOf(n, table).map((r) => cellsOf(n, r));
    rows.forEach((row, r) =>
      row.forEach((cell, c) => {
        const atoms = atomsIn(n, cell.el);
        const code = atoms.flatMap((a) => (a.kind === "code" ? [a.text] : [])).join("");
        if (!/^\s*=/u.test(code)) return;
        const side = /^\s*=\s*SUM\s*\(\s*(ABOVE|LEFT)\s*\)\s*(?:\\|$)/iu.exec(code)?.[1]?.toUpperCase();
        const separate = atoms.findIndex((a) => a.kind === "separate");
        const [first, ...rest] = separate < 0 ? [] : atoms.slice(separate, atoms.findIndex((a) => a.kind === "end")).filter((a) => a.kind === "text");
        if (side === undefined || first === undefined || atoms.filter((a) => a.kind === "begin").length !== 1) {
          left += 1;
          return;
        }
        const beside = side === "LEFT" ? row.slice(0, c).reverse() : rows.slice(0, r).reverse().map((x) => x.find((o) => o.at === cell.at));
        const found = amounts(beside.map((x) => x?.text));
        const sum = found.reduce((s, t) => s + (amountOf(t) ?? 0), 0);
        const picture = switchOf(code, "#");
        const places = placesIn(found);
        words.set(first, picture !== null ? pictured(sum, picture, lid) : places > 0 ? pictured(sum, `0.${"0".repeat(places)}`, "en").replace(".", plainNumber(0.5, lid).charAt(1)) : plainNumber(sum, lid));
        for (const a of rest) words.set(a, "");
      }),
    );
  }
  return { splices: words.splices(), left };
}
