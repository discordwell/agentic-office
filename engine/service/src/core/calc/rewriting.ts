// A formula written anew for the engine: each call a rule knows, as the engine computes what Excel shows for it, and
// everything about it as it stands, the arguments of a call by the same rules.
import type { CellValue } from "@agentic-office/contracts";
import { columnLetters, quoteSheet, type CellAt, type RangeAt } from "@agentic-office/types";
import { functionName, type FormulaNode, type Tokens } from "../formula/index.ts";
import { childrenOf, Places, type CallNode, type Source } from "./sources.ts";

/** A call as the engine is handed it, or null for the call as it stands. */
export type Rule = (call: CallNode, r: Rewriting) => string | null;

const inBraces = (v: CellValue): string => {
  if (v.kind === "number") return String(v.n).toUpperCase();
  if (v.kind === "text") return `"${v.s.replaceAll('"', '""')}"`;
  return v.kind === "bool" ? String(v.b).toUpperCase() : v.e;
};

export class Rewriting {
  readonly places: Places;
  readonly t: Tokens;
  readonly at: CellAt;
  readonly #rules: ReadonlyMap<string, Rule>;
  #names = 0;

  constructor(places: Places, t: Tokens, at: CellAt, rules: ReadonlyMap<string, Rule>) {
    this.places = places;
    this.t = t;
    this.at = at;
    this.#rules = rules;
  }

  /** The node's text, each call in it as the engine is handed it. */
  text(n: FormulaNode): string {
    const own = n.kind === "call" ? this.#rules.get(functionName(n.name))?.(n, this) : null;
    if (own != null) return own;
    let out = "";
    let at = this.#start(n);
    for (const c of childrenOf(n)) {
      out += this.t.text.slice(at, this.#start(c)) + this.text(c);
      at = this.#end(c);
    }
    return out + this.t.text.slice(at, this.#end(n));
  }

  #start(n: FormulaNode): number {
    return this.t.list[n.from]?.start ?? 0;
  }

  #end(n: FormulaNode): number {
    return this.t.list[n.to - 1]?.end ?? 0;
  }

  /** The cells or the braces an expression of this formula names. */
  source(n: FormulaNode): Source | null {
    return this.places.source(n, this.t, this.at);
  }

  /** Whether an expression of this formula is several values. */
  many(n: FormulaNode): boolean {
    return this.places.many(n, this.t, this.at);
  }

  /** A list as the engine is handed it: its cells, or its values in braces. */
  list(s: Source): string {
    return s.kind === "cells"
      ? this.area(s.range)
      : `{${s.rows.map((r) => r.map(inBraces).join(",")).join(";")}}`;
  }

  area(r: RangeAt): string {
    const sheet = this.places.model.sheets.find((s) => s.key === r.sheet)?.name ?? "";
    return `${quoteSheet(sheet)}!$${columnLetters(r.left)}$${r.top}:$${columnLetters(r.right)}$${r.bottom}`;
  }

  /** A name of the engine's formula alone, used for one value of it. */
  name(): string {
    this.#names++;
    return `ao_v${this.#names}`;
  }
}
