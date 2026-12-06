// Translating a formula to another cell, as a fill or a shared formula does (ECMA-376 Part 1, the shared formula's
// followers): each relative row and column part moves by the offset and each `$` part stays. A reference moved off the
// sheet becomes #REF!. Only the moved references' text changes. Also the formula's shape, to compare forms: its text
// with each A1 reference as a placeholder, white space dropped and names upper case. A function keeps its stored
// `_xlfn.` prefix, since Excel reads a newer function stored without it as #NAME?.
import { columnName, MAX_COL, MAX_ROW } from "../reader/a1.ts";
import type { Context } from "./context.ts";
import { areaText, storedName, type SheetArea } from "./resolve.ts";
import { FormulaError, tokenize, type RefToken, type Token } from "./tokens.ts";

function shifted(ref: RefToken, dRow: number, dCol: number): RefToken | null {
  const [ar1, ac1, ar2, ac2] = ref.abs;
  const r1 = ref.kind === "cols" || ar1 ? ref.r1 : ref.r1 + dRow;
  const r2 = ref.kind === "cols" || ar2 ? ref.r2 : ref.r2 + dRow;
  const c1 = ref.kind === "rows" || ac1 ? ref.c1 : ref.c1 + dCol;
  const c2 = ref.kind === "rows" || ac2 ? ref.c2 : ref.c2 + dCol;
  const ok =
    [r1, r2].every((r) => r >= 1 && r <= MAX_ROW) && [c1, c2].every((c) => c >= 1 && c <= MAX_COL);
  return ok ? { ...ref, r1, r2, c1, c2 } : null;
}

export function refText(ref: RefToken): string {
  const p = ref.prefix?.text ?? "";
  const d = (abs: boolean): string => (abs ? "$" : "");
  const [ar1, ac1, ar2, ac2] = ref.abs;
  switch (ref.kind) {
    case "error":
      return `${p}#REF!`;
    case "cols":
      return `${p}${d(ac1)}${columnName(ref.c1)}:${d(ac2)}${columnName(ref.c2)}`;
    case "rows":
      return `${p}${d(ar1)}${ref.r1}:${d(ar2)}${ref.r2}`;
    case "cell":
      return `${p}${d(ac1)}${columnName(ref.c1)}${d(ar1)}${ref.r1}`;
    case "area":
      return `${p}${d(ac1)}${columnName(ref.c1)}${d(ar1)}${ref.r1}:${d(ac2)}${columnName(ref.c2)}${d(ar2)}${ref.r2}`;
  }
}

/** The formula as it reads from a cell dRow rows down and dCol columns right; null when it does not tokenize. */
export function translate(formula: string, dRow: number, dCol: number): string | null {
  let tokens: Token[];
  try {
    tokens = tokenize(formula);
  } catch (error) {
    if (error instanceof FormulaError) return null;
    throw error;
  }
  return tokens
    .map((t) => {
      if (t.kind !== "ref" || t.ref.kind === "error") return t.text;
      const moved = shifted(t.ref, dRow, dCol);
      return moved === null ? `${t.ref.prefix?.text ?? ""}#REF!` : refText(moved);
    })
    .join("");
}

export interface Shape {
  /** The formula with each A1 reference as {n}, spaces only where they intersect, names upper case, prefixes kept. */
  readonly template: string;
  /** Each placeholder's cells, and which of its four parts carry `$`. */
  readonly refs: readonly { readonly area: SheetArea; readonly abs: string }[];
}

/** A formula's shape; null when it does not tokenize. */
export function shapeOf(formula: string, ctx: Context): Shape | null {
  let tokens: Token[];
  try {
    tokens = tokenize(formula);
  } catch (error) {
    if (error instanceof FormulaError) return null;
    throw error;
  }
  const refs: { area: SheetArea; abs: string }[] = [];
  const out: string[] = [];
  tokens.forEach((t, i) => {
    if (t.kind === "space") {
      const prev = tokens[i - 1];
      const next = tokens[i + 1];
      if (
        prev !== undefined &&
        next !== undefined &&
        ["ref", "name", "table", "close"].includes(prev.kind) &&
        ["ref", "name", "table", "func", "open"].includes(next.kind)
      )
        out.push(" ");
      return;
    }
    if (t.kind === "ref") {
      const r = t.ref;
      const area: SheetArea = {
        book: r.prefix?.book ?? null,
        sheet: r.prefix?.sheet ?? ctx.sheet,
        sheetTo: r.prefix?.sheetTo ?? null,
        top: r.kind === "error" ? 0 : Math.min(r.r1, r.r2),
        left: r.kind === "error" ? 0 : Math.min(r.c1, r.c2),
        bottom: r.kind === "error" ? 0 : Math.max(r.r1, r.r2),
        right: r.kind === "error" ? 0 : Math.max(r.c1, r.c2),
      };
      out.push(`{${refs.length}}`);
      refs.push({ area, abs: r.abs.map((a) => (a ? "$" : "-")).join("") });
      return;
    }
    if (t.kind === "func")
      out.push(`${t.text.slice(0, t.text.length - t.name.length)}${storedName(t.name)}`);
    else if (t.kind === "number") out.push(String(Number(t.text)));
    else if (t.kind === "bool" || t.kind === "error") out.push(t.text.toUpperCase());
    else if (t.kind === "name") out.push(t.text.toUpperCase());
    else out.push(t.text);
  });
  return { template: out.join(""), refs };
}

export const shapeText = (s: Shape): string =>
  s.template.replace(/\{(\d+)\}/g, (_, n: string) => {
    const r = s.refs[Number(n)];
    return r === undefined ? "?" : `${areaText(r.area)}${r.abs === "----" ? "" : `|${r.abs}`}`;
  });
