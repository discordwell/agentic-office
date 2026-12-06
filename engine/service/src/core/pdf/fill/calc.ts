// Acrobat's built-in calculations: each simple calculation in /CO order whose sources changed is computed as
// AFSimple_Calculate computes it, each source read as AFMakeNumber reads a value (blanks trimmed, a first comma read as
// a point, empty or not a number counted 0), the result rounded to six places, and in a field with a number format to
// that format's decimals, which it keeps: a viewer that runs no form script shows the stored text. Later totals read
// the rounded value, so the lines a reader sees add up to the total shown; Acrobat, which keeps full precision, can
// show a total a cent off its lines. An XFA script that is plain arithmetic is computed the same way, to the places the
// form stores. Any other script is never run: a field it names that changed, or one left stale, makes it a field not
// computed, and so is an expression that reads it.
import type { CalcExpr, FieldModel } from "@agentic-office/contracts";
import type { AnchorId } from "@agentic-office/types";
import { marksOf, printedDigits, roundedTo, storedNumber } from "./numbers.ts";
import type { Stored } from "./types.ts";

/** AFMakeNumber: a value's number, or null. */
export function makeNumber(s: Stored | null): number | null {
  if (s === null || s.k !== "text") return null;
  const n = Number.parseFloat(s.text.trim().replace(",", "."));
  return Number.isFinite(n) ? n : null;
}

const FNS: Readonly<
  Record<"SUM" | "PRD" | "AVG" | "MIN" | "MAX", (xs: readonly number[]) => number>
> = {
  SUM: (xs) => xs.reduce((a, b) => a + b, 0),
  PRD: (xs) => xs.reduce((a, b) => a * b, 1),
  AVG: (xs) => xs.reduce((a, b) => a + b, 0) / xs.length,
  MIN: (xs) => Math.min(...xs),
  MAX: (xs) => Math.max(...xs),
};

/** The stored text AFSimple_Calculate leaves: the number as JavaScript prints it. */
export function simpleResult(
  fn: "SUM" | "PRD" | "AVG" | "MIN" | "MAX",
  values: readonly (Stored | null)[],
): string {
  if (values.length === 0) return fn === "PRD" ? "1" : "0";
  const n = FNS[fn](values.map((v) => makeNumber(v) ?? 0));
  return String(Math.round(1e6 * n) / 1e6);
}

/** A computed number as a field with this format stores it. */
function inFormat(text: string, f: FieldModel): string {
  const d = printedDigits(text);
  if (f.format?.f !== "number" || d === null) return text;
  const { decimals, separators } = f.format;
  return storedNumber(roundedTo(d, decimals), decimals, marksOf(separators).point);
}

export interface Computed {
  readonly field: FieldModel;
  readonly text: string;
  readonly of: readonly AnchorId[];
}

/** An expression's number, each field read as AFMakeNumber reads it (empty counts 0); null when it is no number. */
function evaluated(e: CalcExpr, read: (a: AnchorId) => Stored | null): number | null {
  const n = (x: CalcExpr): number => {
    switch (x.t) {
      case "num":
        return x.v;
      case "ref":
        return makeNumber(read(x.a)) ?? 0;
      case "neg":
        return -n(x.e);
      case "op": {
        const [l, r] = [n(x.l), n(x.r)];
        return x.op === "+" ? l + r : x.op === "-" ? l - r : x.op === "*" ? l * r : l / r;
      }
    }
  };
  const v = n(e);
  return Number.isFinite(v) ? v : null;
}

/** An expression's result as the field stores it: rounded to six places, then to the form's decimals and format. */
function expressionText(v: number, decimals: number | null, f: FieldModel): string | null {
  const text = String(Math.round(1e6 * v) / 1e6);
  const d = printedDigits(text);
  if (d === null) return null;
  const fixed = decimals === null ? text : storedNumber(roundedTo(d, decimals), decimals, ".");
  return inFormat(fixed, f);
}

/** What a computed field reads: a simple's or an expression's sources, a script's mentions. */
const sourcesOf = (c: NonNullable<FieldModel["calc"]>): readonly AnchorId[] =>
  c.kind === "script" ? c.mentions : c.of;

/**
 * The fields the save leaves stale: a script that names a field the save changed or another stale field, and an
 * expression that reads a stale field, so the form is never called whole while a total it shows is out of date.
 */
function staleOf(
  fields: ReadonlyMap<AnchorId, FieldModel>,
  moved: ReadonlySet<AnchorId>,
): Set<AnchorId> {
  const stale = new Set<AnchorId>();
  let grew = true;
  while (grew) {
    grew = false;
    for (const f of fields.values()) {
      const c = f.calc;
      if (c === null || c.kind === "simple" || stale.has(f.anchor)) continue;
      const reads = sourcesOf(c);
      if (reads.some((m) => stale.has(m) || (c.kind === "script" && moved.has(m)))) {
        stale.add(f.anchor);
        grew = true;
      }
    }
  }
  return stale;
}

/**
 * The simple calculations and expressions to write after the values in `changed`, in order, each seeing the totals
 * before it; and the fields left stale: scripts that read a changed field, and what reads them.
 */
export function calculations(
  fields: ReadonlyMap<AnchorId, FieldModel>,
  order: readonly AnchorId[],
  valueOf: (a: AnchorId) => Stored | null,
  changed: ReadonlySet<AnchorId>,
): { readonly computed: readonly Computed[]; readonly notComputed: readonly FieldModel[] } {
  const moved = new Set(changed);
  const now = new Map<AnchorId, Stored>();
  const read = (a: AnchorId): Stored | null => now.get(a) ?? valueOf(a);
  const computed: Computed[] = [];
  const failed = new Set<AnchorId>();
  for (const a of order) {
    const f = fields.get(a);
    const c = f?.calc;
    if (f === undefined || c === undefined || c === null || c.kind === "script") continue;
    if (!c.of.some((s) => moved.has(s))) continue;
    const v = c.kind === "simple" ? null : evaluated(c.expr, read);
    const text =
      c.kind === "simple"
        ? inFormat(simpleResult(c.fn, c.of.map(read)), f)
        : v === null
          ? null
          : expressionText(v, c.decimals, f);
    if (text === null) {
      failed.add(a);
      continue;
    }
    const before = read(a);
    if (before?.k === "text" && before.text === text) continue;
    now.set(a, { k: "text", text });
    moved.add(a);
    computed.push({ field: f, text, of: c.of });
  }
  const stale = staleOf(fields, moved);
  for (const a of failed) stale.add(a);
  return {
    computed: computed.filter((c) => !stale.has(c.field.anchor)),
    notComputed: [...fields.values()].filter((f) => stale.has(f.anchor)),
  };
}
