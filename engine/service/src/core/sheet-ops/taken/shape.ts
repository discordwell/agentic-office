// What the numbers of a formula's parts are, and what a sum, a product or a pick of them is: an amount and an amount
// of one currency sum to an amount of it, an amount times a count is one, and an amount over an amount is a ratio.
import { finer, lengthForm, sameFamily, type Form } from "./form.ts";

export type Shape =
  /** No number: a text, an empty cell. */
  | { readonly is: "none" }
  /** A number of no form. `typed`: written in the formula itself, so it goes along with whatever it is added to.
   * `cut`: a product or an average whose form would not hold its decimals. */
  | { readonly is: "plain"; readonly typed: boolean; readonly cut?: true }
  /** A number of one form. `exact`: worth showing in it only where the form's decimals hold the whole value. */
  | { readonly is: "form"; readonly form: Form; readonly exact: boolean }
  /** Numbers of several forms, or a part this does not read: the formula takes none. */
  | { readonly is: "mixed" };

export const NONE: Shape = { is: "none" };
export const MIXED: Shape = { is: "mixed" };
export const PLAIN: Shape = { is: "plain", typed: false };
export const CUT: Shape = { is: "plain", typed: false, cut: true };
export const TYPED: Shape = { is: "plain", typed: true };
export const shapeOf = (form: Form, exact = false): Shape => ({ is: "form", form, exact });

/** One of several numbers, as MAX, IF or a lookup gives: they must be alike, but for the ones the formula types. */
export function either(a: Shape, b: Shape): Shape {
  if (a.is === "none") return b;
  if (b.is === "none") return a;
  if (a.is === "mixed" || b.is === "mixed") return MIXED;
  if (a.is === "plain" && b.is === "plain") return a.typed && b.typed ? TYPED : PLAIN;
  if (a.is === "plain") return a.typed ? b : MIXED;
  if (b.is === "plain") return b.typed ? a : MIXED;
  return sameFamily(a.form, b.form) ? shapeOf(finer(a.form, b.form), a.exact || b.exact) : MIXED;
}

/** A sum or, for `minus`, a difference. */
export function added(a: Shape, b: Shape, minus: boolean): Shape {
  if (a.is === "none") return b;
  if (b.is === "none") return a;
  if (a.is === "mixed" || b.is === "mixed") return MIXED;
  if (a.is === "form" && b.is === "form") {
    if (!sameFamily(a.form, b.form)) return MIXED;
    if (a.form.kind === "date") return minus ? PLAIN : MIXED;
    if (a.form.kind === "time") return shapeOf(lengthForm(finer(a.form, b.form)));
    return either(a, b);
  }
  if (a.is === "plain" && b.is === "plain") return either(a, b);
  const [f, p] = a.is === "form" ? [a, b] : [b, a];
  const typed = p.is === "plain" && p.typed;
  if (f.is !== "form" || f.form.kind === "time") return MIXED;
  // A date and a count of days; the days less a date are nothing.
  if (f.form.kind === "date") return minus && f === b ? MIXED : f;
  // 1-B2 of a percent is a factor, not one of the sheet's percents.
  if (f.form.kind === "percent") return typed ? PLAIN : MIXED;
  return typed ? f : MIXED;
}

const isUnit = (s: Shape): boolean => s.is === "form" && s.form.kind === "unit";
/** What a factor leaves of itself in a product where the other is no amount: a number's decimals, or nothing. */
const factor = (s: Shape): Shape => (s.is === "form" && s.form.kind !== "number" ? PLAIN : s);

export function times(a: Shape, b: Shape): Shape {
  if (a.is === "mixed" || b.is === "mixed") return MIXED;
  if (isUnit(a) && isUnit(b)) return MIXED;
  if (isUnit(a)) return a;
  if (isUnit(b)) return b;
  return reckoned(factor(a), factor(b));
}

export function over(a: Shape, b: Shape): Shape {
  if (a.is === "mixed" || b.is === "mixed") return MIXED;
  if (a.is === "form" && b.is === "form" && a.form.kind !== "number" && sameFamily(a.form, b.form))
    return PLAIN;
  if (a.is === "none") return NONE;
  if (isUnit(b)) return MIXED;
  if (isUnit(a)) return a;
  // A length of time shared among a count of something is one; times 24 is a count of hours.
  if (a.is === "form" && a.form.kind === "time" && b.is === "plain")
    return shapeOf(lengthForm(a.form));
  return reckoned(factor(a), factor(b));
}

/** A product or a quotient of plain numbers: in the decimals of the ones that show some, where those hold it whole. */
function reckoned(a: Shape, b: Shape): Shape {
  if (a.is === "none" || b.is === "none") return NONE;
  if (a.is === "form" && b.is === "form") return shapeOf(finer(a.form, b.form), true);
  if (a.is === "form") return shapeOf(a.form, true);
  return b.is === "form" ? shapeOf(b.form, true) : either(a, b);
}

/** An average: of whole numbers it is worth showing whole only where it is. */
export function mean(s: Shape): Shape {
  if (s.is !== "form") return s.is === "plain" ? PLAIN : s;
  return s.form.kind === "number" ? shapeOf(s.form, true) : s;
}

/** A sum of everything `s` stands for: times add up to a length of time, dates to nothing. */
export function summed(s: Shape): Shape {
  if (s.is !== "form") return s;
  if (s.form.kind === "date") return MIXED;
  return s.form.kind === "time" ? shapeOf(lengthForm(s.form)) : s;
}
