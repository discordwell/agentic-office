// What a field that Word works out comes to once its merge fields have values: a condition, IF, comes to one of its two
// texts (ECMA-376 Part 1 17.16.5.27), and a formula, =, to a number (17.16.3).
import { pictured, plainNumber, pointOf } from "./pictures.ts";
import type { Worked } from "./places.ts";
import { switchOf } from "./shown.ts";

/** What a merge field in it shows, with the number behind that where it was given one. */
export interface Value {
  readonly text: string;
  readonly number: number | null;
}
export type ValueOf = (name: string, code: string) => Value;

/** A value stands as one word of the code, whatever is in it. */
const HELD = /\uE000(\d+)\uE001/gu;

/** The code with a held value for each field in it; null where one of those cannot be read. */
function codeOf(w: Worked, valueOf: ValueOf, lid: string): { readonly code: string; readonly values: readonly Value[] } | null {
  const values: Value[] = [];
  let code = "";
  for (const p of w.parts) {
    if ("text" in p) {
      code += p.text;
      continue;
    }
    const value = "name" in p ? valueOf(p.name, p.code) : outcomeOf(p, valueOf, lid);
    if (value === null) return null;
    code += `\uE000${values.push(value) - 1}\uE001`;
  }
  return { code, values };
}

/** A number as this language writes it, thousands marked or not; null for other words. */
function numberIn(text: string, lid: string): number | null {
  const point = pointOf(lid);
  const bare = text.trim().replace(/[\s\u00A0\u202F']/gu, "").replaceAll(point === "," ? "." : ",", "").replace(point, ".");
  return /^-?\d+(?:\.\d+)?$/u.test(bare) ? Number(bare) : null;
}

export function outcomeOf(w: Worked, valueOf: ValueOf, lid: string): Value | null {
  const read = codeOf(w, valueOf, lid);
  if (read === null) return null;
  const { code, values } = read;
  return /^\s*=/u.test(code) ? formula(code, values, lid) : condition(code, values, lid);
}

const TOKENS = /"([^"]*)"|[“„]([^”“]*)[”“]|(<>|<=|>=|=|<|>)|([^\s"“„”=<>]+)/gu;

/** `*` and `?` in what it is held against stand for any letters and for one. */
const like = (a: string, pattern: string): boolean =>
  new RegExp(`^${pattern.replace(/[\\^$.|+()[\]{}]/gu, String.raw`\$&`).replaceAll("*", ".*").replaceAll("?", ".")}$`, "su").test(a);

function holds(a: Value, op: string, b: Value): boolean {
  const order = a.number !== null && b.number !== null ? a.number - b.number : a.text < b.text ? -1 : a.text > b.text ? 1 : 0;
  const equal = a.number !== null && b.number !== null ? order === 0 : like(a.text, b.text);
  switch (op) {
    case "=":
      return equal;
    case "<>":
      return !equal;
    case "<":
      return order < 0;
    case ">":
      return order > 0;
    case "<=":
      return order <= 0;
    default:
      return order >= 0;
  }
}

function condition(code: string, values: readonly Value[], lid: string): Value | null {
  const valueIn = (text: string): Value => {
    const alone = /^\uE000(\d+)\uE001$/u.exec(text)?.[1];
    const said = text.replace(HELD, (_, k: string) => values[Number(k)]?.text ?? "");
    const number = alone === undefined ? null : (values[Number(alone)]?.number ?? null);
    return { text: said, number: number ?? numberIn(said, lid) };
  };
  const tokens = [...code.replace(/^\s*IF\b/iu, "").matchAll(TOKENS)].map((m) => ({ op: m[3], value: valueIn(m[1] ?? m[2] ?? m[4] ?? "") }));
  // With nothing on one side of the sign, that side is empty: a merge field that had no value left it so.
  const at = tokens.findIndex((t) => t.op !== undefined);
  if (at < 0 || at > 1) return null;
  const a = at === 0 ? { text: "", number: null } : tokens[0]?.value;
  const [sign, b, then, other] = tokens.slice(at);
  if (a === undefined || sign?.op === undefined || b === undefined || then === undefined) return null;
  return holds(a, sign.op, b.value) ? then.value : (other?.value ?? { text: "", number: null });
}

const FUNCTIONS: Readonly<Record<string, (xs: readonly number[]) => number>> = {
  SUM: (xs) => xs.reduce((a, b) => a + b, 0),
  PRODUCT: (xs) => xs.reduce((a, b) => a * b, 1),
  AVERAGE: (xs) => xs.reduce((a, b) => a + b, 0) / xs.length,
  MIN: (xs) => Math.min(...xs),
  MAX: (xs) => Math.max(...xs),
  ABS: ([x = Number.NaN]) => Math.abs(x),
  INT: ([x = Number.NaN]) => Math.floor(x),
  ROUND: ([x = Number.NaN, places = 0]) => Number(`${Math.round(Number(`${x}e${places}`))}e${-places}`),
};

/** A formula of numbers and signs; null for one that names cells or a function of another kind. */
function formula(code: string, values: readonly Value[], lid: string): Value | null {
  const picture = switchOf(code, "#");
  const body = code.replace(/^\s*=/u, "").replace(/\\[#*@][\s\S]*$/u, "");
  const list = pointOf(lid) === "," ? ";" : ",";
  const tokens = body.match(/\uE000\d+\uE001|\d[\d.,]*|[A-Za-z]+|[-+*/^%(),;]|\S/gu) ?? [];
  let at = 0;
  const fail = (): never => {
    throw new RangeError("not a formula of numbers");
  };
  const take = (what: string): boolean => (tokens[at] === what ? ((at += 1), true) : false);
  const one = (): number => {
    if (take("-")) return -one();
    if (take("(")) {
      const x = sum();
      return take(")") ? x : fail();
    }
    const token = tokens[at++] ?? fail();
    const held = /^\uE000(\d+)\uE001$/u.exec(token)?.[1];
    if (held !== undefined) {
      const v = values[Number(held)];
      return v?.number ?? (v?.text.trim() === "" ? 0 : (numberIn(v?.text ?? "", lid) ?? fail()));
    }
    const of = FUNCTIONS[token.toUpperCase()];
    if (of !== undefined && take("(")) {
      const xs = [sum()];
      while (take(list) || take(";")) xs.push(sum());
      return take(")") ? of(xs) : fail();
    }
    return numberIn(token, lid) ?? fail();
  };
  const power = (): number => {
    let x = one();
    while (take("%")) x /= 100;
    return take("^") ? x ** power() : x;
  };
  const product = (): number => {
    let x = power();
    for (;;) {
      if (take("*")) x *= power();
      else if (take("/")) x /= power();
      else return x;
    }
  };
  const sum = (): number => {
    let x = product();
    for (;;) {
      if (take("+")) x += product();
      else if (take("-")) x -= product();
      else return x;
    }
  };
  try {
    const x = Number(sum().toPrecision(15));
    if (at < tokens.length || !Number.isFinite(x)) return null;
    return { text: picture === null || picture === "" ? plainNumber(x, lid) : pictured(x, picture, lid), number: x };
  } catch (e) {
    if (e instanceof RangeError) return null;
    throw e;
  }
}
