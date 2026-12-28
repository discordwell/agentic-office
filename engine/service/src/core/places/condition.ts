// What an IF field comes to once its merge fields have values (ECMA-376 Part 1 17.16.5.27): one of its two texts.
import type { Condition } from "./places.ts";

const TOKENS = /"([^"]*)"|[“„]([^”“]*)[”“]|(<>|<=|>=|=|<|>)|([^\s"“„”=<>]+)/gu;
const NUMBER = /^-?\d[\d,]*(?:\.\d+)?$/u;

/** `*` and `?` in what it is held against stand for any letters and for one. */
const like = (a: string, pattern: string): boolean =>
  new RegExp(`^${pattern.replace(/[\\^$.|+()[\]{}]/gu, String.raw`\$&`).replaceAll("*", ".*").replaceAll("?", ".")}$`, "su").test(a);

function holds(a: string, op: string, b: string): boolean {
  const [x, y] = [a, b].map((t) => (NUMBER.test(t.trim()) ? Number(t.replaceAll(",", "")) : null)) as [number | null, number | null];
  const order = x !== null && y !== null ? x - y : a < b ? -1 : a > b ? 1 : 0;
  const equal = x !== null && y !== null ? order === 0 : like(a, b);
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

/** The text it shows, or null where it is no condition that can be read. `valueOf`: what a merge field in it shows. */
export function outcomeOf(c: Condition, valueOf: (name: string, code: string) => string): string | null {
  // A value stands as one word of the code, whatever is in it.
  const values: string[] = [];
  const held = (value: string): string => `\uE000${values.push(value) - 1}\uE001`;
  let code = "";
  for (const p of c.parts) {
    const value = "text" in p ? null : "name" in p ? valueOf(p.name, p.code) : outcomeOf(p, valueOf);
    if ("text" in p) code += p.text;
    else if (value === null) return null;
    else code += held(value);
  }
  const said = (text: string): string => text.replace(/\uE000(\d+)\uE001/gu, (_, k: string) => values[Number(k)] ?? "");
  const tokens = [...code.replace(/^\s*IF\b/iu, "").matchAll(TOKENS)].map((m) => ({ op: m[3], text: said(m[1] ?? m[2] ?? m[4] ?? "") }));
  // With nothing on one side of the sign, that side is empty: a merge field that had no value left it so.
  const at = tokens.findIndex((t) => t.op !== undefined);
  if (at < 0 || at > 1) return null;
  const [a, sign, b, then, other] = [at === 0 ? { op: undefined, text: "" } : tokens[0], ...tokens.slice(at)];
  if (a === undefined || sign?.op === undefined || b === undefined || then === undefined) return null;
  return holds(a.text, sign.op, b.text) ? then.text : (other?.text ?? "");
}
