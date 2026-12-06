// TEXT as Excel rounds it. IronCalc 0.9.1's TEXT rounds a half to even (TEXT(2.5,"0") is 2) and drops the minus of
// some negatives (TEXT(-0.1,"0.0") is 0.1). Excel rounds half away from zero after its 15-digit step, and keeps the
// minus unless the value rounds to zero. IronCalc's ROUND rounds as Excel's does. So the engine is handed
// TEXT(ROUND(x,places),"code;-code") for a number.
import { soleToken } from "../formula/calls.ts";
import { callsOf, functionName, tokenizeFormula, type Tokens } from "../formula/index.ts";

/** One section: 0 or #,##0, then decimals of 0, then an optional percent sign. Excel's table covers these shapes. */
const DIGIT_CODE = /^(?:0|#,##0)(?:\.(0+))?(%?)$/u;

/** The decimals a digit code rounds its value to, a percent's two included; null for any other code. */
export function digitPlaces(code: string): number | null {
  const m = DIGIT_CODE.exec(code);
  return m === null ? null : (m[1]?.length ?? 0) + (m[2] === "%" ? 2 : 0);
}

interface Span {
  readonly from: number;
  readonly to: number;
  readonly arg: string;
  readonly code: string;
  readonly places: number;
}

function spansOf(t: Tokens): Span[] {
  const out: Span[] = [];
  for (const call of callsOf(t.list)) {
    const func = t.list[call.func];
    const [value, format] = call.args;
    if (func?.kind !== "func" || functionName(func.name) !== "TEXT") continue;
    if (value === undefined || format === undefined || call.args.length !== 2) continue;
    const code = t.list[soleToken(t.list, format) ?? -1];
    if (code?.kind !== "string") continue;
    const text = t.text.slice(code.start + 1, code.end - 1);
    const places = digitPlaces(text);
    const first = t.list[value[0]];
    const last = t.list[value[1] - 1];
    const close = t.list[call.close];
    if (places === null || first === undefined || last === undefined || close === undefined)
      continue;
    const arg = t.text.slice(first.start, last.end);
    out.push({ from: func.start, to: close.end, arg, code: text, places });
  }
  return out.sort((a, b) => a.from - b.from);
}

/**
 * The formula the engine computes for this stored text: each outermost TEXT with a digit code rounds a number first.
 * Text, a blank and anything else that is not a number still go to TEXT as written.
 */
export function engineText(stored: string): string {
  if (!/TEXT/iu.test(stored)) return stored;
  const tokenized = tokenizeFormula(stored);
  if (!tokenized.ok) return stored;
  let out = "";
  let at = 0;
  for (const s of spansOf(tokenized.tokens)) {
    if (s.from < at) continue;
    const x = engineText(s.arg);
    out += `${stored.slice(at, s.from)}IF(ISNUMBER(${x}),TEXT(ROUND(${x},${s.places}),"${s.code};-${s.code}"),TEXT(${x},"${s.code}"))`;
    at = s.to;
  }
  return out + stored.slice(at);
}
