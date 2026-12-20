// HOUR, MINUTE and SECOND as Excel takes them: from the time rounded to the nearest second, a half up, carried into
// the minute, the hour and the next day. 07:00 on 12 May 2031 is stored as 47980.291666666664, a hair under 07:00,
// and is hour 7; 0:00:59.6 is minute 1, second 0. IronCalc 0.9.1 takes the hour from the fraction as it is, 6 there.
// So the engine is handed each part worked out from ROUND(x*86400,0), the whole seconds, where its own call gives a
// number; its own call's error stands (a negative value, a text it reads no number in).
import { callsOf, functionName, tokenizeFormula, type Tokens } from "../formula/index.ts";

/** Each part of a time of day from its whole seconds `s`. */
const PARTS: Readonly<Record<string, (s: string) => string>> = {
  HOUR: (s) => `MOD(INT(${s}/3600),24)`,
  MINUTE: (s) => `MOD(INT(${s}/60),60)`,
  SECOND: (s) => `MOD(${s},60)`,
};

interface Span {
  readonly from: number;
  readonly to: number;
  readonly fn: string;
  readonly arg: string;
}

function spansOf(t: Tokens): Span[] {
  const out: Span[] = [];
  for (const call of callsOf(t.list)) {
    const func = t.list[call.func];
    const [arg] = call.args;
    if (func?.kind !== "func" || arg === undefined || call.args.length !== 1) continue;
    const fn = functionName(func.name);
    const first = t.list[arg[0]];
    const last = t.list[arg[1] - 1];
    const close = t.list[call.close];
    if (PARTS[fn] === undefined || first === undefined || last === undefined) continue;
    if (close === undefined) continue;
    out.push({ from: func.start, to: close.end, fn, arg: t.text.slice(first.start, last.end) });
  }
  return out.sort((a, b) => a.from - b.from);
}

/**
 * The formula the engine computes for this one: each HOUR, MINUTE and SECOND from the whole seconds of its value. An
 * array formula's are too: where IronCalc cannot take IF over an array it gives #N/IMPL!, which stores no value.
 */
export function engineTime(stored: string): string {
  if (!/HOUR|MINUTE|SECOND/iu.test(stored)) return stored;
  const tokenized = tokenizeFormula(stored);
  if (!tokenized.ok) return stored;
  let out = "";
  let at = 0;
  for (const s of spansOf(tokenized.tokens)) {
    if (s.from < at) continue;
    const x = engineTime(s.arg);
    const own = `${s.fn}(${x})`;
    const part = PARTS[s.fn]?.(`ROUND((${x})*86400,0)`) ?? own;
    out += `${stored.slice(at, s.from)}IF(ISNUMBER(${own}),${part},${own})`;
    at = s.to;
  }
  return out + stored.slice(at);
}
