// The error LEFT, which stands for a value left for Excel (rewriting.ts), inside a function that gives another value for
// an error, as IFERROR(EDATE(A2,1),""): it is no error of Excel's, so it comes out of that function as it stands, and
// the formula's cell is left for Excel.
import { WHY_UNWRITTEN } from "./number-text.ts";
import { HIDES, LEFT, pastLeft, type Rule } from "./rewriting.ts";

const handedOn: Rule = (call, r) => {
  const [value, ...more] = call.args;
  if (value == null) return null;
  // Several values may hold it beside others, so none is given where a branch of the formula was cut.
  if (r.array || r.many(value))
    return r.written(value, new Map()).includes(LEFT) ? r.refuse(WHY_UNWRITTEN) : null;
  const text = r.text(value);
  if (!text.includes(LEFT)) return null;
  const v = r.name();
  const rest = more.map((a) => `,${a === null ? "" : r.text(a)}`).join("");
  return `_xlfn.LET(${v},${text},${pastLeft(v, `${call.name}(${v}${rest})`)})`;
};

export const hiddenRules: ReadonlyMap<string, Rule> = new Map([...HIDES].map((fn) => [fn, handedOn] as const));
