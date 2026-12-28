// COUNTIF, SUMIF, AVERAGEIF, their IFS forms, MAXIFS and MINIFS as Excel works them out: the range to sum or average is
// as large as the range the criterion looks at, from its own first cell; ranges of the IFS forms that differ in size
// give #VALUE!; and a criterion the engine takes otherwise is handed as others (criteria.ts), their results joined.
import { MAX_COLS, MAX_ROWS, type RangeAt } from "@agentic-office/types";
import type { FormulaNode } from "../formula/index.ts";
import { criterionOf, type Criterion, type Ways } from "./criteria.ts";
import { reference } from "./place-engine.ts";
import type { Rewriting, Rule } from "./rewriting.ts";
import type { ReadContext } from "./text-reading.ts";

type Kind = "COUNT" | "SUM" | "AVERAGE" | "MAX" | "MIN";
/** A range and what is asked of its cells; `plain` where the engine takes the criterion as it stands. */
interface Asked {
  readonly range: string;
  readonly criterion: Criterion;
  readonly plain: boolean;
}

const LOWEST = "-9.9E+307";
/** The most sets of criteria a call is parted into, and the most conditions it hangs on. */
const WAYS = 16;
const WHENS = 3;
const TOO_MANY =
  "more criteria that compare with a word than ao works out in one formula: count the rows a column of their own marks";
const LISTED =
  "several criteria at once in COUNTIF, SUMIF or one of their family, which IronCalc works out as one: write one call for each criterion";

const heightOf = (r: RangeAt): number => r.bottom - r.top + 1;
const widthOf = (r: RangeAt): number => r.right - r.left + 1;
const sameSize = (a: RangeAt, b: RangeAt): boolean =>
  heightOf(a) === heightOf(b) && widthOf(a) === widthOf(b);

/** The range as large as `like` from its own first cell, and `like`, both cut at the sheet's end. */
function sized(range: RangeAt, like: RangeAt): readonly [RangeAt, RangeAt] {
  const down = Math.min(heightOf(like), MAX_ROWS - range.top + 1);
  const across = Math.min(widthOf(like), MAX_COLS - range.left + 1);
  const cut = (r: RangeAt): RangeAt => ({
    ...r,
    bottom: r.top + down - 1,
    right: r.left + across - 1,
  });
  return [cut(range), cut(like)];
}

/** A range by its cells, or as the formula works it out. */
function placed(n: FormulaNode, r: Rewriting): string {
  const s = r.source(n);
  return s?.kind === "cells" ? r.area(s.range) : r.text(n);
}

/** The range to sum as large as the one looked at, that one, and whether both are as the formula names them. */
function ranges(looked: FormulaNode, summed: FormulaNode, r: Rewriting): readonly [string, string, boolean] {
  const [own, of] = [r.source(looked), r.source(summed)];
  if (looked === summed) return [placed(summed, r), placed(looked, r), true];
  if (own?.kind === "cells" && of?.kind === "cells") {
    const [range, like] = sized(of.range, own.range);
    return [r.area(range), r.area(like), sameSize(of.range, own.range)];
  }
  const like = placed(looked, r);
  const first =
    of?.kind === "cells"
      ? r.area({ ...of.range, bottom: of.range.top, right: of.range.left })
      : reference(summed, r);
  if (first === null) return [r.text(summed), like, true];
  return [`OFFSET(${first},0,0,ROWS(${like}),COLUMNS(${like}))`, like, false];
}

/** Each choice of one set of criteria a range, joined: the calls whose results make the whole. */
function choices(asked: readonly Asked[], ways: (c: Criterion) => Ways): string[] {
  let out: string[] = [""];
  for (const a of asked) {
    const each = ways(a.criterion).map((set) => set.map((c) => `,${a.range},${c}`).join(""));
    out = out.flatMap((before) => each.map((e) => before + e));
  }
  return out;
}

const sum = (calls: readonly string[]): string =>
  calls.length === 1 ? (calls[0] ?? "0") : `(${calls.join("+")})`;

function joined(kind: Kind, of: string, sets: readonly string[]): string {
  const count = sets.map((s) => `COUNTIFS(${s.slice(1)})`);
  if (kind === "COUNT") return sum(count);
  const sums = sets.map((s) => `SUMIFS(${of}${s})`);
  if (kind === "SUM") return sum(sums);
  if (sets.length === 1)
    return kind === "AVERAGE" ? `AVERAGEIFS(${of}${sets[0]})` : `_xlfn.${kind}IFS(${of}${sets[0]})`;
  const numbers = sets.map((s) => `COUNTIFS(${of},">=${LOWEST}"${s})`);
  if (kind === "AVERAGE") return `(${sum(sums)}/${sum(numbers)})`;
  const none = kind === "MAX" ? LOWEST : LOWEST.slice(1);
  const best = sets.map((s, i) => `IF(${numbers[i]}=0,${none},_xlfn.${kind}IFS(${of}${s}))`);
  return `IF(${sum(numbers)}=0,0,${kind}(${best.join(",")}))`;
}

/** The call over its ranges, for each way the conditions of its criteria may turn out. */
function handed(kind: Kind, of: string, asked: readonly Asked[], r: Rewriting): string | null {
  const whens = asked.map((a) => a.criterion).filter((c) => c.when !== null);
  if (whens.length > WHENS) return r.refuse(`${kind}IFS of ${TOO_MANY}`);
  const under = (rest: readonly Criterion[], met: ReadonlySet<Criterion>): string | null => {
    const [next, ...more] = rest;
    if (next?.when != null) {
      const [yes, no] = [under(more, new Set([...met, next])), under(more, met)];
      return yes === null || no === null ? null : `IF(${next.when.test},${yes},${no})`;
    }
    const sets = choices(asked, (c) => (c.when !== null && met.has(c) ? c.when.ways : c.ways));
    return sets.length > WAYS ? r.refuse(`${kind}IFS of ${TOO_MANY}`) : joined(kind, of, sets);
  };
  const body = under(whens, new Set());
  const names = asked.flatMap((a) => a.criterion.names);
  return body === null || names.length === 0 ? body : `_xlfn.LET(${names.join(",")},${body})`;
}

/** The rules of the family, for the year a text of a day with none is read in. */
export function criteriaRules(cx: ReadContext): ReadonlyMap<string, Rule> {
  const ask = (range: string, n: FormulaNode, r: Rewriting): Asked => {
    const several = r.many(n);
    if (several && r.array) r.refuse(LISTED);
    const own = several ? null : criterionOf(n, r, cx);
    const criterion = own ?? { ways: [[r.text(n)]], when: null, names: [] };
    return { range, criterion, plain: own === null };
  };

  /** COUNTIF, SUMIF and AVERAGEIF: one range and its criterion, and the range to sum. */
  const one =
    (kind: Kind): Rule =>
    (call, r) => {
      const [looked, asks, summed] = call.args;
      if (looked == null || asks == null) return null;
      const [range, like, same] = ranges(looked, summed ?? looked, r);
      const asked = ask(like, asks, r);
      return same && asked.plain ? null : handed(kind, range, [asked], r);
    };

  /** The IFS forms: pairs of a range and its criterion after the range to sum, where there is one. */
  const several =
    (kind: Kind): Rule =>
    (call, r) => {
      const args = kind === "COUNT" ? [call.args[0] ?? null, ...call.args] : call.args;
      const [of, ...pairs] = args.flatMap((a) => (a === null ? [] : [a]));
      if (of === undefined || pairs.length !== args.length - 1 || pairs.length % 2 !== 0) return null;
      const looked = pairs.filter((_, i) => i % 2 === 0);
      const [like, ...others] = [of, ...looked].flatMap((n) => {
        const s = r.source(n);
        return s?.kind === "cells" ? [s.range] : [];
      });
      if (like !== undefined && others.some((a) => !sameSize(a, like))) return "#VALUE!";
      const asked = looked.flatMap((n, i) => {
        const criterion = pairs[i * 2 + 1];
        return criterion === undefined ? [] : [ask(placed(n, r), criterion, r)];
      });
      return asked.every((a) => a.plain) ? null : handed(kind, placed(of, r), asked, r);
    };

  return new Map<string, Rule>([
    ["COUNTIF", one("COUNT")],
    ["SUMIF", one("SUM")],
    ["AVERAGEIF", one("AVERAGE")],
    ["COUNTIFS", several("COUNT")],
    ["SUMIFS", several("SUM")],
    ["AVERAGEIFS", several("AVERAGE")],
    ["MAXIFS", several("MAX")],
    ["MINIFS", several("MIN")],
  ]);
}
