// The colour rules a save makes, written on their sheet: a new <conditionalFormatting> after the sheet's last, or a
// rule of a standing one written anew in its place. A rule's priority is its order, so a new one put before a standing
// rule takes its number and the sheet's rules from it on go one down, those of the extLst with them.
import { formatA1, type NewRule, type RangeAt } from "@agentic-office/types";
import { attrAt, attrSplice, childNamed, childrenNamed } from "../refs/sheet-xml.ts";
import {
  elementRange,
  localName,
  tagName,
  type XmlSplice,
  type XmlTokens,
} from "../xml/index.ts";
import { ruleXml } from "./rule-xml.ts";

/** A new rule's rules, each with its look's index in the workbook's dxfs; null for one that stays as the file has it. */
export interface RuleMade {
  readonly rules: readonly ({ readonly rule: NewRule; readonly dxf: number | null } | null)[];
  /** The priority the new rule takes; none: after every rule of the sheet. */
  readonly first?: number | undefined;
}

/** A rule to write: where it goes (`el` the standing element, null for a new one) and what it holds. */
export interface MadeAt {
  readonly el: number | null;
  readonly to: readonly RangeAt[];
  readonly made: RuleMade;
}

/** The rules of the sheet that have a priority: <cfRule> elements, the x14 ones of its extLst too. */
function prioritized(t: XmlTokens): { readonly el: number; readonly n: number }[] {
  const x14 = childrenNamed(t, t.root, "extLst")
    .flatMap((e) => childrenNamed(t, e, "ext"))
    .flatMap((e) => childrenNamed(t, e, "conditionalFormattings"));
  return [t.root, ...x14]
    .flatMap((p) => childrenNamed(t, p, "conditionalFormatting"))
    .flatMap((c) => childrenNamed(t, c, "cfRule"))
    .flatMap((el) => {
      const n = Number(attrAt(t, el, "priority")?.value ?? "");
      return Number.isInteger(n) && n > 0 ? [{ el, n }] : [];
    });
}

interface Numbers {
  /** Each new rule's priority, in the order given. */
  readonly made: readonly number[];
  /** Each standing priority that moves, and to what. */
  readonly moved: ReadonlyMap<number, number>;
}

/** New rules placed among the standing priorities `held`, each before the first of them at or past its `first`. */
export function prioritiesOf(held: readonly number[], firsts: readonly (number | undefined)[]): Numbers {
  const made = new Map<number, number>();
  const moved = new Map<number, number>();
  let last = 0;
  const place = (upTo: number): void => {
    firsts.forEach((f, k) => {
      if (!made.has(k) && (f ?? Infinity) <= upTo) made.set(k, ++last);
    });
  };
  for (const n of [...new Set(held)].toSorted((a, b) => a - b)) {
    place(n);
    const now = Math.max(n, last + 1);
    if (now !== n) moved.set(n, now);
    last = now;
  }
  place(Infinity);
  return { made: firsts.map((_, k) => made.get(k) ?? 0), moved };
}

const rulesOf = (r: MadeAt) => r.made.rules.flatMap((x) => (x === null ? [] : [x]));

const prefixOf = (t: XmlTokens): string => {
  const root = tagName(t, t.root);
  return root.slice(0, root.length - localName(root).length);
};

/** Where a new <conditionalFormatting> goes: after the last, else before the first of `after`, else at the end. */
function placeFor(t: XmlTokens, after: readonly string[]): number {
  const last = childrenNamed(t, t.root, "conditionalFormatting").at(-1);
  if (last !== undefined) return elementRange(t, last).to;
  const next = after.map((n) => childNamed(t, t.root, n)).find((e) => e !== undefined);
  return next === undefined
    ? (t.start[t.pair[t.root] ?? t.root] ?? 0)
    : elementRange(t, next).from;
}

const isOn = (t: XmlTokens, el: number, name: string): boolean =>
  ["1", "true"].includes(attrAt(t, el, name)?.value ?? "");

/** A standing element's rules written anew where its line gives them other words, each at its own priority. */
function rewritten(t: XmlTokens, r: MadeAt, moved: ReadonlyMap<number, number>): Map<number, XmlSplice> {
  const out = new Map<number, XmlSplice>();
  childrenNamed(t, r.el ?? t.root, "cfRule").forEach((c, k) => {
    const x = r.made.rules[k];
    if (x === null || x === undefined) return;
    const n = Number(attrAt(t, c, "priority")?.value ?? "1");
    const text = ruleXml(x.rule, {
      prefix: prefixOf(t),
      priority: moved.get(n) ?? n,
      dxf: x.dxf,
      to: r.to,
      stops: isOn(t, c, "stopIfTrue"),
    });
    out.set(c, { ...elementRange(t, c), text });
  });
  return out;
}

/** A new element with its rules, which take the priorities `numbers` in order. */
function fresh(t: XmlTokens, r: MadeAt, numbers: readonly number[]): string {
  const p = prefixOf(t);
  const rules = rulesOf(r).map((x, k) =>
    ruleXml(x.rule, { prefix: p, priority: numbers[k] ?? 1, dxf: x.dxf, to: r.to, stops: false }),
  );
  const sqref = r.to.map((a) => formatA1(a, null)).join(" ");
  return `<${p}conditionalFormatting sqref="${sqref}">${rules.join("")}</${p}conditionalFormatting>`;
}

/** The splices that write the rules made; `gone`: the elements the save takes out, `after`: what CT_Worksheet has next. */
export function madeSplices(
  t: XmlTokens,
  rules: readonly MadeAt[],
  gone: ReadonlySet<number>,
  after: readonly string[],
): XmlSplice[] {
  if (rules.length === 0) return [];
  const dropped = new Set([...gone].flatMap((el) => childrenNamed(t, el, "cfRule")));
  const standing = prioritized(t).filter((r) => !dropped.has(r.el));
  const news = rules.filter((r) => r.el === null);
  // A PivotTable names its rules by their priorities, which then stay as they are.
  const pivot = childrenNamed(t, t.root, "conditionalFormatting").some((b) => isOn(t, b, "pivot"));
  const numbers = prioritiesOf(
    standing.map((r) => r.n),
    news.flatMap((r) => rulesOf(r).map(() => (pivot ? undefined : r.made.first))),
  );
  const anew = new Map(
    rules.flatMap((r) => (r.el === null ? [] : [...rewritten(t, r, numbers.moved)])),
  );
  const moved = standing.flatMap(({ el, n }) => {
    const now = numbers.moved.get(n);
    return now === undefined || anew.has(el) ? [] : [attrSplice(t, el, "priority", String(now))];
  });
  const place = placeFor(t, after);
  let k = 0;
  const added = news.map((r): XmlSplice => {
    const mine = numbers.made.slice(k, (k += rulesOf(r).length));
    return { from: place, to: place, text: fresh(t, r, mine) };
  });
  return [...anew.values(), ...moved, ...added];
}
