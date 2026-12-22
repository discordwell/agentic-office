// The words the rules of a workbook's sheets hold: a colour rule that tests a column for "Timber", a drop-down that
// offers it. Once every row that said it says "Wood" since a save, the rule colours nothing and the drop-down refuses
// the cells' own word, and neither shows an error. The same reading as a formula's (looked-up.ts): a next state, or a
// word another rule or the drop-down knows, is no new name.
import type { CellAt, RangeAt } from "@agentic-office/types";
import { Places } from "../../core/calc/index.ts";
import type { ConditionalFormat } from "../../core/sml/index.ts";
import { laneOf, ofStates, renamedIn, wordOf, type Lines } from "./held.ts";
import type { Untrue } from "./say.ts";
import { asksOf, type Asks } from "./sought.ts";

/** A rule of the sheet: its cells and what it looks for. */
interface Ruled {
  readonly area: RangeAt;
  readonly asks: Asks;
}

type Rule = ConditionalFormat["rules"][number];

/** A colour rule's test as a formula of the first of its cells; null for one that compares with no word. */
function testOf({ type, formulas: [test = ""] }: Rule, first: string): string | null {
  if (type === "expression") return test;
  const word = type === "cellIs" || /text|with$/iu.test(type) ? /"(?:[^"]|"")+"/u.exec(test) : null;
  return word === null ? null : `${first}=${word[0]}`;
}

const firstOf = (r: RangeAt): CellAt => ({ sheet: r.sheet, row: r.top, col: r.left });

function colours(lines: Lines): Ruled[] {
  const places = new Places(lines.model);
  return lines.model.sheets.flatMap((s) =>
    s.conditional.flatMap(({ at: [area], rules }) => {
      if (area === undefined) return [];
      const at = firstOf(area);
      const tests = rules.map((r) => testOf(r, lines.a1(at).replace(/^.*!/u, "")));
      return tests.flatMap((t) => (t === null ? [] : asksOf(t, at, places))).map((asks) => ({ area, asks }));
    }),
  );
}

/** The words the typed choices of the drop-downs give, each as looked for in its own column. */
function offers(lines: Lines): Ruled[] {
  const places = new Places(lines.model);
  return lines.model.sheets.flatMap((s) =>
    s.validations.flatMap(({ at: [area], listValues }) => {
      if (area === undefined || listValues === null) return [];
      const first = lines.a1(firstOf(area)).replace(/^.*!/u, "");
      const test = (word: string): string => `${first}="${word.replaceAll('"', '""')}"`;
      return listValues.flatMap((w) => asksOf(test(w), firstOf(area), places)).map((asks) => ({ area, asks }));
    }),
  );
}

interface Left extends Ruled {
  readonly word: string;
}

/** The rules that look for a word their column says another way since, one no such rule of the file as found knew. */
function leftIn(was: Lines, now: Lines, rules: (of: Lines) => readonly Ruled[]): Left[] {
  const known = new Set(rules(was).map(({ asks }) => `${laneOf(asks.line)} ${wordOf(asks.value).toLowerCase()}`));
  return rules(now).flatMap((r) => {
    if (r.asks.key !== null || now.finds(r.asks)) return [];
    const renamed = renamedIn(was, now, r.asks, r.asks);
    if (renamed === null || !renamed.all || known.has(`${laneOf(r.asks.line)} ${renamed.word.toLowerCase()}`)) return [];
    return ofStates(was, r.asks, renamed.word) ? [] : [{ ...r, word: renamed.word }];
  });
}

type Said = (own: string, line: string, word: string, one: boolean) => readonly [seen: string, fix: string];

function untrue(now: Lines, left: readonly Left[], what: string, say: Said): Untrue[] {
  const groups = Map.groupBy(left, (l) => [laneOf(l.asks.line), wordOf(l.asks.value), l.word].join(" "));
  return [...groups.values()].flatMap((of) => {
    const [first] = of;
    if (first === undefined) return [];
    const areas = [...new Set(of.map((l) => now.area(l.area)))];
    const named = areas.length > 2 ? `${areas[0] ?? ""} and ${areas.length - 1} more` : areas.join(" and ");
    const at = `The ${what}${areas.length === 1 ? "" : "s"} on ${named}`;
    const own = wordOf(first.asks.value);
    const [seen, how] = say(own, now.area(first.asks.line), first.word, areas.length === 1);
    const fix = `${how} in format.md, unless it means something else`;
    return [{ key: `rule ${at} ${own} ${first.word}`, at, seen, fix, rank: 1, line: `${at}: ${seen}. ${fix}.` }];
  });
}

/** What the work's new names left in the rules of the sheets. */
export function rulesUntrue(was: Lines, now: Lines): Untrue[] {
  return [
    ...untrue(now, leftIn(was, now, colours), "colour rule", (own, line, word, one) => [
      `${one ? "it looks" : "they look"} for "${own}" in ${line}, which says "${word}" since this work`,
      `Write "${word}" on ${one ? "its line" : "their lines"}`,
    ]),
    ...untrue(now, leftIn(was, now, offers), "drop-down", (own, line, word, one) => [
      `${one ? "it offers" : "they offer"} "${own}", which ${line} calls "${word}" since this work`,
      `Write "${word}" for it on ${one ? "its line" : "their lines"}`,
    ]),
  ];
}
