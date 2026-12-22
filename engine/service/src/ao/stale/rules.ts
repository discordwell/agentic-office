// The words the rules of a workbook's sheets hold: a colour rule that tests a column for "Timber", a drop-down that
// offers it. Once every row that said it says "Wood" since a save, the rule colours nothing and the drop-down refuses
// the cells' own word, and neither shows an error. A drop-down's choices are typed, or read from cells. The same reading as a formula's (looked-up.ts): a next state, or a
// word another rule or the drop-down knows, is no new name.
import type { CellAt, RangeAt } from "@agentic-office/types";
import { listCells, valueOf } from "../../core/regions/index.ts";
import { Places } from "../../core/calc/index.ts";
import type { ConditionalFormat } from "../../core/sml/index.ts";
import { laneOf, ofStates, renamedIn, wordOf, type Lines } from "./held.ts";
import type { Untrue } from "./say.ts";
import { asksOf, type Asks } from "./sought.ts";

/** A rule of the sheet: its cells and what it looks for. */
interface Ruled {
  readonly area: RangeAt;
  readonly asks: Asks;
  /** The cell a drop-down reads the word from. */
  readonly source?: CellAt;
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

/** The words the choices of the drop-downs give, each as looked for in its own column. */
function offers(lines: Lines): Ruled[] {
  const places = new Places(lines.model);
  return lines.model.sheets.flatMap((s) =>
    s.validations.flatMap((v) => {
      const [area] = v.at;
      if (area === undefined || v.type !== "list") return [];
      const first = lines.a1(firstOf(area)).replace(/^.*!/u, "");
      const test = (word: string): string => `${first}="${word.replaceAll('"', '""')}"`;
      const asked = (word: string): Asks[] => asksOf(test(word), firstOf(area), places);
      if (v.listValues !== null) return v.listValues.flatMap(asked).map((asks) => ({ area, asks }));
      return listCells(lines.model, s, v).flatMap((c) => {
        const word = valueOf(c);
        return word?.kind === "text" ? asked(word.s).map((asks) => ({ area, asks, source: c.at })) : [];
      });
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
const IN_FORMAT = "in format.md, unless it means something else";

function untrue(now: Lines, left: readonly Left[], what: string, say: Said): Untrue[] {
  const read = (l: Left): string => (l.source === undefined ? "" : now.a1(l.source));
  const groups = Map.groupBy(left, (l) => [laneOf(l.asks.line), wordOf(l.asks.value), l.word, read(l)].join(" "));
  return [...groups.values()].flatMap((of) => {
    const [first] = of;
    if (first === undefined) return [];
    const areas = [...new Set(of.map((l) => now.area(l.area)))];
    const named = areas.length > 2 ? `${areas[0] ?? ""} and ${areas.length - 1} more` : areas.join(" and ");
    const at = `The ${what}${areas.length === 1 ? "" : "s"} on ${named}`;
    const own = wordOf(first.asks.value);
    const [seen, how] = say(own, now.area(first.asks.line), first.word, areas.length === 1);
    const from = read(first);
    const fix = from === "" ? `${how} ${IN_FORMAT}` : `Write "${first.word}" in ${from}, which ${areas.length === 1 ? "it reads" : "they read"}, unless it means something else`;
    return [{ key: `rule ${at} ${own} ${first.word}`, at, seen, fix, rank: 1, line: `${at}: ${seen}. ${fix}.` }];
  });
}

/** A word the cells of a drop-down's column hold in place of one it offers. */
export interface NewName {
  readonly line: RangeAt;
  readonly word: string;
}

/** What the work's new names left in the rules of the sheets, and those a drop-down does not offer yet. */
export function rulesUntrue(was: Lines, now: Lines): { readonly untrue: Untrue[]; readonly names: NewName[] } {
  const offered = leftIn(was, now, offers);
  const all = [
    ...untrue(now, leftIn(was, now, colours), "colour rule", (own, line, word, one) => [
      `${one ? "it looks" : "they look"} for "${own}" in ${line}, which says "${word}" since this work`,
      `Write "${word}" on ${one ? "its line" : "their lines"}`,
    ]),
    ...untrue(now, offered, "drop-down", (own, line, word, one) => [
      `${one ? "it offers" : "they offer"} "${own}", which ${line} calls "${word}" since this work`,
      `Write "${word}" for it on ${one ? "its line" : "their lines"}`,
    ]).map((u) => ({ ...u, always: true })),
  ];
  return { untrue: all, names: offered.map(({ asks, word }) => ({ line: asks.line, word })) };
}
