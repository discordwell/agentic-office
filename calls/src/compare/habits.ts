// What a program that writes the whole file anew does to it everywhere is no person's change: borders written on each
// cell, a style's other name, a font it does not have. A value that nearly every line which had it has otherwise now is
// told in a note, by its name, and not among the changes.
import { partXml, turnsSaid, type Turn } from "@agentic-office/service/core";
import type { Laid, Layout } from "../layout.ts";
import type { Note } from "../types.ts";
import type { Pairs } from "./compare.ts";
import { lookOf } from "./units.ts";

/** Most lines keep their markup when a file is only changed, and nearly all where another program did it. */
const KEPT = 0.5;
const KEPT_BY_ANOTHER = 0.95;
/** Of the lines that had a value, the share that has another: from here on it is a habit, on more lines than one. */
const HABIT = 0.8;
/** What a person sets by hand and no program changes by itself on one line. */
const BY_HAND: ReadonlySet<string> = new Set(
  ["bold", "italic", "underlined", "struck", "size", "colour", "highlight", "alignment", "font", "place", "shading", "style", "numbers", "list level", "page break before"],
);

const NOISE = /\s(?:w:rsid\w*|w14:(?:paraId|textId))="[^"]*"|<w:(?:proofErr|lastRenderedPageBreak|bookmarkStart|bookmarkEnd)\b[^>]*>/gu;

/** The program that wrote the newer file whole anew, as it calls itself; null where the file was only changed. */
export function writtenAnewBy(before: Layout, after: Layout, { was, units }: Pairs): string | null {
  let [same, all] = [0, 0];
  for (const [now, old] of was) {
    const [x, y] = [units.get(old), units.get(now)];
    if (x === undefined || y === undefined || x.words !== y.words || x.markup === "") continue;
    all++;
    if (x.markup === y.markup || x.markup.replace(NOISE, "") === y.markup.replace(NOISE, "")) same++;
  }
  const [by, first] = [programOf(after), programOf(before)];
  if (all === 0 || same >= all * (by === first ? KEPT : KEPT_BY_ANOTHER)) return null;
  return by ?? "another program";
}
function programOf({ doc }: Layout): string | undefined {
  const app = partXml(doc, "/docProps/app.xml");
  return app?.ok === true ? /<(?:\w+:)?Application>([^<\/]+)/u.exec(app.xml.text)?.[1]?.trim() : undefined;
}

const keyOf = (t: Turn): string => (t.name.startsWith("~") ? t.name : `${t.name}\u0000${t.was ?? ""}\u0000${t.now ?? ""}`);
const near = ({ was, now }: Turn): boolean => {
  const numbers = (v: string | null): number[] => (v ?? "0").match(/-?\d+(?:\.\d+)?/gu)?.map(Number) ?? [];
  const [p, q] = [numbers(was), numbers(now)];
  return p.length > 0 && p.length === q.length && p.every((x, k) => Math.abs(x - (q[k] ?? 0)) <= 1);
};

export interface Habits {
  /** Whether the program did this to every line, and no person to one. */
  readonly is: (t: Turn) => boolean;
  readonly note: Note | null;
}
export const NO_HABITS: Habits = { is: () => false, note: null };

/** What of `turns` the program did all through, and the note that names it. */
export function habitsOf(
  turns: ReadonlyMap<Laid, readonly Turn[]>,
  before: Layout,
  { was, units }: Pairs,
  program: string,
): Habits {
  // Only where the words are the same is the look of each of them known to be another.
  const same = [...was].filter(([now, old]) => units.get(now)?.words === units.get(old)?.words);
  const lines = new Map<string, { readonly turn: Turn; count: number }>();
  for (const some of same.map(([now]) => turns.get(now) ?? []))
    for (const [key, turn] of new Map(some.map((t) => [keyOf(t), t] as const))) {
      const had = lines.get(key);
      if (had === undefined) lines.set(key, { turn, count: 1 });
      else had.count++;
    }
  /** On how many of them a value stood before. */
  const stood = new Map<string, number>();
  for (const [, old] of same) {
    const u = units.get(old);
    if (u === undefined) continue;
    const { own, paras } = lookOf(before, u);
    const values = new Set<string>();
    for (const look of [...own, ...paras.flatMap((p) => [p.own, ...p.words.map((w) => w.look)])])
      for (const { turn } of lines.values()) if ((look.get(turn.name) ?? null) === turn.was) values.add(keyOf(turn));
    for (const v of values) stood.set(v, (stood.get(v) ?? 0) + 1);
  }
  const habits = new Map<string, { readonly turn: Turn; readonly count: number }>();
  for (const [key, x] of lines)
    if (near(x.turn) || (x.count === 1 ? !BY_HAND.has(x.turn.name) : x.turn.name.startsWith("~") || x.count >= (stood.get(key) ?? 0) * HABIT)) habits.set(key, x);
  const is = (t: Turn): boolean => habits.has(keyOf(t)) || near(t);
  const told = [...habits.values()].filter(({ turn }) => !near(turn)).sort((a, b) => b.count - a.count);
  if (told.length === 0) return { is, note: null };
  const most = told.slice(0, 6).map(({ turn, count }) => `${turnsSaid([turn])} (${String(count)} ${count === 1 ? "line" : "lines"})`);
  const more = told.length > 6 ? `; and ${String(told.length - 6)} more` : "";
  return { is, note: anewSaid(program, most.join("; ") + more) };
}

export const anewSaid = (program: string, what: string): Note => ({
  code: "written_anew",
  line: null,
  said: `The newer file was written whole by ${program}. What it did to the look of the lines all through is no change of anybody's: ${what}.`,
});
export const byHand = (t: Turn): boolean => BY_HAND.has(t.name) && !near(t);
