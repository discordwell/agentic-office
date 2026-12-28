// What a program that writes the whole file anew does to it everywhere is no person's change: borders written on each
// cell, a style's other name, a font it does not have. A value that nearly every line which had it has otherwise now is
// told in a note, by its name, and not among the changes.
import { partXml, turnsSaid, viewOf, type Look, type Turn } from "@agentic-office/service/core";
import type { Laid, Layout } from "../layout.ts";
import type { Note } from "../types.ts";
import type { Pairs } from "./compare.ts";
import { lookOf, type Unit } from "./units.ts";

/** Most lines keep their markup when a file is only changed, and nearly all where another program did it. */
const KEPT = 0.5;
const KEPT_BY_ANOTHER = 0.95;
/** Of the lines that had a value, the share that has another: from here on it is a habit, on more lines than one. */
const HABIT = 0.8;
/** What programs write their own way on a line here and there, and hardly anybody sets by hand. */
const ITS_OWN: ReadonlySet<string> = new Set([
  ..."fixed columns|indent of the table|language|character style|column widths|lines|tab stops|alt text|turned|header from the edge|footer from the edge|between columns|page numbers from".split("|"),
]);
/** The marks told by name alone that a person sets; every other of that kind is markup that programs write their own way. */
const BY_NAME: ReadonlySet<string> = new Set(["~all capitals", "~small capitals", "~shading of words", "~the picture"]);
const itsOwn = ({ name, was, now }: Turn): boolean =>
  ITS_OWN.has(name) || (name.startsWith("~") && !BY_NAME.has(name)) || (name === "size" && (was ?? now ?? "").includes("×") && (was === null || now === null));

/** A program writes the files it wrote before with the same measures and colours: one that is another there is a person's doing. */
const OF_NAMES: ReadonlySet<string> = new Set(["font", "style", "table style", "language", "numbers"]);
const set = ({ name, was, now }: Turn): boolean =>
  was !== null && now !== null && !OF_NAMES.has(name) && !/ font$|^font /u.test(name) && !(name === "line spacing" && Math.abs(Number(was) - Number(now)) <= 0.02);

const NOISE = /\s(?:w:rsid\w*|w14:(?:paraId|textId))="[^"]*"|<w:(?:proofErr|lastRenderedPageBreak|bookmarkStart|bookmarkEnd)\b[^>]*>/gu;

/**
 * The program that wrote the newer file whole anew, as it calls itself; null where the file was only changed: most
 * lines, or nearly all, have their markup, or the same program wrote both, which a person had change every line.
 */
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
  if (by === first && rootOf(before) === rootOf(after)) return null;
  return by ?? "another program";
}
/** The start tag of the document's own part, whose namespaces each program writes its own way. */
function rootOf({ doc }: Layout): string {
  const n = viewOf(doc).wdoc.stories.find((s) => s.scope === "body")?.named;
  return n === undefined ? "" : n.t.source.slice(n.t.start[n.t.root], n.t.start[n.t.root + 1]);
}
function programOf({ doc }: Layout): string | undefined {
  const app = partXml(doc, "/docProps/app.xml");
  return app?.ok === true ? /<(?:\w+:)?Application>([^<\/]+)/u.exec(app.xml.text)?.[1]?.trim() : undefined;
}

/** Whether the same program, by its name, wrote both files. */
export const ownAnew = (before: Layout, after: Layout): boolean => programOf(after) !== undefined && programOf(before) === programOf(after);

const keyOf = (t: Turn): string => (t.name.startsWith("~") ? t.name : `${t.name}\u0000${t.was ?? ""}\u0000${t.now ?? ""}`);
/** Two lengths that round otherwise; a size of letters is no length. */
const near = ({ name, was, now }: Turn): boolean => {
  if (name === "size" || !(name === "column widths" || `${was ?? ""}${now ?? ""}`.includes(" pt"))) return false;
  const numbers = (v: string | null): number[] => (v ?? "0").match(/-?\d+(?:\.\d+)?/gu)?.map(Number) ?? [];
  const [p, q] = [numbers(was), numbers(now)];
  return p.length > 0 && p.length === q.length && p.every((x, k) => Math.abs(x - (q[k] ?? 0)) <= (p.length > 1 ? 1 : 0.5));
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
  after: Layout,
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
    // A value a line's look has not is one it could have only where it is of the kind: a table's, a cell's, words'.
    const kinds: readonly (readonly [string, readonly Look[]])[] = [
      [u.kind, own],
      ["paragraph", paras.map((p) => p.own)],
      ["words", paras.flatMap((p) => p.words.map((w) => w.look))],
    ];
    for (const [kind, looks] of kinds)
      for (const { turn } of lines.values()) if (kindOf(turn) === kind && looks.some((look) => (look.get(turn.name) ?? null) === turn.was)) values.add(keyOf(turn));
    for (const v of values) stood.set(v, (stood.get(v) ?? 0) + 1);
  }
  const habits = new Map<string, { readonly turn: Turn; readonly count: number }>();
  for (const [key, x] of lines)
    if (near(x.turn) || (x.count === 1 || itsOwn(x.turn) ? itsOwn(x.turn) : x.turn.name.startsWith("~") || (!(set(x.turn) && ownAnew(before, after)) && x.count >= (stood.get(key) ?? 0) * HABIT))) habits.set(key, x);
  const styles = new Set([...viewOf(after.doc).wdoc.sheet.byId.values()].map((s) => (s.name ?? s.id).toLowerCase()));
  // A style that the file still has by its name is no other name of one: somebody gave the lines another style.
  const renamed = (t: Turn): boolean => t.name !== "style" || !styles.has((t.was ?? "").toLowerCase());
  const is = (t: Turn): boolean => (habits.has(keyOf(t)) && renamed(t)) || itsOwn(t) || near(t);
  const told = [...habits.values()].filter(({ turn }) => !near(turn) && renamed(turn)).sort((a, b) => b.count - a.count);
  if (told.length === 0) return { is, note: null };
  const most = told.slice(0, 6).map(({ turn, count }) => `${turnsSaid([turn])} (${String(count)} ${count === 1 ? "line" : "lines"})`);
  const more = told.length > 6 ? `; and ${String(told.length - 6)} more` : "";
  return { is, note: anewSaid(program, most.join("; ") + more) };
}

export const anewSaid = (program: string, what: string): Note => ({
  code: "written_anew",
  line: null,
  said: `The newer file was written whole by ${program}. What is otherwise on nearly every line alike is taken for its doing and is not among the changes: ${what}.`,
});
export const byHand = (t: Turn): boolean => !itsOwn(t) && !near(t);

const OF_TABLES = new Set("table style|column widths|fixed columns|indent of the table|floating|~width of the table|~margins of the cells|~shading of the table".split("|"));
const OF_ROWS = new Set("height|header row|kept on one page|columns covered|joined downwards|lines|vertical alignment|text direction|~margins of the cell".split("|"));
const OF_WORDS = new Set(
  "font|size|bold|italic|underlined|struck|double struck|place|hidden|colour|highlight|language|character style|link to|alt text|turned|~all capitals|~small capitals|~letter spacing|~kerning|~raised or lowered words|~letter width|~shading of words|~border of words|~place on the page|~cut of the picture|~fill or line of the object|~look of the words in it|~the picture|~the chart".split("|"),
);
/** What has a value: a table's line, a row with its cells, a paragraph, or words and objects. */
function kindOf({ name }: Turn): string {
  if (OF_TABLES.has(name)) return "table";
  if (OF_ROWS.has(name)) return "row";
  return OF_WORDS.has(name) ? "words" : "paragraph";
}

/** What a program builds anew from the rest of the file: a table of contents, a list of figures, an index. */
const REBUILT = /⟦(?:TOC|INDEX)\b|^table of contents\b/u;
export function rebuilt(u: Unit | undefined): boolean {
  if (u === undefined) return false;
  const body = u.blocks[0]?.body;
  return REBUILT.test(u.words) || (body?.k === "text" && /^(?:toc|index|contents) ?\d*$|^table of (?:figures|authorities)$/iu.test(body.style)) || (body?.k === "opaque" && body.description === "table of contents");
}
