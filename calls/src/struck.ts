// The lines that wait to go, for `read(file, { struck: true })`: those that a tracked change strikes to their end, or
// takes elsewhere, and the notes whose sign goes, which a file's lines leave out. They read as in the same file with them
// standing, of which they alone are laid out: a line struck in a long document costs nothing for the others.
import { atOnce, type Steps } from "@agentic-office/contracts/turns";
import { attr, noteRound, placesOf, placesWithin, REVISION_ELEMENTS, sameOf, viewOf, withStanding, type CountedItem, type Named, type StruckStanding } from "@agentic-office/service/core";
import { unitsOf } from "./compare/units.ts";
import { elementOf } from "./file-lines.ts";
import type { Laid, Layout } from "./layout.ts";
import { storiesOf } from "./revisions.ts";
import { linesAmong } from "./session.ts";
import type { Pending } from "./types.ts";

export interface StruckLine {
  /** As it is laid out in the file with those lines standing. */
  readonly line: Laid;
  readonly name: string;
  /** The element that it shows, in the file as it is. */
  readonly el: number;
  /** What it counts in its list, among all that stand; undefined for no item. */
  readonly item: CountedItem | undefined;
  /** What it reads, as two files are compared by it. */
  readonly words: string;
  readonly pending: readonly Pending[];
  /** The w:id of each tracked change that takes it away. */
  readonly by: ReadonlySet<string>;
  /** The line of the file that it stands behind; null for the start. */
  readonly after: Laid | null;
}
export interface Struck {
  /** The file with those lines standing, of which they alone are laid out. */
  readonly standing: Layout;
  /** Each with its name and what waits, in their order. */
  readonly lines: readonly StruckLine[];
}

const GOES = ["w:del", "w:moveFrom"];

const kept = new WeakMap<Layout, Struck | null>();
/** The lines of a file that wait to go; null where none does. Kept with its other lines. */
export function* struckSteps(layout: Layout): Steps<Struck | null> {
  const had = kept.get(layout);
  if (had !== undefined) return had;
  const made = yield* struckIn(layout);
  kept.set(layout, made);
  return made;
}

/** As struckSteps, where it is made already or few lines wait. */
export const struckOf = (layout: Layout): readonly StruckLine[] => atOnce(struckSteps(layout))?.lines ?? [];

function* struckIn(layout: Layout): Steps<Struck | null> {
  const stood = withStanding(layout.doc);
  if (stood === null) return null;
  const [here, there] = [storiesOf(layout.doc), storiesOf(stood.doc)];
  const goes = goingRound(stood, there);
  // A note's lines stand under its number, which its first has.
  const notes = new Set([...stood.again].flatMap(([scope, again]) => [...again.keys()].map((el) => noteOf(there, scope, el))));
  const standing = yield* linesAmong(layout, stood.doc, (b) => goes(b.scope, elementOf(b)) !== undefined || (isNotes(b.scope) && notes.has(noteOf(there, b.scope, elementOf(b)))));

  // What ends a section with a struck paragraph is a line of the file still.
  const own = new Set(layout.lines.map((l) => `${l.scope} ${l.kind} ${l.el}`));
  const all = layout.lines.flatMap((l) => l.pending);
  const nameOf = namesBeside(layout, standing, stood);
  const lineBefore = placesAmong(layout, stood);
  const words = new Map([...unitsOf(standing).values()].flat().map((u) => [u.line, u.words] as const));
  const counted = new Map(viewOf(stood.doc).stories.map((s) => [s.scope, s.counted] as const));
  const lines: StruckLine[] = [];
  for (const line of standing.lines) {
    const [n, m, el] = [here.get(line.scope), there.get(line.scope), goes(line.scope, line.el)];
    if (n === undefined || m === undefined || el === undefined) continue;
    const at = sameOf(m, line.el, n);
    if (own.has(`${line.scope} ${line.kind} ${at}`)) continue;
    const marks = marksOn(here, line.scope, el);
    const by = new Set(marks.flatMap((x) => x.at.map((i) => attr(x.n, i, "w", "id") ?? "")));
    lines.push({ line, name: nameOf(line), el: at, item: counted.get(line.scope)?.get(line.el), words: words.get(line) ?? "", pending: [...waiting(marks, by, all), ...ownPending(line, m, standing)], by, after: lineBefore(line, at) });
  }
  return { standing, lines };
}

const isNotes = (scope: Laid["scope"]): boolean => scope === "fn" || scope === "en";
/** The note that an element stands in, by its id; null for what stands in none. */
function noteOf(stories: ReadonlyMap<Laid["scope"], Named>, scope: Laid["scope"], el: number): string | null {
  const n = isNotes(scope) ? stories.get(scope) : undefined;
  return n === undefined ? null : `${scope}:${attr(n, noteRound(n, el), "w", "id") ?? ""}`;
}

/** What waits to go and is an element of the file as it stands, or holds it: by its element in the file. */
function goingRound({ again }: StruckStanding, there: ReadonlyMap<Laid["scope"], Named>): (scope: Laid["scope"], el: number) => number | undefined {
  return (scope, el) => {
    const [n, going] = [there.get(scope), again.get(scope)];
    for (let at = el; n !== undefined && going !== undefined && at >= 0; at = n.t.parent[at] ?? -1) if (going.has(at)) return going.get(at);
    return undefined;
  };
}

/** What is pending in a line itself: the rest of the document's changes have no line here, and the last page's are on the file's. */
function ownPending(l: Laid, n: Named, { end }: Layout): readonly Pending[] {
  const pending = end?.line === l ? l.pending.slice(0, end.from) : l.pending;
  if (pending.length === 0) return pending;
  const ids = idsWithin(n, l.el, [...REVISION_ELEMENTS]);
  return pending.filter((p) => p.id.split("+").some((id) => ids.has(id)));
}

/** A name is one line's: of lines that read alike one can have now what another had, and has that one's then. */
function namesBeside(layout: Layout, standing: Layout, { doc }: StruckStanding): (l: Laid) => string {
  const own = new Map(layout.lines.map((l) => [l.line as string, l] as const));
  const nameThere = (l: Laid): string | undefined => {
    const [n, m] = [storiesOf(layout.doc).get(l.scope), storiesOf(doc).get(l.scope)];
    const el = n === undefined || m === undefined || l.el < 0 ? -1 : sameOf(n, l.el, m);
    const b = viewOf(doc).stories.find((s) => s.scope === l.scope)?.blocks.find((x) => x.kind === l.kind && elementOf(x) === el);
    return b === undefined ? undefined : standing.anchorAt(b.scope, b.path);
  };
  return (l) => {
    let name: string = l.line;
    for (let k = 0, has = own.get(name); has !== undefined && k <= layout.lines.length; k++, has = own.get(name)) name = nameThere(has) ?? `${name}-struck`;
    return name;
  };
}

/** The line of the file that stands before an element of it that has none: notes stand in the order of their numbers, all else in the file's. */
function placesAmong({ doc, lines }: Layout, { doc: there }: StruckStanding): (l: Laid, el: number) => Laid | null {
  const stories = storiesOf(doc);
  const { noteNumbers } = viewOf(there).wdoc;
  const note = (scope: Laid["scope"], el: number): number => noteNumbers.get(noteOf(stories, scope, el) ?? "") ?? 0;
  const order = [...stories.keys()];
  const story = (scope: Laid["scope"]): number => (scope === "body" ? -3 : scope === "fn" ? -2 : scope === "en" ? -1 : order.indexOf(scope));
  const places = lines.map((l) => [story(l.scope), note(l.scope, l.el), l.el] as const);
  return (l, el) => {
    const [at, number] = [story(l.scope), note(l.scope, el)];
    return lines[places.findLastIndex(([s, k, e]) => (s - at || k - number || e - el) < 0)] ?? null;
  };
}

/** The ids of the tracked changes of these kinds in an element. */
const idsWithin = (n: Named, el: number, kinds: readonly string[]): ReadonlySet<string> =>
  new Set(kinds.flatMap((name) => placesWithin(n, name, el, n.t.pair[el] ?? el).map((i) => attr(n, i, "w", "id") ?? "")));

/** The tracked changes that take an element away, a note by its signs. */
interface Marks {
  readonly n: Named;
  readonly at: readonly number[];
}
function marksOn(stories: ReadonlyMap<Laid["scope"], Named>, scope: Laid["scope"], el: number): readonly Marks[] {
  const n = stories.get(scope);
  if (n === undefined) return [];
  const own = { n, at: GOES.flatMap((name) => placesWithin(n, name, el, n.t.pair[el] ?? el)).sort((a, b) => a - b) };
  if (n.name[el] !== "w:footnote" && n.name[el] !== "w:endnote") return [own];
  const id = attr(n, el, "w", "id");
  const signs = [...stories.values()].map((s): Marks => ({ n: s, at: placesOf(s, `${n.name[el] ?? ""}Reference`).flatMap((sign) => (attr(s, sign, "w", "id") === id ? takersOf(s, sign) : [])) }));
  return [...signs, own].filter((m) => m.at.length > 0);
}
/** The changes round an element that take it away. */
function takersOf(n: Named, el: number): number[] {
  const out: number[] = [];
  for (let at = el; at >= 0; at = n.t.parent[at] ?? -1) if (GOES.includes(n.name[at] ?? "")) out.push(at);
  return out;
}

/** What waits, as a line beside it tells it, by the numbers of its tracked changes. */
function waiting(marks: readonly Marks[], ids: ReadonlySet<string>, all: readonly Pending[]): Pending[] {
  const told = new Map(all.filter((p) => p.id.split("+").some((id) => ids.has(id))).map((p) => [p.id, p] as const));
  if (told.size > 0) return [...told.values()];
  const [{ n, at: [first] } = { n: null, at: [] }] = marks;
  if (n === null || first === undefined) return [];
  return [{ id: [...ids].join("+"), kind: n.name[first] === "w:del" ? "deletion" : "move", author: attr(n, first, "w", "author") ?? "", date: attr(n, first, "w", "date") ?? "", text: "" }];
}
