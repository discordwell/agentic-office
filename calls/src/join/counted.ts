// The proof of a join, which needs no knowledge of how it was made: each word stands in the file as often as in `now`,
// more or less by as much as `theirs` has it more or less than `base`; or both sides changed it alike, or a clash has it.
// What a form's field holds is seen likewise, as many show it by no word: a tick, a choice, a date's day.
import { attr, child, decodeText, viewOf, wordsOf } from "@agentic-office/service/core";
import { rebuilt } from "../compare/habits.ts";
import { unitsOf } from "../compare/units.ts";
import type { Laid, Layout } from "../layout.ts";
import type { Part } from "../types.ts";

type Count = Map<string, number>;

/** A field shows its number or its day anew, and a picture has no words. */
const SIGN = /⟦[^⟧]*⟧/gu;
export const readIn = (words: string): string[] =>
  wordsOf(words.replace(SIGN, " ").replace(/\u00ad/gu, "").replace(/[\u0001\u0002⇥]/gu, " ")).flatMap((w) => (w.kind === "space" ? [] : [w.key]));

/** What is counted by itself: the text, what stands on each page, the notes, and what comments say. */
const PLACES: readonly (readonly Part[])[] = [["body"], ["header", "footer"], ["footnotes", "endnotes"], []];
interface Read {
  readonly words: string;
  readonly at: number;
  readonly line: Laid;
}

/** The notes of a file: which one a line is in, and to which ones the marks in a line lead, or all marks. */
function notesOf(layout: Layout): { readonly of: (l: Laid) => string | null; readonly marks: (l: Laid | null) => string[] } {
  const { stories } = viewOf(layout.doc).wdoc;
  const story = (scope: Laid["scope"]) => stories.find((s) => s.scope === scope)?.named;
  const marksIn = (xml: string): string[] => [...xml.matchAll(/<w:(foot|end)noteReference\b[^>]*\sw:id="([^"]*)"/gu)].map((m) => `${m[1] === "foot" ? "fn" : "en"} ${m[2] ?? ""}`);
  return {
    of: ({ scope, el }) => {
      const n = story(scope);
      for (let at = el; n !== undefined && at >= 0; at = n.t.parent[at] ?? -1) if (/^w:(?:foot|end)note$/u.test(n.name[at] ?? "")) return `${scope} ${attr(n, at, "w", "id") ?? ""}`;
      return null;
    },
    marks: (l) => {
      if (l === null) return stories.flatMap((s) => marksIn(s.named.t.source));
      const n = story(l.scope);
      return n === undefined || l.el < 0 ? [] : marksIn(n.t.source.slice(n.t.start[l.el], n.t.start[(n.t.pair[l.el] ?? l.el) + 1]));
    },
  };
}

/** What the comments say that begin, end or have their sign on one of these lines, with their answers. */
function remarksOn(layout: Layout, lines: ReadonlySet<Laid>): string[] {
  const { stories } = viewOf(layout.doc).wdoc;
  const ids = new Set(
    layout.lines.flatMap((l) => {
      const n = lines.has(l) && l.el >= 0 ? stories.find((s) => s.scope === l.scope)?.named : undefined;
      if (n === undefined) return [];
      const xml = n.t.source.slice(n.t.start[l.el], n.t.start[(n.t.pair[l.el] ?? l.el) + 1]);
      return [...l.comments.map((c) => c.id), ...[...xml.matchAll(/<w:comment(?:RangeStart|RangeEnd|Reference)\b[^>]*\sw:id="([^"]*)"/gu)].map((m) => `cmt:${m[1] ?? ""}`)];
    }),
  );
  return layout.lines.flatMap((l) => l.comments.flatMap((c) => ([c, ...c.answers].some((x) => ids.has(x.id)) ? [c, ...c.answers].map((x) => x.text) : [])));
}

/** The same with what stands in controls, which one of the files can have round words that the others have without. */
const readInside = (words: string): string[] => readIn(words.replace(/⟦control "([^⟦⟧]*)"⟧/gu, " $1 "));

/**
 * What the lines of one of the places in a file read, each as often as it does. A table's own line reads as its rows
 * do, a text box comes whole or not at all, and a table of contents is built anew.
 */
function linesIn(layout: Layout, place: readonly Part[]): Map<string, Read[]> {
  const out = new Map<string, Read[]>();
  const said = place.length > 0 ? [] : layout.lines.flatMap((line) => line.comments.flatMap((c) => [c, ...c.answers].map((x) => ({ words: x.text, at: 0, line }))));
  // One that went with its mark can be left in the file, where nobody sees it.
  const notes = place.includes("footnotes") ? notesOf(layout) : null;
  const marks = new Set(notes?.marks(null));
  const seen = (l: Laid): boolean => notes === null || marks.has(notes.of(l) ?? "");
  const some = place.flatMap((part) => (unitsOf(layout).get(part) ?? []).filter((u) => (u.kind === "text" || u.kind === "row") && !rebuilt(u) && seen(u.line)));
  for (const u of [...some, ...said]) {
    if (u.words === "") continue;
    const had = out.get(u.words);
    if (had === undefined) out.set(u.words, [u]);
    else had.push(u);
  }
  return out;
}
/** The lines of one that the other has not, or has less often. */
const beyond = (of: ReadonlyMap<string, Read[]>, other: ReadonlyMap<string, Read[]>): Read[] => [...of].flatMap(([words, units]) => units.slice(other.get(words)?.length ?? 0));

export interface Joined {
  readonly base: Layout;
  readonly theirs: Layout;
  readonly now: Layout;
  readonly file: Layout;
  /** Whether a change of `theirs` is told of a line of `base` or of `theirs`: what is not told does not come over. */
  readonly told: (l: Laid) => boolean;
  /** What comes over waits to be decided: a comment stays with what is struck. */
  readonly tracked: boolean;
  /** All of it was asked for, and not single changes. */
  readonly whole: boolean;
  /** The lines of the clashes, with a table's rows and the notes of a line. */
  readonly met: ReadonlySet<Laid>;
  /** Of those, the ones whose words the clashes' texts say. */
  readonly shown: ReadonlySet<Laid>;
  /** What the comments say that are in a clash or a note. */
  readonly talked: readonly string[];
}
/** The words of the lines in clashes. Of a table that stays whole for a word somebody wrote in it, that is all its words. */
const clashWords = (files: readonly Layout[], met: ReadonlySet<Laid>, readIn: (words: string) => string[]): Set<string> =>
  new Set(met.size === 0 ? [] : files.flatMap((l) => [...unitsOf(l).values()].flatMap((units) => units.filter((u) => met.has(u.line)).flatMap((u) => readIn(u.words.replaceAll("\n", " "))))));

/** The words that stand in the file too often or not often enough, in their order there; none where all are accounted for. */
export const lostWords = (joined: Joined): string[] =>
  PLACES.flatMap((place) => {
    const words = unaccounted(joined, place, readIn);
    // Two words between which a control or a picture went read as one: then every letter is there all the same.
    return words.length === 0 || unaccounted(joined, place, (line) => readIn(line).flatMap((w) => [...w])).length === 0 || unaccounted(joined, place, readInside).length === 0 ? [] : words;
  });
function unaccounted({ base, theirs, now, file, told, tracked, whole, met, shown, talked }: Joined, place: readonly Part[], readIn: (words: string) => string[]): string[] {
  const add = (to: Count, some: readonly Read[], by: 1 | -1): void => {
    for (const u of some) for (const w of readIn(u.words)) to.set(w, (to.get(w) ?? 0) + by);
  };
  const more = (gone: readonly Read[], came: readonly Read[]): Count => {
    const out: Count = new Map();
    add(out, gone, -1);
    add(out, came, 1);
    return out;
  };
  const [B, T, N, F] = [base, theirs, now, file].map((l) => linesIn(l, place)) as [Map<string, Read[]>, Map<string, Read[]>, Map<string, Read[]>, Map<string, Read[]>];
  const [gone, came] = [beyond(B, T).filter((u) => told(u.line)), beyond(T, B).filter((u) => told(u.line))];
  const [did, made] = [more(gone, came), more(beyond(N, F), beyond(F, N))];
  const off = [...new Set([...did.keys(), ...made.keys()])].filter((w) => (did.get(w) ?? 0) !== (made.get(w) ?? 0));
  if (off.length === 0) return [];
  // Whatever both sides took out or put in is in the file as `now` has it, once: so much less can have come over.
  const count = (some: readonly Read[]): Count => more([], some);
  const [gT, cT, gN, cN] = [count(gone), count(came), count(beyond(B, N)), count(beyond(N, B))];
  const clash = clashWords([base, theirs, now], met, readIn);
  // A word that is not in the file is told only where the clash says it, and not where it stood in one of its lines.
  const said = place.includes("body") ? clashWords([base, theirs, now], shown, readIn) : clash;
  if (place.length === 0) for (const text of [...talked, ...[base, theirs, now].flatMap((l) => remarksOn(l, met))]) for (const w of readIn(text)) clash.add(w);
  // A line that stands in a clash has its notes with it.
  if (met.size > 0 && place.includes("footnotes"))
    for (const l of [base, theirs, now]) {
      const notes = notesOf(l);
      const told = new Set([...met].filter((x) => l.lines.includes(x)).flatMap(notes.marks));
      if (told.size > 0) for (const [words, some] of linesIn(l, place)) if (some.some((u) => told.has(notes.of(u.line) ?? ""))) for (const w of readIn(words)) clash.add(w);
    }
  // Words that somebody typed into a table of contents can stand there without it.
  for (const l of [base, theirs, now]) for (const u of unitsOf(l).get("body") ?? []) if (rebuilt(u)) for (const w of readIn(u.words.replace(/[⟦⟧"]|\w+: "/gu, " "))) for (const some of [clash, said]) some.add(w);
  const wrong = off.filter((w) => {
    const [d, f] = [did.get(w) ?? 0, made.get(w) ?? 0];
    if ((f < d ? said : clash).has(w)) return false;
    const alike = (x: Count, y: Count): number => Math.min(x.get(w) ?? 0, y.get(w) ?? 0);
    const [least, out] = [d - alike(cT, cN), d + alike(gT, gN)];
    const most = tracked && place.length === 0 ? Math.max(out, 0) : out;
    return whole ? f < least || f > most : f < Math.min(0, -(gT.get(w) ?? 0)) || f > (cT.get(w) ?? 0);
  });
  if (wrong.length === 0) return [];
  const order = [...T.values(), ...N.values()].flat().sort((a, b) => a.at - b.at).flatMap((u) => readIn(u.words));
  const first = new Map(order.map((w, k) => [w, k] as const).reverse());
  return wrong.sort((a, b) => (first.get(a) ?? 0) - (first.get(b) ?? 0));
}

/** What the lines of a file read between which an end waits struck, as they do once somebody accepts that: one line, in a cell too. */
function linesOnceAccepted(file: Layout): string[] {
  const n = viewOf(file.doc).wdoc.stories.find((s) => s.scope === "body")?.named;
  if (n === undefined || !n.t.source.includes("<w:del ")) return [];
  const words = (el: number): string => decodeText(n.t.source.slice(n.t.start[el], n.t.start[(n.t.pair[el] ?? el) + 1]).replace(/<w:tab\/>/gu, "\t").replace(/<w:(?:instrText|delText|pPr)\b.*?<\/w:(?:instrText|delText|pPr)>|<[^>]*>/gsu, ""));
  const goesOn = (el: number): boolean => child(n, child(n, child(n, el, "w:pPr"), "w:rPr"), "w:del") >= 0;
  const out: string[] = [];
  let before = "";
  // As lines are read, with their breaks, notes and fields; a cell's are one line of its row, and are read from the markup.
  for (const u of unitsOf(file).get("body") ?? []) {
    if (u.kind === "pages") continue;
    const isOpen = u.kind === "text" && n.name[u.line.el] === "w:p" && goesOn(u.line.el);
    if (before !== "" && u.kind === "text" && !isOpen) out.push(before + u.words);
    before = isOpen ? before + u.words : "";
  }
  let last = -1;
  n.name.forEach((name, el) => {
    if (name !== "w:p") return;
    if (before !== "" && n.t.parent[el] !== n.t.parent[last]) before = "";
    const joined = before !== "";
    before += words(el);
    last = el;
    if (goesOn(el)) return;
    if (joined) out.push(before);
    before = "";
  });
  return out;
}

/**
 * The words that `theirs` put into the text and that stand in the file with neither of the neighbours they have there:
 * they went into another line, which the count does not see. Nothing here knows which line is which, so it cannot be
 * wrong together with that.
 */
export function strayWords(joined: Joined): string[] {
  const words = strayed(joined, readIn);
  return words.length === 0 || strayed(joined, readInside).length === 0 || strayed(joined, readApart(joined)).length === 0 ? [] : words;
}
/** Two lines made one, with no space between them, make a word of two that nobody typed: read as the two, whoever made it. */
function readApart({ base, theirs, now }: Joined): (words: string) => string[] {
  const parts = new Map<string, readonly string[]>();
  for (const l of [base, theirs, now]) {
    const lines = (unitsOf(l).get("body") ?? []).filter((u) => u.kind === "text").map((u) => readIn(u.words));
    lines.forEach((line, k) => {
      const [last, first] = [line.at(-1), lines[k + 1]?.[0]];
      if (last !== undefined && first !== undefined) parts.set(last + first, [last, first]);
    });
  }
  return (words) => readIn(words).flatMap((w) => parts.get(w) ?? [w]);
}
function strayed({ base, theirs, now, file, told, tracked, whole, met }: Joined, readIn: (words: string) => string[]): string[] {
  if (!whole) return [];
  const [B, T, N, F] = [base, theirs, now, file].map((l) => linesIn(l, ["body"])) as [Map<string, Read[]>, Map<string, Read[]>, Map<string, Read[]>, Map<string, Read[]>];
  const [gone, came] = [beyond(B, T).filter((u) => told(u.line)), beyond(T, B).filter((u) => told(u.line))];
  if (came.length === 0) return [];
  const more: Count = new Map();
  for (const [some, by] of [[gone, -1], [came, 1]] as const) for (const u of some) for (const w of readIn(u.words)) more.set(w, (more.get(w) ?? 0) + by);
  const near = new Set<string>();
  const beside = (words: string): (readonly [string, string, string])[] =>
    words.split(/[\u0001\u0002\n]/u).flatMap((cell) => {
      const row = ["", ...readIn(cell), ""];
      return row.slice(1, -1).map((w, k) => [`${row[k] ?? ""}\u0000${w}`, w, `${w}\u0000${row[k + 2] ?? ""}`] as const);
    });
  const one = tracked ? linesOnceAccepted(file) : [];
  for (const words of [...[...beyond(F, N), ...beyond(N, B)].map((u) => u.words), ...one]) for (const [left, , right] of beside(words)) near.add(left).add(right);
  const clash = clashWords([base, theirs, now], met, readIn);
  // Words that a control stood between read as one where it is gone: a line whose every letter is there is there.
  const letters = (words: string): string => words.replace(SIGN, "").replace(/\s/gu, "");
  const there = new Set([...beyond(F, N).map((u) => u.words), ...one].map(letters));
  // Of the words that came, so many are new as there are more of them than went: at least so many have to stand.
  const stands: Count = new Map();
  for (const u of came) {
    const whole = there.has(letters(u.words));
    for (const [left, w, right] of beside(u.words)) if (whole || near.has(left) || near.has(right)) stands.set(w, (stands.get(w) ?? 0) + 1);
  }
  return [...more].flatMap(([w, n]) => (n > (stands.get(w) ?? 0) && !clash.has(w) ? [w] : []));
}

/** The fields of a file by their ids, each with its line; those of one name that the file gives to several are told apart by their number. */
function fieldsIn({ lines }: Layout): Map<string, { readonly field: Laid["fields"][number]; readonly line: Laid }> {
  return new Map(lines.flatMap((line) => line.fields.map((field) => [field.id, { field, line }] as const)));
}
/** `id` without the number of a field among those of one name. */
const nameOf = (id: string): string => id.replace(/~\d+$/u, "");
/**
 * A field that does not hold what it must: what `theirs` gave it, or what it holds in `now` where `theirs` left it. One
 * that not all four files have, or that shares its name with more in one of them than in another, is passed over.
 */
export function lostValue(base: Layout, theirs: Layout, now: Layout, file: Layout, { whole, met }: { readonly whole: boolean; readonly met: ReadonlySet<Laid> }): Laid["fields"][number] | null {
  const all = [base, theirs, now, file].map(fieldsIn);
  const [b, t, n, f] = all as [(typeof all)[number], (typeof all)[number], (typeof all)[number], (typeof all)[number]];
  if (f.size === 0) return null;
  const counts = all.map((some) => {
    const out: Count = new Map();
    for (const id of some.keys()) out.set(nameOf(id), (out.get(nameOf(id)) ?? 0) + 1);
    return out;
  });
  // A clash over a table is one over each of its rows.
  const isMet = (l: Laid): boolean => met.has(l) || [...met].some((m) => m.kind === "table" && m.scope === l.scope && m.path.every((step, k) => step === l.path[k]));
  for (const [id, { field }] of f) {
    const [x, y, z] = [b.get(id), t.get(id), n.get(id)];
    if (x === undefined || y === undefined || z === undefined || new Set(counts.map((c) => c.get(nameOf(id)))).size > 1) continue;
    const [was, theirsIs, own, is] = [x, y, z, { field }].map((o) => o.field.value);
    if (is === own && (!whole || theirsIs === was)) continue;
    if (is === theirsIs && theirsIs !== was) continue;
    // Words that both sides wrote in, apart from each other, are the words of both: they are counted with the others.
    if (field.kind === "words" && whole && theirsIs !== was && own !== was) continue;
    if (![x, y, z].some((o) => isMet(o.line))) return field;
  }
  return null;
}
