// Edits as the folder's files with them made: a line's new words behind its anchor, new lines after it and what is
// under it, a line gone with what is under it, and a tracked change's word turned to the decision. The edit each line
// of the files comes from is kept, since a save answers by line.
import type { FolderFile, LineAt } from "@agentic-office/contracts/folder";
import { UNDER } from "./file-lines.ts";
import { within, type Laid, type Layout } from "./layout.ts";
import type { FindEdit, Part, Refusal } from "./types.ts";
import { overlap, replacedBy, textWith, type Replaced } from "./words.ts";

/** A tracked change of the file by the line it is under and its place among that line's. */
interface Under {
  readonly line: Laid;
  readonly nth: number;
}
/** One an edit decides. */
export interface Decided extends Under {
  readonly edit: number;
  readonly choice: "accept" | "reject";
}

export interface Written {
  readonly files: ReadonlyMap<string, string>;
  readonly refused: readonly Refusal[];
  readonly decided: readonly Decided[];
  /** The edit that gives a line of the file its words, or takes it out. */
  readonly named: ReadonlyMap<Laid, number>;
  /** The lines the edits take out, with what they show; `moved`: those of them that one puts in elsewhere as they were. */
  readonly removed: ReadonlySet<Laid>;
  readonly moved: ReadonlySet<Laid>;
  /** Where several edits by words change one line: all of them, by the first. */
  readonly together: ReadonlyMap<number, readonly number[]>;
  /** The edit a line of `files` comes from. */
  editAt(at: LineAt): number | undefined;
  /** The edit whose new line holds this text. */
  editNew(text: string): number | undefined;
  /** The edits of the lines that this one is of, its own among them, as they were given. */
  beside(edit: number): readonly number[];
}

type Asked =
  | { readonly k: "words" | "after"; readonly name: string; readonly text: string }
  | ({ readonly k: "find" } & FindEdit)
  | { readonly k: "remove"; readonly name: string }
  | { readonly k: "accept" | "reject"; readonly name: string };
interface New {
  readonly edit: number;
  readonly text: string;
}
/** What the edits ask of one line: its words, or null to go; the new lines right after it and after all it shows. */
interface OnLine {
  own?: { readonly edit: number; readonly words: string | null };
  readonly next: New[];
  readonly last: New[];
}

/** What a header's or footer's line begins with: the section it is of, and what sets it apart from the others there. */
const PLACE = /^\[sections? \d+(?:, \d+)* · (?:[^\]\\]|\\.)*\] /u;
/** What a note's line begins with: its look, and the mark that says which it is. */
const NOTE = /^(?:\[[^\]^][^\]]*\] )?\[\^e?\d+\]:?[ ⇥]?/u;
const PENDING = /^(\s*↳ (?:your )?)pending /u;
/** What the folder would read as a line of the file, or as one under a line. */
const NO_WORDS = /^\s*(?:\{[0-9a-z]{6}\}|↳)/u;
const isRow = (text: string): boolean => /^\s*(?:\[[^\]]*\] )?\|/u.test(text);

/** An edit as a caller gives it, which may be from anywhere; null for what is none. */
function askedBy(edit: unknown): Asked | null {
  if (typeof edit !== "object" || edit === null) return null;
  const e = edit as Readonly<Record<string, unknown>>;
  const given = Object.keys(e).filter((key) => e[key] !== undefined);
  const holds = (...keys: string[]): boolean => given.length === keys.length && keys.every((key) => typeof e[key] === "string");
  if (holds("line", "text")) return { k: "words", name: String(e["line"]), text: String(e["text"]) };
  if (holds("after", "text")) return { k: "after", name: String(e["after"]), text: String(e["text"]) };
  if (holds("find", "text") || holds("find", "text", "part"))
    return { k: "find", find: String(e["find"]), text: String(e["text"]), ...(e["part"] === undefined ? {} : { part: e["part"] as Part }) };
  for (const k of ["remove", "accept", "reject"] as const) if (holds(k)) return { k, name: String(e[k]) };
  return null;
}

/** `files`: the folder as laid out. An edit that cannot be read is refused and leaves the others as they are. */
export function written(files: readonly FolderFile[], layout: Layout, edits: readonly (readonly [number, unknown])[]): Written {
  const { lines } = layout;
  const refused: Refusal[] = [];
  const byName = new Map(lines.map((l) => [l.line as string, l] as const));
  const changes = lines.flatMap((line) => line.pending.map((p, nth) => [p.id, { line, nth }] as const));
  /** The changes an id names: one, or those that together are an earlier call's change; none where it has others too. */
  const changesOf = (id: string): Under[] => {
    const left = new Set(id.split("+"));
    const all = changes.filter(([one]) => one.split("+").every((x) => left.has(x)));
    for (const [one] of all) for (const x of one.split("+")) left.delete(x);
    return left.size === 0 ? all.map(([, at]) => at) : [];
  };
  const on = new Map<Laid, OnLine>();
  const at = (l: Laid): OnLine => {
    const had = on.get(l) ?? { next: [], last: [] };
    on.set(l, had);
    return had;
  };
  const decided: Decided[] = [];
  const goneBy = new Map<Laid, number>();
  const removed = new Set<Laid>();
  const byWords = new Map<Laid, Replaced[]>();
  edits.forEach(([edit, given]) => {
    const refuse = (code: string, said: string): void => void refused.push({ edit, code, said });
    const e = askedBy(given);
    if (e === null)
      return refuse("edit_unread", "An edit is one of { line, text }, { after, text }, { find, text }, { remove }, { accept }, { reject }, { comment, text, on, nth }, { answer, text }, { settle }, { reopen }, { reword, text } and { field, value }.");
    if (e.k === "find") {
      const r = replacedBy(layout, edit, e);
      if ("code" in r) return void refused.push({ edit, ...r });
      const { line } = r.hit.passage;
      const had = byWords.get(line) ?? [];
      if (had.some((x) => overlap(x, r))) return refuse("words_named_twice", `Another edit changes the words "${e.find}" already.`);
      return void byWords.set(line, [...had, r]);
    }
    if (e.k === "accept" || e.k === "reject") {
      const some = changesOf(e.name);
      if (some.length === 0) return refuse("change_unknown", `The file has no pending change ${e.name}.`);
      const had = (c: Under): Decided | undefined => decided.find((d) => d.line === c.line && d.nth === c.nth);
      // A moved line is told of twice, where it was and where it is, by one id: both may be decided, one way.
      if (some.some((c) => had(c) !== undefined && had(c)?.choice !== e.k))
        return refuse("change_named_twice", `Another edit decides the change ${e.name} already.`);
      return void decided.push(...some.filter((c) => had(c) === undefined).map((c) => ({ edit, choice: e.k, ...c })));
    }
    const l = byName.get(e.name);
    if (l === undefined) return refuse("line_unknown", `The file has no line ${e.name}.`);
    if (e.k === "remove") {
      const had = at(l).own;
      // A line that went with its note may be taken out by its own name too.
      if (had !== undefined && (had.words !== null || removed.has(l))) return void refused.push(namedTwice(edit, l));
      removed.add(l);
      for (const x of had === undefined ? noteOf(lines, l) : []) {
        const own = at(x).own;
        if (own?.words === null) continue;
        if (own !== undefined) refused.push(goneToo(own.edit, x));
        at(x).own = { edit, words: null };
        goneBy.set(x, edit);
      }
      return;
    }
    if (e.k !== "words" && e.k !== "after") return;
    const [first = "", ...more] = e.text.replace(/\r\n?/gu, "\n").split("\n");
    const texts = [first, ...more].filter((t, k) => t.trim() !== "" || (k === 0 && e.k === "words"));
    if (texts.length === 0) return refuse("text_empty", "There are no words to write.");
    if (texts.some((t) => NO_WORDS.test(t)))
      return refuse("text_unread", "A text holds words alone: no {name} of a line, and no ↳ line.");
    if (e.k === "after" && l.kind === "row" && !isRow(texts[0] ?? "") && !endsTable(lines, l))
      return refuse("between_rows", betweenRows(l));
    if (inNotes(l) && texts.slice(e.k === "words" ? 1 : 0).some((t) => !OPENS_NOTE.test(t))) return refuse("no_line_here", NO_MORE);
    if (e.k === "words") {
      if (at(l).own !== undefined) return void refused.push(namedTwice(edit, l));
      const words = texts.shift() ?? "";
      at(l).own = { edit, words: placed(l, words) };
    }
    // After a table's own line a row is the table's first, and anything else stands after the whole table.
    const into = l.kind === "table" && isRow(texts[0] ?? "") ? at(l).next : at(l).last;
    into.push(...texts.map((text) => ({ edit, text })));
  });
  const together = new Map<number, readonly number[]>();
  for (const [l, all] of byWords) {
    // One whose words are the line's already changes nothing, and a note says so.
    const some = all.filter((r) => r.regions.length > 0);
    const [first] = some;
    if (first === undefined) continue;
    if (at(l).own !== undefined) refused.push(...some.map(({ edit }) => namedTwice(edit, l)));
    else at(l).own = { edit: first.edit, words: textWith(l, some) };
    if (some.length > 1) together.set(first.edit, some.map((r) => r.edit));
  }
  return laidOut(files, layout, on, decided, goneBy, together, refused);
}

const inNotes = (l: Laid): boolean => l.part === "footnotes" || l.part === "endnotes";
/** The first line of a note says the note with a colon, "[^2]: Its words.", and the others without, "[^2] More of them.". */
const OPENS_NOTE = /^(?:\[[^\]^][^\]]*\] )?\[\^[^\]]+\]:/u;
const NO_MORE = "A paragraph cannot be added to a note that is there: put its words into a line of the note, or take the note out and put a new one there in the same call, with { footnote: line, text }, where each line of `text` is a paragraph.";

/** The lines that go with `l`: of the first line of a note, the whole note. */
function noteOf(lines: readonly Laid[], l: Laid): readonly Laid[] {
  if (!inNotes(l) || !OPENS_NOTE.test(l.text)) return [l];
  const later = lines.slice(lines.indexOf(l) + 1);
  const end = later.findIndex((x) => x.scope !== l.scope || OPENS_NOTE.test(x.text));
  return [l, ...later.slice(0, end < 0 ? later.length : end)];
}

/** The words of a line with the place its tag says, which no text of it changes: a [ ] typed before them says its look alone. */
function placed(l: Laid, words: string): string {
  if (inNotes(l)) return NOTE.test(words) ? words : `${NOTE.exec(l.text)?.[0] ?? ""}${words}`;
  const [tag] = PLACE.exec(l.text) ?? [];
  if (tag === undefined || PLACE.test(words)) return words;
  const look = /^\[(?=[^\]^]*\](?: |$))/u;
  return look.test(words) ? words.replace(look, `${tag.replace(/\] $/u, "").split(" · ").slice(0, 2).join(" · ")} · `) : `${tag}${words}`;
}

export const betweenRows = (l: Laid): string =>
  `The line ${l.line} is a row with others after it, where only a row can stand: name the table's last row, or the table's own line.`;

/** Whether a row is its table's last. */
export const endsTable = (lines: readonly Laid[], row: Laid): boolean =>
  !lines.some(
    (l) =>
      l.kind === "row" &&
      l.scope === row.scope &&
      l.path.length === row.path.length &&
      l.path.slice(0, -1).join() === row.path.slice(0, -1).join() &&
      (l.path.at(-1) ?? 0) > (row.path.at(-1) ?? 0),
  );

const SPLIT = new WeakMap<FolderFile, readonly string[]>();
/** A file's lines. */
function split(f: FolderFile | undefined): readonly string[] {
  if (f === undefined) return [];
  const lines = SPLIT.get(f) ?? f.text.split("\n");
  SPLIT.set(f, lines);
  return lines;
}

function laidOut(
  files: readonly FolderFile[],
  { lines, end }: Layout,
  on: ReadonlyMap<Laid, OnLine>,
  decided: readonly Decided[],
  goneBy: ReadonlyMap<Laid, number>,
  together: ReadonlyMap<number, readonly number[]>,
  refused: Refusal[],
): Written {
  const named = new Map([...on].flatMap(([l, { own }]) => (own === undefined ? [] : [[l, own.edit] as const])));
  // A line goes with what it shows, as a table with its rows; what another edit asks there is refused.
  for (const [l, edit] of goneBy)
    for (const x of lines) {
      if (!within(x, l)) continue;
      const own = named.get(x);
      // One that another edit takes out by its own name goes all the same.
      if (own !== undefined && own !== edit && goneBy.has(x)) continue;
      if (own !== undefined && own !== edit) refused.push(goneToo(own, x));
      named.set(x, edit);
    }
  const gone = new Set([...named.keys()].filter((l) => on.get(l)?.own?.words === null || !on.get(l)?.own));
  const kept = decided.filter((d) => {
    if (gone.has(d.line)) refused.push(goneToo(d.edit, d.line));
    return !gone.has(d.line);
  });
  // A line taken out and put in elsewhere as it was goes there itself, by its name, with all that its words do not show.
  const left = [...gone].filter((l) => !PLACE.test(l.text));
  const moved = new Set<Laid>();
  const itself = (n: New): New[] => {
    const at = left.findIndex((l) => l.text === n.text);
    const [l] = at < 0 ? [] : left.splice(at, 1);
    if (l === undefined) return [n];
    moved.add(l);
    const on = l.kind === "opaque" ? lines.find((x) => x.scope === l.scope && x.path.join() === l.path.slice(0, -1).join()) : undefined;
    if (on !== undefined && !gone.has(on)) refused.push({ edit: n.edit, code: "moves_with", said: movesWith(l, on) });
    // Its comments and tracked changes stand under it, and go with it.
    const along = split(files.find((f) => f.path === l.file)).slice(l.at + 1, l.end).filter((t) => UNDER.test(t));
    return [{ ...n, text: `{${l.line}} ${n.text}` }, ...along.map((text) => ({ ...n, text }))];
  };
  const texts = new Map<string, string>();
  const from = new Map<string, (number | undefined)[]>();
  const byFile = Map.groupBy(lines, (l) => l.file);
  const asked = new Set([...on.keys(), ...gone, ...kept.map((d) => d.line)]);
  // What is pending in the last section's page stands under no line of its own.
  const ofPage = end !== null && asked.has(end.line);
  for (const f of files) {
    const base = split(f);
    const mine = byFile.get(f.path) ?? [];
    if (!ofPage && !mine.some((l) => asked.has(l))) {
      texts.set(f.path, f.text);
      from.set(f.path, base.map(() => undefined));
      continue;
    }
    const out: { readonly text: string; readonly edit?: number }[] = [];
    const starts = new Map(mine.map((l) => [l.fileLine, l] as const));
    const last = new Map<Laid, New[]>();
    for (const l of mine) {
      const news = on.get(l)?.last ?? [];
      if (news.length === 0) continue;
      const end = mine.findLast((x) => within(x, l)) ?? l;
      last.set(end, [...news, ...(last.get(end) ?? [])]);
    }
    /** A tracked change's line under `l`, its `nth`, turned where an edit decides it. */
    const turned = (text: string, l: Laid | undefined, nth: number): { readonly text: string; readonly edit?: number } | null => {
      const d = PENDING.test(text) ? kept.find((x) => x.line === l && x.nth === nth) : undefined;
      return d === undefined ? null : { text: text.replace(PENDING, `$1${d.choice} `), edit: d.edit };
    };
    let paged = (end?.from ?? 0) - 1;
    for (let k = 0; k < base.length; k++) {
      const l = starts.get(k);
      if (l === undefined) {
        const text = base[k] ?? "";
        if (PENDING.test(text)) paged++;
        out.push(turned(text, end?.line, paged) ?? { text });
        continue;
      }
      const own = on.get(l)?.own;
      const under = base.slice(k, l.end);
      if (!gone.has(l)) {
        const words = own?.words ?? null;
        const shown = words === null ? under : [`{${l.line}} ${words}`, ...under.filter((t) => UNDER.test(t))];
        let nth = -1;
        for (const text of shown) {
          if (PENDING.test(text)) nth++;
          const decision = turned(text, l, nth);
          if (decision !== null) out.push(decision);
          else out.push({ text, ...(own === undefined || UNDER.test(text) ? {} : { edit: own.edit }) });
        }
      }
      out.push(...[...(on.get(l)?.next ?? []), ...(last.get(l) ?? [])].flatMap(itself));
      k = l.end - 1;
    }
    texts.set(f.path, out.map((l) => l.text).join("\n"));
    from.set(f.path, out.map((l) => l.edit));
  }
  const groups = new Map<Laid, Set<number>>();
  const share = (l: Laid, edit: number): void => void groups.set(l, (groups.get(l) ?? new Set()).add(edit));
  for (const [l, edit] of named) for (const one of together.get(edit) ?? [edit]) share(l, one);
  for (const [l, { next, last }] of on) for (const { edit } of [...next, ...last]) share(l, edit);
  for (const { line, edit } of decided) share(line, edit);
  const fresh = new Map([...on.values()].flatMap(({ next, last }) => [...next, ...last].map((n) => [n.text, n.edit] as const)));
  return {
    files: texts,
    refused,
    decided: kept,
    named,
    removed: gone,
    moved,
    together,
    editAt: ({ file, line }) => from.get(file)?.[line - 1],
    editNew: (text) => fresh.get(text),
    beside: (edit) => {
      const all = new Set([edit, ...[...groups.values()].filter((g) => g.has(edit)).flatMap((g) => [...g])]);
      return [...all].sort((a, b) => a - b);
    },
  };
}

const movesWith = (l: Laid, on: Laid): string =>
  `The object of the line ${l.line} floats beside the words of the line ${on.line} and goes where they go: take out both lines and put both in, those words first.`;

const namedTwice = (edit: number, l: Laid): Refusal => ({
  edit,
  code: "line_named_twice",
  said: `Another edit changes the line ${l.line} already.`,
});
export const goneToo = (edit: number, l: Laid): Refusal => ({
  edit,
  code: "line_removed",
  said: `Another edit takes the line ${l.line} out.`,
});
