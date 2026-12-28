// Edits as the folder's files with them made: a line's new words behind its anchor, new lines after it and what is
// under it, a line gone with what is under it, and a tracked change's word turned to the decision. The edit each line
// of the files comes from is kept, since a save answers by line.
import type { FolderFile, LineAt } from "@agentic-office/contracts/folder";
import type { Writing } from "./session.ts";
import { UNDER, within, type Laid, type Layout } from "./layout.ts";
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
  /** The lines the edits put elsewhere, each with its edit. */
  readonly moved: ReadonlyMap<Laid, number>;
  /** The lines the edits take out. */
  readonly removed: ReadonlySet<Laid>;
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
  | { readonly k: "move"; readonly name: string; readonly after: string | null }
  | { readonly k: "accept" | "reject"; readonly name: string };
interface New {
  readonly edit: number;
  readonly text: string;
}
/** A line of the folder's new text, and the edit it comes from. */
interface Out {
  readonly text: string;
  readonly edit?: number;
}
/** A line that goes to another place with all it shows. */
interface Moved {
  readonly edit: number;
  readonly line: Laid;
}
/** What the edits ask of one line: its words, or null to go; the new lines right after it and after all it shows. */
interface OnLine {
  own?: { readonly edit: number; readonly words: string | null };
  readonly next: (New | Moved)[];
  readonly last: (New | Moved)[];
}

/** What a header's or footer's line begins with: the section it is of, and what sets it apart from the others there. */
const PLACE = /^\[section \d+ · (?:[^\]\\]|\\.)*\] /u;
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
  const { move, after } = e;
  if (typeof move === "string" && (typeof after === "string" || after === null) && Object.keys(e).length === 2) return { k: "move", name: move, after };
  return null;
}

/**
 * `files`: the folder as laid out; `by`: who makes the call, and whether tracked. An edit that cannot be read is refused
 * and leaves the others as they are.
 */
export function written(files: readonly FolderFile[], layout: Layout, edits: readonly (readonly [number, unknown])[], by: Pick<Writing, "author" | "tracked">): Written {
  const { lines } = layout;
  const refused: Refusal[] = [];
  const byName = new Map(lines.map((l) => [l.line as string, l] as const));
  const changes = new Map(lines.flatMap((line) => line.pending.map((p, nth) => [p.id, { line, nth }] as const)));
  /** The changes an id names: one, or those that together are an earlier call's change; none where it has others too. */
  const changesOf = (id: string): Under[] => {
    const left = new Set(id.split("+"));
    const all = [...changes].filter(([one]) => one.split("+").every((x) => left.has(x)));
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
  const moved = new Map<Laid, number>();
  const goneBy = new Map<Laid, number>();
  const tops: Moved[] = [];
  const byWords = new Map<Laid, Replaced[]>();
  edits.forEach(([edit, given]) => {
    const refuse = (code: string, said: string): void => void refused.push({ edit, code, said });
    const e = askedBy(given);
    if (e === null)
      return refuse("edit_unread", "An edit is one of { line, text }, { after, text }, { find, text }, { remove }, { move, after }, { accept }, { reject }, { comment, text, on, nth }, { answer, text }, { settle }, { reopen }, { reword, text }, { uncomment }, { field, value }, { columnAfter, column, values } and { removeColumn, column }.");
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
      if (at(l).own !== undefined) return void refused.push(namedTwice(edit, l));
      at(l).own = { edit, words: null };
      return void goneBy.set(l, edit);
    }
    if (e.k === "move") {
      const to = e.after === null ? lines.find((x) => x.scope === l.scope) : byName.get(e.after);
      const why = to === undefined ? { code: "line_unknown", said: `The file has no line ${e.after}.` } : moveProblem(lines, l, to, e.after === null);
      if (why !== null || to === undefined) return void (why !== null && refused.push({ edit, ...why }));
      const undecided = l.pending.find((p) => p.kind === "move" && !(by.tracked && p.author === by.author) && !decides(edits, p.id));
      if (undecided !== undefined)
        return refuse("move_pending", `The line ${e.name} is moved already by a change that nobody has decided, ${undecided.id}: \`accept\` or \`reject\` that in a call before this one.`);
      if (moved.has(l)) return refuse("line_named_twice", `Another edit moves the line ${e.name} already.`);
      moved.set(l, edit);
      if (e.after === null) tops.push({ edit, line: l });
      // After a table's own line a row is the table's first.
      else (l.kind === "row" && to.kind === "table" ? at(to).next : at(to).last).push({ edit, line: l });
      return;
    }
    if (e.k !== "words" && e.k !== "after") return;
    const [first = "", ...more] = e.text.replace(/\r\n?/gu, "\n").split("\n");
    const texts = [first, ...more].filter((t, k) => t.trim() !== "" || (k === 0 && e.k === "words"));
    if (texts.length === 0) return refuse("text_empty", "There are no words to write.");
    if (texts.some((t) => NO_WORDS.test(t)))
      return refuse("text_unread", "A text holds words alone: no {name} of a line, and no ↳ line.");
    if (e.k === "after" && l.kind === "row" && !isRow(texts[0] ?? "") && !endsTable(lines, l))
      return refuse("between_rows", `The line ${e.name} is a row with others after it, where only a row can stand: name the table's last row, or the table's own line.`);
    if (e.k === "words") {
      if (at(l).own !== undefined) return void refused.push(namedTwice(edit, l));
      const words = texts.shift() ?? "";
      // Without words, a paragraph that holds a section's break is the break's line alone.
      if (words.trim() === "" && lines.some((x) => x.kind === "section_mark" && within(x, l))) {
        at(l).own = { edit, words: null };
        return void goneBy.set(l, edit);
      }
      // Its tag says where the line stands, which no text of it changes.
      at(l).own = { edit, words: words.startsWith("[") ? words : `${PLACE.exec(l.text)?.[0] ?? ""}${words}` };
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
  return laidOut(files, lines, on, decided, goneBy, moved, tops, together, refused);
}

/** Whether an edit of the call accepts or rejects a change. */
const decides = (edits: readonly (readonly [number, unknown])[], id: string): boolean => {
  const own = new Set(id.split("+"));
  return edits.some(([, e]) => {
    const asked = askedBy(e);
    return (asked?.k === "accept" || asked?.k === "reject") && asked.name.split("+").some((x) => own.has(x));
  });
};

/** Whether a row is its table's last. */
const endsTable = (lines: readonly Laid[], row: Laid): boolean =>
  !lines.some(
    (l) =>
      l.kind === "row" &&
      l.scope === row.scope &&
      l.path.length === row.path.length &&
      l.path.slice(0, -1).join() === row.path.slice(0, -1).join() &&
      (l.path.at(-1) ?? 0) > (row.path.at(-1) ?? 0),
  );

/** The moves that take a row with a cell joined to the one above it from under that row. `now`: the lines in their new order. */
function joinsParted(lines: readonly Laid[], now: readonly Laid[], moved: ReadonlyMap<Laid, number>): Refusal[] {
  const under = new Map(now.map((l, k) => [l, now[k - 1]] as const));
  return lines.flatMap((l, k) => {
    const [above, next] = [lines[k - 1], under.get(l)];
    if (l.kind !== "row" || above === undefined || next === above || !under.has(l) || !l.text.includes("⟨merged above⟩")) return [];
    const edit = moved.get(l) ?? moved.get(above) ?? (next === undefined ? undefined : moved.get(next));
    const said = `The line ${l.line} has a cell joined with the one above it, so it stays right after ${above.line}: move all rows of the joined cell, each after the one before it.`;
    return edit === undefined ? [] : [{ edit, code: "move_unread", said }];
  });
}

/** Whether `x` is a line of an object that floats beside the paragraph of the line `l`. */
const floatsBy = (x: Laid, l: Laid): boolean => x.kind === "opaque" && l.kind !== "opaque" && x.scope === l.scope && x.el === l.el && l.el >= 0;
const floats = (lines: readonly Laid[], x: Laid): boolean => x.kind === "opaque" && lines.some((l) => floatsBy(x, l));
/**
 * Whether a line goes where another does: a table's row with the table, and an object with the paragraph it floats
 * beside. The break of a section stays where that ends, though the paragraph before it holds it.
 */
const shownBy = (x: Laid, l: Laid): boolean => (within(x, l) && x.kind !== "section_mark") || floatsBy(x, l);

/** Whether a line is of a table that stands in a cell of another. */
const isNested = (l: Laid): boolean => (l.kind === "table" && l.path.length > 1) || (l.kind === "row" && l.path.length > 2);
/** The place of a row's table, or of a table. */
const tableAt = (l: Laid): string | null => (l.kind === "row" ? l.path.slice(0, -1).join(".") : l.kind === "table" ? l.path.join(".") : null);

/** Why a line cannot go to a place, or null. */
function moveProblem(lines: readonly Laid[], l: Laid, to: Laid, isFirst: boolean): Pick<Refusal, "code" | "said"> | null {
  const no = (said: string): Pick<Refusal, "code" | "said"> => ({ code: "move_unread", said });
  if (l === to) return isFirst ? no(`The line ${l.line} is the first already.`) : no("A line does not go after itself.");
  if (floats(lines, l)) return no(`What the line ${l.line} shows floats beside a paragraph and goes with it: move that paragraph's line, the one before it.`);
  if (isNested(l) && !(l.kind === "row" && tableAt(l) === tableAt(to))) return no(`The line ${l.line} stands in a cell of a table, and goes only with the row of that cell${l.kind === "row" ? ", or among the rows of its own table" : ""}.`);
  if (shownBy(to, l)) return no(`The line ${to.line} is a part of ${l.line}, which goes as a whole: name a line outside it.`);
  if (l.scope !== to.scope) return no(`The line ${l.line} stands in another part of the document than ${to.line}: write it there as a new line, and take this one out.`);
  if (isNested(to) && !isNested(l)) return no(`The line ${to.line} stands in a cell of a table: name a line outside it, or write the cell's row with these words.`);
  if (l.kind === "section_mark") return no("The break of a section holds the paper of the pages before it, and stays where they end.");
  if (l.kind === "row" && to.kind !== "row" && to.kind !== "table") return no(`The line ${l.line} is a row, which goes after a row or, as the first, after the table's own line.`);
  if (l.kind !== "row" && to.kind === "row" && !endsTable(lines, to)) return no(`The line ${to.line} is a row with others after it, where only a row can stand: name the table's last row, or the table's own line.`);
  return null;
}

function laidOut(
  files: readonly FolderFile[],
  lines: readonly Laid[],
  on: ReadonlyMap<Laid, OnLine>,
  decided: readonly Decided[],
  goneBy: ReadonlyMap<Laid, number>,
  moved: ReadonlyMap<Laid, number>,
  tops: readonly Moved[],
  together: ReadonlyMap<number, readonly number[]>,
  refused: Refusal[],
): Written {
  const named = new Map([...on].flatMap(([l, { own }]) => (own === undefined ? [] : [[l, own.edit] as const])));
  // A line goes with what it shows, as a table with its rows; what another edit asks there is refused.
  for (const [l, edit] of goneBy)
    for (const x of lines) {
      if (!within(x, l) || x.kind === "section_mark") continue;
      const own = named.get(x);
      if (own !== undefined && own !== edit) refused.push(goneToo(own, x));
      named.set(x, edit);
    }
  const gone = new Set([...named.keys()].filter((l) => on.get(l)?.own?.words === null || !on.get(l)?.own));
  const kept = decided.filter((d) => {
    if (gone.has(d.line)) refused.push(goneToo(d.edit, d.line));
    return !gone.has(d.line);
  });
  const texts = new Map<string, string>();
  const from = new Map<string, (number | undefined)[]>();
  const placed = new Set<Laid>();
  // A long body is in several files, and a line can go from one to another.
  const sheets = new Map(
    files.map((f) => {
      const mine = lines.filter((l) => l.file === f.path);
      return [f.path, { base: f.text.split("\n"), mine, starts: new Map(mine.map((l, k) => [l.fileLine, k] as const)) }] as const;
    }),
  );
  const firsts = new Map(lines.toReversed().map((l) => [l.scope, l] as const));
  /** Where a line ends with all it shows, as a table with its rows. */
  const endOf = (l: Laid): number => {
    const { mine = [], starts } = sheets.get(l.file) ?? {};
    let last = starts?.get(l.fileLine) ?? 0;
    while (last + 1 < mine.length && shownBy(mine[last + 1] ?? l, l)) last++;
    return mine[last]?.end ?? l.end;
  };
  const put = (some: readonly (New | Moved)[]): Out[] => some.flatMap((x): Out[] => ("text" in x ? [x] : whole(x.line, x.edit)));
  /** A line and all it shows, with what comes after either; `edit` is the one that moved it here. */
  const whole = (l: Laid, edit?: number): Out[] => {
    placed.add(l);
    const { own, next = [], last = [] } = on.get(l) ?? {};
    return [...(gone.has(l) ? [] : shown(l, own, edit)), ...put(next), ...all(l.file, l.end, endOf(l), edit), ...put(last)];
  };
  const shown = (l: Laid, own: OnLine["own"], edit?: number): Out[] => {
    const words = own?.words ?? null;
    const under = sheets.get(l.file)?.base.slice(l.fileLine, l.end) ?? [];
    let nth = -1;
    return (words === null ? under : [`{${l.line}} ${words}`, ...under.filter((t) => UNDER.test(t))]).map((text) => {
      if (PENDING.test(text)) nth++;
      const d = PENDING.test(text) ? kept.find((x) => x.line === l && x.nth === nth) : undefined;
      if (d !== undefined) return { text: text.replace(PENDING, `$1${d.choice} `), edit: d.edit };
      const by = edit ?? (UNDER.test(text) ? undefined : own?.edit);
      return by === undefined ? { text } : { text, edit: by };
    });
  };
  /** The lines from one place in a file to another, without those that an edit puts elsewhere. */
  const all = (file: string, start: number, end: number, edit?: number): Out[] => {
    const { base = [], mine = [], starts } = sheets.get(file) ?? {};
    const out: Out[] = [];
    for (let k = start; k < end; k++) {
      const l = mine[starts?.get(k) ?? -1];
      if (l === undefined) {
        out.push({ text: base[k] ?? "" });
        continue;
      }
      if (firsts.get(l.scope) === l) for (const x of put(tops.filter((m) => m.line.scope === l.scope))) out.push(x);
      if (!moved.has(l)) for (const x of whole(l, edit)) out.push(x);
      k = endOf(l) - 1;
    }
    return out;
  };
  for (const [path, { base }] of sheets) {
    const out = all(path, 0, base.length);
    texts.set(path, out.map((l) => l.text).join("\n"));
    from.set(path, out.map((l) => l.edit));
  }
  for (const [l, edit] of moved)
    if (gone.has(l)) refused.push(goneToo(edit, l));
    else if (!placed.has(l)) refused.push({ edit, code: "move_unread", said: `The line ${l.line} would go after itself: another edit of this call puts the line it goes after behind it.` });
  for (const [l, edit] of moved) {
    const of = [...moved.keys()].find((x) => within(l, x));
    if (of !== undefined) refused.push({ edit, code: "move_unread", said: `The line ${l.line} is a part of ${of.line}, which another edit moves as a whole: move the one in a call after the other.` });
  }
  if (moved.size > 0) refused.push(...joinsParted(lines, [...placed], moved));
  const groups = new Map<Laid, Set<number>>();
  const share = (l: Laid, edit: number): void => void groups.set(l, (groups.get(l) ?? new Set()).add(edit));
  for (const [l, edit] of named) for (const one of together.get(edit) ?? [edit]) share(l, one);
  for (const [l, { next, last }] of on) for (const { edit } of [...next, ...last]) share(l, edit);
  for (const [l, edit] of moved) share(l, edit);
  for (const { line, edit } of decided) share(line, edit);
  const fresh = new Map([...on.values()].flatMap(({ next, last }) => [...next, ...last].flatMap((n) => ("text" in n ? [[n.text, n.edit] as const] : []))));
  return {
    files: texts,
    refused,
    decided: kept,
    named,
    moved,
    removed: gone,
    together,
    editAt: ({ file, line }) => from.get(file)?.[line - 1],
    editNew: (text) => fresh.get(text),
    beside: (edit) => {
      const all = new Set([edit, ...[...groups.values()].filter((g) => g.has(edit)).flatMap((g) => [...g])]);
      return [...all].sort((a, b) => a - b);
    },
  };
}

const namedTwice = (edit: number, l: Laid): Refusal => ({
  edit,
  code: "line_named_twice",
  said: `Another edit changes the line ${l.line} already.`,
});
const goneToo = (edit: number, l: Laid): Refusal => ({
  edit,
  code: "line_removed",
  said: `Another edit takes the line ${l.line} out.`,
});
