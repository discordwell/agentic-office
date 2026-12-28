// The tracked changes a save wrote, each on the line that shows the paragraph or row it stands in. One that struck a
// whole paragraph or row is on no line of the new file, which shows them no more: it goes to the line that is gone. Words
// written over in a change that the same author has pending are that change's still, and a struck note's mark is its line's.
import type { OpenDocument } from "@agentic-office/contracts";
import { attr, child, placesAmong, REVISION_ELEMENTS, textContent, viewOf, type Named } from "@agentic-office/service/core";
import type { StoryScope } from "@agentic-office/types";
import type { Laid, Layout } from "./layout.ts";
import { newNotes } from "./note-changes.ts";

export const idAt = (n: Named, i: number): string =>
  REVISION_ELEMENTS.has(n.name[i] ?? "") ? (attr(n, i, "w", "id") ?? "") : "";

export function storiesOf(doc: OpenDocument): ReadonlyMap<StoryScope, Named> {
  const stories = byDoc.get(doc) ?? new Map(viewOf(doc).wdoc.stories.map((s) => [s.scope, s.named] as const));
  byDoc.set(doc, stories);
  return stories;
}
const byDoc = new WeakMap<OpenDocument, ReadonlyMap<StoryScope, Named>>();

/** Where a part's revisions stand, in its order. */
const revisionsIn = (n: Named): number[] => placesAmong(n, [...REVISION_ELEMENTS]);

/**
 * The ids of the new file's revisions that a save by `author` did not write: those the old file has, and the new id on
 * the second half of a colleague's insertion that new words cut in two, which stays the colleague's.
 */
export function pendingBefore(before: Layout, after: Layout, author: string): Set<string> {
  const out = new Set([...storiesOf(before.doc).values()].flatMap(idsIn));
  for (const n of storiesOf(after.doc).values())
    for (const i of revisionsIn(n)) if ((attr(n, i, "w", "author") ?? author) !== author) out.add(idAt(n, i));
  return out;
}

export function idsIn(n: Named): string[] {
  return revisionsIn(n).flatMap((i) => idAt(n, i) || []);
}

/** What Word marks a cell with that a column put in or took out, and what it records of a table, a row and a cell beside it. */
const OF_CELL = ["w:cellIns", "w:cellDel"];
const OF_COLUMN = new Set([...OF_CELL, "w:tcPrChange", "w:trPrChange", "w:tblGridChange"]);

/** The revisions of the columns of the table at `table` that `author` put in or took out, with the words of their cells. */
export function columnRevisions(n: Named, table: number, author: string): number[] {
  const ofCell = (i: number): boolean => {
    const cell = up(n, i).find((at) => n.name[at] === "w:tc");
    const tcPr = cell === undefined ? -1 : child(n, cell, "w:tcPr");
    return tcPr >= 0 && OF_CELL.some((name) => child(n, tcPr, name) >= 0);
  };
  return revisionsIn(n).flatMap((i) =>
    i > table && i < (n.t.pair[table] ?? table) && attr(n, i, "w", "author") === author && (OF_COLUMN.has(n.name[i] ?? "") || ofCell(i)) ? [Number(idAt(n, i))] : [],
  );
}

/** Whether a table has a column pending that `author` put in or took out. */
export function hasColumnPending({ doc }: Layout, table: Laid, author: string): boolean {
  const n = storiesOf(doc).get(table.scope);
  return n !== undefined && columnRevisions(n, table.el, author).some((id) => revisionsIn(n).some((i) => OF_CELL.includes(n.name[i] ?? "") && idAt(n, i) === `${id}`));
}

/** The words in an element, without spaces: those that stand, or those the revisions of `by` struck. */
function wordsIn(n: Named, el: number, by: ReadonlySet<string> | null): string {
  const out: string[] = [];
  const last = n.t.pair[el] ?? el;
  for (let i = el + 1; i < last; i++) {
    const name = n.name[i];
    if (by === null ? name !== "w:t" : name !== "w:delText" && name !== "w:t") continue;
    if (by !== null && !up(n, i).some((at) => STRIKES.has(n.name[at] ?? "") && by.has(idAt(n, at)))) continue;
    out.push(textContent(n.t, i));
  }
  return out.join("").replace(/\s+/gu, "");
}
const STRIKES = new Set(["w:del", "w:moveFrom"]);

/** The elements round one, the nearest first. */
export function up(n: Named, i: number): number[] {
  const out: number[] = [];
  for (let at = n.t.parent[i] ?? -1; at >= 0; at = n.t.parent[at] ?? -1) out.push(at);
  return out;
}

/** A paragraph or row the save struck whole: its revisions, and the line round it, if any. */
interface Struck {
  readonly name: string;
  readonly words: string;
  readonly ids: string[];
  readonly round: Laid | null;
}

/** Whether a revision is of a paragraph's mark: the break after the paragraph is what it puts in or takes out. */
const ofMark = (n: Named, i: number): boolean => {
  const props = n.t.parent[i] ?? -1;
  return n.name[props] === "w:rPr" && n.name[n.t.parent[props] ?? -1] === "w:pPr";
};

/**
 * The w:id of each revision the save wrote, by the line of the new file it is on, or by the line of the old one that it
 * took out. `was`: the line of the old file each line of the new one was; `gone`: the old file's lines that are no more;
 * `tracked`: the edits are tracked, so words written over in a change that was pending are that change's; `there`: the
 * ids of the new file's revisions that were pending before.
 */
export function newRevisions(
  before: Layout,
  after: Layout,
  was: ReadonlyMap<Laid, Laid>,
  gone: readonly Laid[],
  tracked: boolean,
  there: ReadonlySet<string>,
): Map<Laid, number[]> {
  const out = new Map<Laid, number[]>();
  const put = (line: Laid, ids: readonly string[]): void => {
    out.set(line, [...new Set([...(out.get(line) ?? []), ...ids.map(Number)])].sort((a, b) => a - b));
  };
  const old = storiesOf(before.doc);
  for (const [scope, n] of storiesOf(after.doc)) {
    const mine = new Set(idsIn(n).filter((id) => !there.has(id)));
    if (mine.size === 0) continue;
    const lines = after.lines.filter((l) => l.scope === scope);
    // An object that floats has a line beside that of the paragraph it stands in, whose words the revisions are of.
    const floats = lines.filter((l) => l.kind === "opaque");
    // A section's break stands in the paragraph it ends, and the revisions there but its own are of that one's line.
    const ends = new Map(lines.filter((l) => l.kind === "section_mark").map((l) => [l.el, l] as const));
    const shown = new Map([...ends, ...[...floats, ...lines.filter((l) => l.kind !== "opaque" && l.kind !== "section_mark")].map((l) => [l.el, l] as const)]);
    const struck = new Map<number, Struck>();
    const marks: { readonly line: Laid; readonly id: string; readonly name: string }[] = [];
    revisionsIn(n).forEach((i) => {
      const name = n.name[i] ?? "";
      const id = idAt(n, i);
      if (id === "" || !mine.has(id)) return;
      const round = up(n, i);
      const k = round.findIndex((at) => shown.has(at));
      const ofSection = round.some((at) => n.name[at] === "w:sectPr");
      // What stands in a text box is on the box's own line.
      const boxed = round.slice(0, k).some((at) => n.name[at] === "w:txbxContent");
      const apart = boxed ? floats.find((l) => l.el === round[k]) : ofSection ? ends.get(round[k] ?? -1) : undefined;
      const line = apart ?? shown.get(round[k] ?? -1) ?? (ofSection ? (after.end?.line ?? null) : null);
      const el = round.slice(0, k < 0 ? round.length : k).findLast((at) => n.name[at] === "w:p" || n.name[at] === "w:tr");
      // A paragraph struck in a cell that stays is on its row's line.
      if (el === undefined || (n.name[el] === "w:p" && line?.kind === "row")) {
        if (line === null) return;
        if (el === undefined && was.has(line) && ofMark(n, i)) marks.push({ line, id, name });
        else put(line, [id]);
        return;
      }
      const s = struck.get(el) ?? { name: n.name[el] ?? "", words: wordsIn(n, el, mine), ids: [], round: line };
      s.ids.push(id);
      struck.set(el, s);
    });
    // A paragraph put in or taken out at the end of its part has the break before it marked, on the line that stays.
    for (const { line, id, name } of marks) {
      // What floats beside the line is of its paragraph too.
      const later = lines.slice(lines.indexOf(line) + 1).filter((l) => l.el !== line.el);
      const next = later.findIndex((l) => was.has(l));
      const added = later.slice(0, next < 0 ? undefined : next).at(-1);
      const until = lines.filter((l) => l.el > line.el && was.has(l)).reduce((least, l) => Math.min(least, l.el), n.t.count);
      const taken = [...struck].filter(([el]) => el > line.el && el < until).sort(([a], [b]) => a - b).at(-1);
      if (name === "w:ins" && added !== undefined) put(added, [id]);
      else if (name === "w:del" && taken !== undefined) taken[1].ids.push(id);
      else put(line, [id]);
    }
    const from = old.get(scope);
    const left = gone.filter((l) => l.scope === scope && l.el >= 0);
    /** Whether a line of the old file shows an object, as a control with paragraphs of its own, that holds this one. */
    const holds = (l: Laid, s: Struck): boolean =>
      from !== undefined &&
      from.name.some((name, i) => i > l.el && i < (from.t.pair[l.el] ?? l.el) && name === s.name && wordsIn(from, i, null) === s.words);
    /** Whether a line of the old file stood in what the line round this one was, as a paragraph of a control may. */
    const couldBe = (l: Laid, { round }: Struck): boolean => {
      const shell = round === null ? undefined : was.get(round);
      return round === null || (shell !== undefined && l.el > shell.el && l.el < (from?.t.pair[shell.el] ?? shell.el));
    };
    for (const s of struck.values()) {
      const at = left.findIndex((l) => couldBe(l, s) && from?.name[l.el] === s.name && wordsIn(from, l.el, null) === s.words);
      const [line] = at < 0 ? [s.round ?? left.find((l) => holds(l, s))] : left.splice(at, 1);
      if (line !== null && line !== undefined) put(line, s.ids);
    }
  }
  if (!tracked) return whole(out, after);
  const stories = storiesOf(after.doc);
  for (const [now, then] of was) {
    const [n, b] = [stories.get(now.scope), old.get(then.scope)];
    if (out.has(now) || now.text === then.text || n === undefined || b === undefined || now.el < 0 || then.el < 0) continue;
    const ids = writtenOver(b, then.el, n, now.el);
    if (ids.length > 0) put(now, ids);
  }
  const all = whole(out, after);
  ofTables(all, after.lines.filter((l) => !was.has(l)), stories);
  ofTables(all, gone, old);
  for (const l of gone) {
    const [note, n] = [NOTE_MARKS.get(l.scope), old.get(l.scope)];
    if (note === undefined || n === undefined || all.has(l)) continue;
    const el = [l.el, ...up(n, l.el)].find((at) => n.name[at] === note.note) ?? -1;
    const ids = [...stories.values()].flatMap((x) => struckMark(x, note.mark, attr(n, el, "w", "id") ?? "").filter((id) => !there.has(id)));
    // Its mark goes with the words round it, which one decision decides.
    const together = after.lines.flatMap((x) => x.pending.map((p) => p.id.split("+"))).filter((x) => x.some((id) => ids.includes(id)));
    if (ids.length > 0) all.set(l, [...new Set([...ids, ...together.flat()].map(Number))].sort((a, b) => a - b));
  }
  return all;
}

/** A table's own line, where the whole table is new or gone, has the revisions of its rows. */
function ofTables(all: Map<Laid, number[]>, lines: readonly Laid[], stories: ReadonlyMap<StoryScope, Named>): void {
  for (const t of lines) {
    const last = stories.get(t.scope)?.t.pair[t.el] ?? t.el;
    if (t.kind !== "table" || all.has(t)) continue;
    const ids = lines.flatMap((l) => (l.scope === t.scope && l.el > t.el && l.el < last ? (all.get(l) ?? []) : []));
    if (ids.length > 0) all.set(t, [...new Set(ids)].sort((a, b) => a - b));
  }
}

/** Takes the revisions of the last section's page off the line that `revisions` has them on, which only ends it. */
export function lastPageRevisions(after: Layout, revisions: Map<Laid, number[]>): number[] {
  const line = after.end?.line;
  const all = line === undefined ? undefined : revisions.get(line);
  const n = storiesOf(after.doc).get("body");
  if (line === undefined || all === undefined || n === undefined) return [];
  const ofPages = new Set(revisionsIn(n).flatMap((i) => (n.name[i] === "w:sectPrChange" ? [Number(idAt(n, i))] : [])));
  const [page, left] = [all.filter((id) => ofPages.has(id)), all.filter((id) => !ofPages.has(id))];
  if (left.length > 0) revisions.set(line, left);
  else revisions.delete(line);
  return page;
}

/** Whether a line's markup is as it was. A table's own line has what stands before its rows. */
export function sameMarkup(before: Layout, was: Laid, after: Layout, now: Laid): boolean {
  const markup = (doc: OpenDocument, l: Laid): string | null => {
    const n = storiesOf(doc).get(l.scope);
    if (n === undefined || l.el < 0) return null;
    const last = n.t.pair[l.el] ?? l.el;
    let row = l.kind === "table" ? l.el + 1 : -1;
    while (row >= 0 && row < last && n.name[row] !== "w:tr") row++;
    if (row === last) row = -1;
    // A note before this one gives it another id, as it does another number, and it is the same.
    return n.t.source.slice(n.t.start[l.el], n.t.start[row < 0 ? last : row]).replace(/(<(?:\w+:)?(?:foot|end)noteReference\b[^>]*?) (?:\w+:)?id="\d+"/gu, "$1");
  };
  const old = markup(before.doc, was);
  return old !== null && old === markup(after.doc, now);
}

const NOTE_MARKS: ReadonlyMap<StoryScope, { readonly note: string; readonly mark: string }> = new Map([
  ["fn", { note: "w:footnote", mark: "w:footnoteReference" }],
  ["en", { note: "w:endnote", mark: "w:endnoteReference" }],
]);

/** The w:ids of the revisions that strike the mark of the note `id`. */
const struckMark = (n: Named, mark: string, id: string): string[] =>
  n.name.flatMap((name, i) =>
    name !== mark || attr(n, i, "w", "id") !== id ? [] : up(n, i).flatMap((at) => (STRIKES.has(n.name[at] ?? "") ? idAt(n, at) || [] : [])),
  );

/** The revisions in element `now` that the old file had there with other words, each with those beside it of its author. */
function writtenOver(b: Named, then: number, n: Named, now: number): string[] {
  const inside = (x: Named, el: number): Map<string, number> =>
    new Map(x.name.flatMap((_, i) => (i > el && i < (x.t.pair[el] ?? el) && idAt(x, i) !== "" ? [[idAt(x, i), i] as const] : [])));
  const [older, newer] = [inside(b, then), inside(n, now)];
  const words = (x: Named, el: number): string => wordsIn(x, el, null);
  const out = new Set<string>();
  for (const [id, i] of newer) {
    const o = older.get(id);
    if (o === undefined || words(b, o) === words(n, i)) continue;
    const by = attr(n, i, "w", "author");
    const p = up(n, i).find((at) => n.name[at] === "w:p") ?? -1;
    const kin = [...newer].filter(([, x]) => up(n, x).includes(p) && attr(n, x, "w", "author") === by);
    for (const [x, at] of kin) if (ofMark(n, at) || beside(n, i, at)) out.add(x);
  }
  return [...out];
}

/** Whether two elements of one parent have no words or objects of the text itself between them. */
function beside(n: Named, a: number, b: number): boolean {
  if (n.t.parent[a] !== n.t.parent[b]) return false;
  const [from, to] = a < b ? [a, b] : [b, a];
  for (let i = (n.t.pair[from] ?? from) + 1; i < to; i++) if (n.t.parent[i] === n.t.parent[a] && n.name[i] === "w:r") return false;
  return true;
}

/** `by` with the revisions that one decision decides on one line: the first of them's, and a move's and a new note's on both its lines. */
function whole(by: ReadonlyMap<Laid, readonly number[]>, { lines, doc }: Layout): Map<Laid, number[]> {
  const both = new Set([...newNotes(doc).keys(), ...[...storiesOf(doc).values()].flatMap((n) => placesAmong(n, [...MOVES]).flatMap((i) => idAt(n, i) || []))]);
  const line = new Map([...by].flatMap(([l, ids]) => ids.map((id) => [id, l] as const)));
  for (const p of lines.flatMap((l) => l.pending)) {
    const ids = p.id.split("+").map(Number).filter((id) => line.has(id));
    const first = ids[0] === undefined ? undefined : line.get(ids[0]);
    if (first !== undefined) for (const id of ids) line.set(id, first);
  }
  const out = new Map<Laid, number[]>();
  for (const [id, l] of [...line].sort(([a], [b]) => a - b)) out.set(l, [...(out.get(l) ?? []), id]);
  for (const [l, ids] of by) if (!out.has(l) && ids.some((id) => both.has(`${id}`))) out.set(l, out.get(line.get(ids[0] ?? -1) ?? l) ?? [...ids]);
  return out;
}
const MOVES = new Set(["w:moveFrom", "w:moveTo"]);
