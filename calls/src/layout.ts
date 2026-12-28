// A Word file as its lines: the folder's files read back line by line, each line with where it stands, Word's own id
// of its paragraph or row and the tracked changes in it. A paragraph of a row's cell is on the row's line, and so is
// whatever else has no line of its own on the line round it.
import { atomText, withoutAlt } from "@agentic-office/contracts/marks";
import type { OpenDocument, PendingChange } from "@agentic-office/contracts";
import { attr, bindAnchors, countBelow, placesOf, REVISION_ELEMENTS, revisionsIn, tally, viewOf, viewSteps, type BoundDoc, type DocView, type Named, type StoryView, type ViewBlock } from "@agentic-office/service/core";
import type { Steps } from "@agentic-office/contracts/turns";
import type { AnchorId, AnchorMap, BlockKind, BlockPath, StoryScope } from "@agentic-office/types";
import type { FolderBase, FolderFile } from "@agentic-office/contracts/folder";
import { listedUnder } from "@agentic-office/service/folder";
import { commentsBy } from "./comments.ts";
import { fieldsBy } from "./fields.ts";
import { lineOfBlock, linesOfFile, writtenIn, type Bare, type Place } from "./file-lines.ts";
import { newNotes } from "./note-changes.ts";
import type { Part, Pending, WordChange, WordLine } from "./types.ts";

type RevisionsIn = ReturnType<typeof revisionsIn>;

export interface Laid extends Omit<WordLine, "pictures" | "charts" | "style"> {
  readonly line: AnchorId;
  readonly scope: StoryScope;
  readonly path: BlockPath;
  readonly kind: BlockKind;
  /** The element it shows, by its place in its part's tokens. */
  readonly el: number;
  /** Its place in the folder's files: its line, from 0, and where the lines under it that go with it end. */
  readonly file: string;
  readonly fileLine: number;
  readonly end: number;
}

export interface Layout {
  readonly doc: OpenDocument;
  readonly lines: readonly Laid[];
  /** The body's last line, which the last section ends with, and where among its pending changes those of its page start. */
  readonly end: { readonly line: Laid; readonly from: number } | null;
  /** The line of the block at a place, or of the nearest block round it that has one. */
  lineAt(scope: StoryScope, path: BlockPath): Laid | undefined;
  /** The name of the block at a place. */
  anchorAt(scope: StoryScope, path: BlockPath): AnchorId | undefined;
  /** As lineAt, of a block by its name. */
  lineOf(anchor: AnchorId): Laid | undefined;
  /** As lineAt, of a block of the document's view, by its story's place among the stories and its own in that. */
  lineOn(story: number, block: number): Laid | undefined;
}

/** The w:id of each revision a decision of a pending change decides: the other half of one that is cut in two too. */
function revisionsOf(p: PendingChange, { byKey }: RevisionsIn): number[] {
  const keys = [p.key, ...(p.parts ?? [])].flatMap((key) => {
    const e = byKey.get(key);
    return e === undefined ? [key] : [e.key, ...e.also];
  });
  return [...new Set(keys)].map((key) => Number(key.slice("rev:".length)));
}

/** A tracked change's id: its revisions, joined, so that it says in any call which ones it means. */
export const idOf = (revisions: readonly number[]): string => [...revisions].sort((a, b) => a - b).join("+");

const pendingOf = (p: PendingChange, all: RevisionsIn, notes: ReadonlyMap<string, readonly string[]>): Pending => ({
  id: idOf([...new Set(revisionsOf(p, all).flatMap((id) => [id, ...(notes.get(`${id}`) ?? []).map(Number)]))]),
  kind: p.kind,
  author: p.author,
  date: p.date,
  text: p.text.replace(/⟦(?:fn|en) \d+⟧/gu, atomText),
  ...(p.what === undefined ? {} : { what: p.what }),
});

const PATHS = new WeakMap<BlockPath, string>();
/** A path as a text, kept with it: each version of a file asks for the same ones. */
function pathOf(path: BlockPath): string {
  const text = PATHS.get(path) ?? path.join(".");
  PATHS.set(path, text);
  return text;
}

/** What is at a place of each of these, by its scope and path. */
function byPlace<L extends Pick<Laid, "scope" | "path">>(all: readonly L[]): (scope: StoryScope, path: BlockPath) => L | undefined {
  const scopes = new Map<StoryScope, Map<string, L>>();
  for (const l of all) {
    const paths = scopes.get(l.scope) ?? new Map<string, L>();
    scopes.set(l.scope, paths);
    paths.set(pathOf(l.path), l);
  }
  return (scope, path) => scopes.get(scope)?.get(pathOf(path));
}

/** The line of the block at a place, or of the nearest block round it that has one. */
export function atPlace<L extends Pick<Laid, "scope" | "path">>(lines: readonly L[]): (scope: StoryScope, path: BlockPath) => L | undefined {
  const at = byPlace(lines);
  return (scope, path) => {
    let l = at(scope, path);
    for (let k = path.length - 1; l === undefined && k > 0; k--) l = at(scope, path.slice(0, k));
    return l;
  };
}

/** The line of a story's k-th block, or of the nearest block round it that has one. `own`: each block's own line. */
function lineRound<L>({ blocks }: StoryView, own: readonly (L | undefined)[], k: number): L | undefined {
  const path = blocks[k]?.path ?? [];
  let line = own[k];
  // The blocks round one stand before it, that of the story's top level the farthest.
  for (let i = k - 1, depth = path.length; line === undefined && i >= 0 && depth > 1; i--) {
    const round = blocks[i]?.path ?? [];
    if (round.length >= depth || !round.every((x, d) => x === path[d])) continue;
    depth = round.length;
    line = own[i];
  }
  return line;
}

/** The ids of a part's paragraphs and rows, in capital letters, each by how many have it. */
const idsIn = tally((n, i, say) => {
  const id = n.name[i] === "w:p" || n.name[i] === "w:tr" ? attr(n, i, "w14", "paraId") : undefined;
  if (id !== undefined && id !== "") say(id.toUpperCase());
});

/** The ids that more than one of the file's paragraphs and rows have, in capital letters. */
function sharedIds(view: DocView): Set<string> {
  // Nearly every id is the body's, whose count is kept from version to version.
  const [body = new Map<string, number>(), ...others] = view.wdoc.stories.map((x) => idsIn(x.named)).sort((a, b) => b.size - a.size);
  const out = new Set<string>();
  const beside = new Map<string, number>();
  for (const [id, times] of body) if (times > 1) out.add(id);
  for (const ids of others) for (const [id, times] of ids) beside.set(id, (beside.get(id) ?? 0) + times);
  for (const [id, times] of beside) if (times > 1 || body.has(id)) out.add(id);
  return out;
}

/** The lines with the ids that are theirs alone: each once, and an object's or a section break's paragraph's only where that has no line. */
function idsOwned(lines: readonly Bare[], view: DocView): (l: Bare) => string | null {
  const shared = sharedIds(view);
  const isApart = (l: Bare): boolean => l.kind === "opaque" || l.kind === "section_mark";
  const objects = new Map(lines.flatMap((l): [string, Bare][] => (isApart(l) && l.para !== null ? [[l.para, l]] : [])).reverse());
  if (objects.size > 0) for (const l of lines) if (l.para !== null && !isApart(l) && objects.has(l.para)) objects.delete(l.para);
  return (l) => (l.para === null || shared.has(l.para.toUpperCase()) || (isApart(l) && objects.get(l.para) !== l) ? null : l.para);
}

const once = <T>(make: () => T): (() => T) => {
  let made: { readonly value: T } | null = null;
  return () => (made ??= { value: make() }).value;
};

/** Where a block is: its story's place among the view's, and its own in that. */
interface On {
  readonly story: number;
  readonly block: number;
}

/** The line of a block by its place, or of the nearest block round it that has one. `on`: where the block of each line is. */
function linesOn<L extends Bare>(view: DocView, on: readonly On[], lines: readonly L[]): (story: number, block: number) => L | undefined {
  const own = view.stories.map((s) => new Array<L | undefined>(s.blocks.length).fill(undefined));
  on.forEach(({ story, block }, k) => ((own[story] as (L | undefined)[])[block] = lines[k]));
  return (story, block) => {
    const [s, its] = [view.stories[story], own[story]];
    return s === undefined || its === undefined ? undefined : lineRound(s, its, block);
  };
}

/** The line of a block of `whole`, by its place there, where `lines` has it. */
function linesOnWhole<L extends Bare>(whole: OpenDocument, lines: readonly L[]): (story: number, block: number) => L | undefined {
  const [{ stories }, at] = [viewOf(whole), atPlace(lines)];
  return (story, block) => {
    const b = stories[story]?.blocks[block];
    return b === undefined ? undefined : at(b.scope, b.path);
  };
}

/** The lines of the folder's files as each file tells them, and where the block of each is. */
function* linesIn(files: readonly FolderFile[], doc: OpenDocument, { stories, at }: BoundDoc): Steps<{ readonly lines: Bare[]; readonly on: On[] }> {
  const wdoc = viewOf(doc).wdoc.stories;
  const places = stories.map((s, k): Place => {
    const { part, named } = wdoc[k] as (typeof wdoc)[number];
    const paras = placesOf(named, "w:p");
    return { ...s, partName: part, named, paragraph: (el) => countBelow(paras, el) };
  });
  const shown = files.filter((f) => f.editable);
  const starts = shown.map((f) => at.get(writtenIn(f)[0]?.anchor as AnchorId));
  const lines: Bare[] = [];
  const on: On[] = [];
  for (const [k, f] of shown.entries()) {
    yield;
    const [start, next] = [starts[k], starts[k + 1]];
    const place = places[start?.story ?? -1];
    if (start !== undefined && place !== undefined) {
      const to = next !== undefined && next.story === start.story && next.block > start.block ? next.block : place.story.blocks.length;
      const all = linesOfFile(f, place, start.block, to);
      if (all !== null) {
        for (const l of all.lines) lines.push(l);
        for (const k of all.blocks) on.push({ story: start.story, block: start.block + k });
        continue;
      }
    }
    for (const own of writtenIn(f)) {
      const there = at.get(own.anchor);
      const over = places[there?.story ?? -1];
      const b = there === undefined ? undefined : over?.story.blocks[there.block];
      if (there === undefined || over === undefined || b === undefined) continue;
      lines.push(lineOfBlock(f, own, b, over));
      on.push(there);
    }
  }
  return { lines, on };
}

/**
 * The lines of `doc` as its folder has them, its blocks named as `map` names them. `whole`: the document of which `doc`
 * shows some blocks alone (showingOnly): its fields are numbered there, and a comment can end on a line that is not shown.
 */
export function* layoutOf(files: readonly FolderFile[], base: FolderBase, doc: OpenDocument, map: AnchorMap, whole: OpenDocument = doc): Steps<Layout> {
  const under = listedUnder(base);
  const view = yield* viewSteps(doc);
  const revisions = revisionsIn(view.wdoc);
  yield;
  const notes = newNotes(doc);
  const bound = bindAnchors(view, map);
  yield;
  const { lines, on } = yield* linesIn(files, doc, bound);
  for (const { named } of view.wdoc.stories) yield* idsIn.steps(named);
  const idOwned = idsOwned(lines, view);
  yield;
  const isPending = view.wdoc.stories.some((x) => [...REVISION_ELEMENTS].some((name) => placesOf(x.named, name).length > 0));
  const pending = lines.map((l): Pending[] => {
    const block = isPending ? base.blocks.get(l.line)?.block : undefined;
    return block === undefined ? [] : under(block).map((p) => pendingOf(p, revisions, notes));
  });
  yield;
  const comments = commentsBy(whole === doc ? view : viewOf(whole), lines.map(({ line, scope, path }, k) => ({ line, scope, path, pending: pending[k] ?? [] })));
  yield;
  const fields = fieldsBy(whole, whole === doc ? linesOn(view, on, lines) : linesOnWhole(whole, lines));
  const body = lines.filter((l) => l.scope === "body");
  const last = body.findLast((l) => l.path.length === 1) ?? body.at(-1);
  // The page of the last section has no line of its own, so what is pending in it is on the line it ends with.
  const paged = (base.end ?? []).map((p) => pendingOf(p, revisions, notes));
  const all = lines.map((l, k): Laid => {
    const more = { pending: [...(pending[k] ?? []), ...(l === last ? paged : [])], comments: comments.get(l.line) ?? [], fields: fields.get(l.line) ?? [] };
    // A line is of one version of the file: one that says the same in the next is another, so that the two can stand in one map.
    return { ...l, para: idOwned(l), ...more };
  });
  const end = all[last === undefined ? -1 : lines.indexOf(last)];
  yield;
  const place = once(() => atPlace(all));
  const lineOn = linesOn(view, on, all);
  const names = once(() => byPlace(map.entries));
  return {
    doc,
    lines: all,
    end: end === undefined ? null : { line: end, from: end.pending.length - paged.length },
    lineAt: (scope, path) => place()(scope, path),
    anchorAt: (scope, path) => names()(scope, path)?.anchor,
    lineOf: (anchor) => {
      const there = bound.at.get(anchor);
      return there === undefined ? undefined : lineOn(there.story, there.block);
    },
    lineOn,
  };
}

/** Where a change says its line stands: the line itself, and what it was in the older file. */
type Placed = Pick<WordChange, "line" | "para" | "part" | "partName" | "at" | "oldLine" | "oldPara" | "oldPartName" | "oldAt">;
export const placed = (l: Laid, old: Laid | undefined): Placed => ({
  part: l.part,
  line: l.line,
  para: l.para,
  partName: l.partName,
  at: l.at,
  oldLine: old?.line ?? null,
  oldPara: old?.para ?? null,
  oldPartName: old?.partName ?? null,
  oldAt: old?.at ?? null,
});

/** A text without the alt texts of what it shows, in the line and floating. */
export const unworded = (text: string): string => withoutAlt(text).replace(/ · alt text (?:absent|"(?:[^"]|"(?!⟧| · ))*")/gu, "");

/** A line's text without the numbers of the sections that show it, a header's or footer's: they change as sections come and go. */
export const unsectioned = (text: string): string => text.replace(/^\[sections? \d+(?:, \d+)* · /u, "[");

/** Whether `l` stands in what `of` shows: a table's row, a row's nested table. */
export const within = (l: Laid, of: Laid): boolean =>
  l !== of && l.scope === of.scope && l.path.length > of.path.length && of.path.every((k, i) => l.path[i] === k);
