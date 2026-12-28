// A Word file as its lines: the folder's files read back line by line, each line with where it stands, Word's own id
// of its paragraph or row and the tracked changes in it. A paragraph of a row's cell is on the row's line, and so is
// whatever else has no line of its own on the line round it.
import type { OpenDocument, PendingChange } from "@agentic-office/contracts";
import { attr, bindAnchors, countBelow, placesOf, REVISION_ELEMENTS, revisionsIn, sameAsBefore, tally, viewOf, type BoundDoc, type DocView, type Named, type ViewBlock } from "@agentic-office/service/core";
import type { AnchorId, AnchorMap, BlockKind, BlockPath, StoryScope } from "@agentic-office/types";
import type { FolderBase, FolderFile } from "@agentic-office/contracts/folder";
import { listedUnder } from "@agentic-office/service/folder";
import { commentsBy } from "./comments.ts";
import { fieldsBy } from "./fields.ts";
import { lineOfBlock, linesOfFile, writtenIn, type Place } from "./file-lines.ts";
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
  /** As lineAt, of a block of the document's view. */
  lineOn(block: ViewBlock): Laid | undefined;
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

const pendingOf = (p: PendingChange, all: RevisionsIn): Pending => ({
  id: idOf(revisionsOf(p, all)),
  kind: p.kind,
  author: p.author,
  date: p.date,
  text: p.text,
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

/** The line of each block of a view, or of the nearest block round it that has one. `own`: the block's own line. */
function linesRound(view: DocView, own: ReadonlyMap<ViewBlock, Laid>): Map<ViewBlock, Laid> {
  const out = new Map<ViewBlock, Laid>();
  for (const { blocks } of view.stories) {
    /** The last block with a line at each depth: a block stands after those round it. */
    const round: ViewBlock[] = [];
    for (const b of blocks) {
      const depth = b.path.length;
      const line = own.get(b);
      if (line !== undefined) {
        out.set(b, line);
        round.length = Math.min(round.length, depth);
        round[depth] = b;
        continue;
      }
      const near = round.findLast((x) => x !== undefined && x.path.length < depth && x.path.every((k, i) => b.path[i] === k));
      const over = near === undefined ? undefined : out.get(near);
      if (over !== undefined) out.set(b, over);
    }
  }
  return out;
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
function idsOwned(lines: readonly Laid[], view: DocView): (l: Laid) => string | null {
  const shared = sharedIds(view);
  const isApart = (l: Laid): boolean => l.kind === "opaque" || l.kind === "section_mark";
  const objects = new Map(lines.flatMap((l): [string, Laid][] => (isApart(l) && l.para !== null ? [[l.para, l]] : [])).reverse());
  if (objects.size > 0) for (const l of lines) if (l.para !== null && !isApart(l) && objects.has(l.para)) objects.delete(l.para);
  return (l) => (l.para === null || shared.has(l.para.toUpperCase()) || (isApart(l) && objects.get(l.para) !== l) ? null : l.para);
}

/** A line, the very one that an earlier version of the file had where it says the same: what is worked out of it is kept with it. */
const laid = sameAsBefore<Laid>();

const once = <T>(make: () => T): (() => T) => {
  let made: { readonly value: T } | null = null;
  return () => (made ??= { value: make() }).value;
};

/** The lines of the folder's files as each file tells them, with their blocks. */
function linesIn(files: readonly FolderFile[], doc: OpenDocument, { stories, at }: BoundDoc): { readonly lines: Laid[]; readonly blocks: ViewBlock[] } {
  const wdoc = viewOf(doc).wdoc.stories;
  const places = stories.map((s, k): Place => {
    const { part, named } = wdoc[k] as (typeof wdoc)[number];
    const paras = placesOf(named, "w:p");
    return { ...s, partName: part, named, paragraph: (el) => countBelow(paras, el) };
  });
  const shown = files.filter((f) => f.editable);
  const starts = shown.map((f) => at.get(writtenIn(f)[0]?.anchor as AnchorId));
  const lines: Laid[] = [];
  const blocks: ViewBlock[] = [];
  shown.forEach((f, k) => {
    const [start, next] = [starts[k], starts[k + 1]];
    const place = places[start?.story ?? -1];
    if (start !== undefined && place !== undefined) {
      const to = next !== undefined && next.story === start.story && next.block > start.block ? next.block : place.story.blocks.length;
      const all = linesOfFile(f, place, start.block, to);
      if (all !== null) {
        for (const l of all.lines) lines.push(l);
        for (const b of all.blocks) blocks.push(b);
        return;
      }
    }
    for (const own of writtenIn(f)) {
      const on = at.get(own.anchor);
      const [over, b] = [places[on?.story ?? -1], on === undefined ? undefined : stories[on.story]?.story.blocks[on.block]];
      if (over === undefined || b === undefined) continue;
      lines.push(lineOfBlock(f, own, b, over));
      blocks.push(b);
    }
  });
  return { lines, blocks };
}

/** The lines of `doc` as its folder has them, its blocks named as `map` names them. */
export function layoutOf(files: readonly FolderFile[], base: FolderBase, doc: OpenDocument, map: AnchorMap): Layout {
  const under = listedUnder(base);
  const view = viewOf(doc);
  const revisions = revisionsIn(view.wdoc);
  const bound = bindAnchors(view, map);
  const { lines, blocks } = linesIn(files, doc, bound);
  const idOwned = idsOwned(lines, view);
  const [comments, fields] = [commentsBy(view, lines), fieldsBy(doc, lines)];
  const body = lines.filter((l) => l.scope === "body");
  const last = body.findLast((l) => l.path.length === 1) ?? body.at(-1);
  // The page of the last section has no line of its own, so what is pending in it is on the line it ends with.
  const paged = (base.end ?? []).map((p) => pendingOf(p, revisions));
  const isPending = view.wdoc.stories.some((x) => [...REVISION_ELEMENTS].some((name) => placesOf(x.named, name).length > 0));
  const all = lines.map((l, k): Laid => {
    const block = isPending ? base.blocks.get(l.line)?.block : undefined;
    const pending = [...(block === undefined ? [] : under(block)).map((p) => pendingOf(p, revisions)), ...(l === last ? paged : [])];
    const [para, said, held] = [idOwned(l), comments.get(l.line), fields.get(l.line)];
    if (pending.length === 0 && para === l.para && said === undefined && held === undefined) return l;
    return laid((blocks[k] as ViewBlock).body, { ...l, pending, para, comments: said ?? [], fields: held ?? [] });
  });
  const end = all[last === undefined ? -1 : lines.indexOf(last)];
  const place = once(() => atPlace(all));
  const round = once(() => linesRound(view, new Map(all.map((l, k) => [blocks[k] as ViewBlock, l] as const))));
  const names = once(() => byPlace(map.entries));
  return {
    doc,
    lines: all,
    end: end === undefined ? null : { line: end, from: end.pending.length - paged.length },
    lineAt: (scope, path) => place()(scope, path),
    anchorAt: (scope, path) => names()(scope, path)?.anchor,
    lineOf: (anchor) => {
      const on = bound.at.get(anchor);
      const b = on === undefined ? undefined : bound.stories[on.story]?.story.blocks[on.block];
      return b === undefined ? undefined : round().get(b);
    },
    lineOn: (block) => round().get(block),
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

/** A line's text without the numbers of the sections that show it, a header's or footer's: they change as sections come and go. */
export const unsectioned = (text: string): string => text.replace(/^\[sections? \d+(?:, \d+)* · /u, "[");

/** Whether `l` stands in what `of` shows: a table's row, a row's nested table. */
export const within = (l: Laid, of: Laid): boolean =>
  l !== of && l.scope === of.scope && l.path.length > of.path.length && of.path.every((k, i) => l.path[i] === k);
