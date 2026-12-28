// A Word file as its lines: the folder's files read back line by line, each line with where it stands, Word's own id
// of its paragraph or row and the tracked changes in it. A paragraph of a row's cell is on the row's line, and so is
// whatever else has no line of its own on the line round it.
import type { OpenDocument, PendingChange } from "@agentic-office/contracts";
import { attr, bindAnchors, countBelow, keptBy, placesOf, revisionsIn, sameAsBefore, tally, viewOf, type DocView, type Named, type ViewBlock } from "@agentic-office/service/core";
import type { AnchorId, AnchorMap, BlockKind, BlockPath, StoryScope } from "@agentic-office/types";
import type { FolderBase, FolderFile } from "@agentic-office/contracts/folder";
import { apart } from "@agentic-office/contracts/marks";
import { listedUnder } from "@agentic-office/service/folder";
import { commentsBy } from "./comments.ts";
import { fieldsBy } from "./fields.ts";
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

/** Where a line stands, before what is known of it by looking at all of them. */
type Bare = Pick<Laid, "line" | "scope" | "path" | "kind" | "el">;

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

/** An anchored line, or with "+" one that goes on with it. */
const ANCHORED = /^\{([0-9a-z]{6})\}(\+?) ?(.*)$/su;
/** A line under another: a tracked change or a comment. */
export const UNDER: RegExp = /^\s*↳ /u;
/** Ids below this are counted up from 1, as Google Docs writes them, and name no paragraph for good (word-names.ts). */
const COUNTED = 0x10000;

function partOf(scope: StoryScope): Part {
  if (scope === "fn") return "footnotes";
  if (scope === "en") return "endnotes";
  return scope.startsWith("hdr") ? "header" : scope.startsWith("ftr") ? "footer" : "body";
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

/** What a block shows: a paragraph, a table or its part, or a control. */
function shownOf({ source: s, kind }: ViewBlock): { readonly at: number } {
  switch (s.k) {
    case "p":
    case "object":
    case "sect":
      return s.para;
    case "tbl":
      return s.table;
    case "row":
      return kind === "row" ? s.row : (s.cell ?? NOWHERE);
    case "sdt":
      return s.sdt;
  }
}
const NOWHERE = { at: -1 };

/** A story's part, and the number of each paragraph in it. */
interface Place {
  readonly partName: string;
  readonly paragraph: (el: number) => number;
}

/** The number of an element's paragraph in its part: its own, or that of the first paragraph in it. */
const paragraphsOf = (n: Named): ((el: number) => number) => {
  const all = placesOf(n, "w:p");
  return (el) => countBelow(all, el);
};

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

/** An anchored line of a folder's file with those that go on with it, and where the lines under it end. */
interface Written {
  readonly anchor: AnchorId;
  readonly text: string;
  readonly at: number;
  readonly end: number;
}
const WRITTEN = new WeakMap<FolderFile, readonly Written[]>();

function writtenIn(f: FolderFile): readonly Written[] {
  const had = WRITTEN.get(f);
  if (had !== undefined) return had;
  const out: Written[] = [];
  const texts = f.text.split("\n");
  texts.forEach((first, at) => {
    const [, anchor, goesOn, words = ""] = ANCHORED.exec(first) ?? [];
    if (anchor === undefined || goesOn !== "") return;
    const more: string[] = [];
    let end = at + 1;
    for (; end < texts.length; end++) {
      const next = ANCHORED.exec(texts[end] ?? "");
      if (next?.[1] === anchor && next?.[2] === "+") more.push(next[3] ?? "");
      else if (!UNDER.test(texts[end] ?? "")) break;
    }
    out.push({ anchor: anchor as AnchorId, text: [words, ...more].join(" "), at, end });
  });
  WRITTEN.set(f, out);
  return out;
}

/** The ids of a part's paragraphs and rows, in capital letters, each by how many have it. */
const idsIn = tally((n, i, say) => {
  const id = n.name[i] === "w:p" || n.name[i] === "w:tr" ? attr(n, i, "w14", "paraId") : undefined;
  if (id !== undefined && id !== "") say(id.toUpperCase());
});

/** An element's own id, kept with what was read of it: a later version of the file has the same where no edit touched it. */
const idBy = keptBy<string>();

/** Word's id of the paragraph or row of each line that shows one, by the line. `blocks`: the block of each. */
function parasOf(view: DocView, lines: readonly Bare[], blocks: ReadonlyMap<AnchorId, ViewBlock>): Map<AnchorId, string> {
  const parts = new Map(view.wdoc.stories.map((x) => [x.scope, x.named] as const));
  // Nearly every id is the body's, whose count is kept from version to version.
  const [body, ...others] = [...parts].sort(([a], [b]) => Number(b === "body") - Number(a === "body")).map(([, n]) => idsIn(n));
  const beside = new Map<string, number>();
  for (const ids of others) for (const [id, times] of ids) beside.set(id, (beside.get(id) ?? 0) + times);
  const alone = (id: string): boolean => (body?.get(id) ?? 0) + (beside.get(id) ?? 0) === 1;
  const out = new Map<AnchorId, string>();
  const given = new Set<string>();
  // An object or a section break is in a paragraph whose id its own line has, where it has one.
  const isApart = (l: Bare): boolean => l.kind === "opaque" || l.kind === "section_mark";
  for (const l of [...lines.filter((x) => !isApart(x)), ...lines.filter(isApart)]) {
    const [n, b] = [parts.get(l.scope), blocks.get(l.line)];
    if (n === undefined || b === undefined || l.el < 0) continue;
    const id = idBy(shownOf(b), "id", () => apart(attr(n, l.el, "w14", "paraId") ?? ""));
    if (!(Number.parseInt(id, 16) >= COUNTED) || given.has(id) || !alone(id.toUpperCase())) continue;
    given.add(id);
    out.set(l.line, id);
  }
  return out;
}

/** A line, the very one that an earlier version of the file had where it says the same: what is worked out of it is kept with it. */
const laid = sameAsBefore<Laid>();

const once = <T>(make: () => T): (() => T) => {
  let made: { readonly value: T } | null = null;
  return () => (made ??= { value: make() }).value;
};

/** The lines of `doc` as its folder has them, its blocks named as `map` names them. */
export function layoutOf(files: readonly FolderFile[], base: FolderBase, doc: OpenDocument, map: AnchorMap): Layout {
  const under = listedUnder(base);
  const pendingUnder = (line: AnchorId): readonly PendingChange[] => {
    const block = base.blocks.get(line)?.block;
    return block === undefined ? [] : under(block);
  };
  const view = viewOf(doc);
  const revisions = revisionsIn(view.wdoc);
  const bound = bindAnchors(view, map);
  const blocks = new Map(bound.stories.flatMap(({ story, anchors }) => story.blocks.map((b, k) => [anchors[k] as AnchorId, b] as const)));
  const entries = new Map(map.entries.map((e) => [e.anchor, e] as const));
  const places = new Map(view.wdoc.stories.map((x): [StoryScope, Place] => [x.scope, { partName: x.part, paragraph: paragraphsOf(x.named) }]));
  const lines: (Bare & { readonly own: Written; readonly file: string; readonly block: ViewBlock })[] = [];
  for (const f of files) {
    if (!f.editable) continue;
    for (const own of writtenIn(f)) {
      const [entry, block] = [entries.get(own.anchor), blocks.get(own.anchor)];
      if (entry === undefined || block === undefined) continue;
      const { anchor: line, scope, path, kind } = entry;
      lines.push({ line, scope, path, kind, el: shownOf(block).at, own, file: f.path, block });
    }
  }
  const paras = parasOf(view, lines, blocks);
  const [comments, fields] = [commentsBy(view, lines), fieldsBy(doc, lines)];
  const body = lines.filter((l) => l.scope === "body");
  const last = body.findLast((l) => l.path.length === 1) ?? body.at(-1);
  // The page of the last section has no line of its own, so what is pending in it is on the line it ends with.
  const paged = (base.end ?? []).map((p) => pendingOf(p, revisions));
  const all = lines.map((l): Laid => {
    const { line, scope, path, kind, el, own, file, block } = l;
    const place = places.get(scope) as Place;
    const numberNow = block.body.k === "text" && /[\p{L}\p{N}]/u.test(block.body.labelNow ?? "") ? block.body.labelNow : undefined;
    const pending = pendingUnder(line).map((p) => pendingOf(p, revisions));
    return laid(block.body, {
      line,
      part: partOf(scope),
      partName: place.partName,
      at: place.paragraph(el),
      text: own.text,
      ...(numberNow === undefined ? {} : { numberNow }),
      pending: l === last ? [...pending, ...paged] : pending,
      scope,
      path,
      kind,
      el,
      file,
      fileLine: own.at,
      end: own.end,
      para: paras.get(line) ?? null,
      comments: comments.get(line) ?? [],
      fields: fields.get(line) ?? [],
    });
  });
  const end = all[last === undefined ? -1 : lines.indexOf(last)];
  const place = once(() => atPlace(all));
  const names = once(() => byPlace(map.entries));
  const round = once(() => linesRound(view, new Map(all.map((l, k) => [(lines[k] as (typeof lines)[number]).block, l] as const))));
  return {
    doc,
    lines: all,
    end: end === undefined ? null : { line: end, from: end.pending.length - paged.length },
    lineAt: (scope, path) => place()(scope, path),
    anchorAt: (scope, path) => names()(scope, path)?.anchor,
    lineOf: (anchor) => {
      const b = blocks.get(anchor);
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
