// A Word file as its lines: the folder's files read back line by line, each line with where it stands, Word's own id
// of its paragraph or row and the tracked changes in it. A paragraph of a row's cell is on the row's line, and so is
// whatever else has no line of its own on the line round it.
import { atomText, withoutAlt } from "@agentic-office/contracts/marks";
import type { OpenDocument, PendingChange } from "@agentic-office/contracts";
import { attr, revisionsIn, tally, viewSteps, type DocView, type Named, type ViewBlock } from "@agentic-office/service/core";
import type { Steps } from "@agentic-office/contracts/turns";
import type { AnchorId, AnchorMap, BlockKind, BlockPath, StoryScope } from "@agentic-office/types";
import type { FolderBase, FolderFile } from "@agentic-office/contracts/folder";
import { listedUnder } from "@agentic-office/service/folder";
import { commentsBy } from "./comments.ts";
import { fieldsBy } from "./fields.ts";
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

/** A line before what is known of it by looking at all of them. */
type Bare = Omit<Laid, "para" | "comments" | "fields">;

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

const pendingOf = (p: PendingChange, all: RevisionsIn, notes: ReadonlyMap<string, readonly string[]>): Pending => ({
  id: idOf([...new Set(revisionsOf(p, all).flatMap((id) => [id, ...(notes.get(`${id}`) ?? []).map(Number)]))]),
  kind: p.kind,
  author: p.author,
  date: p.date,
  text: p.text.replace(/⟦(?:fn|en) \d+⟧/gu, atomText),
  ...(p.what === undefined ? {} : { what: p.what }),
});

const placeOf = (scope: StoryScope, path: BlockPath): string => `${scope}|${path.join(".")}`;

/** The line of the block at a place, or of the nearest block round it that has one. */
export function atPlace<L extends Pick<Laid, "scope" | "path">>(lines: readonly L[]): (scope: StoryScope, path: BlockPath) => L | undefined {
  const byPlace = new Map(lines.map((l) => [placeOf(l.scope, l.path), l] as const));
  return (scope, path) => {
    for (let k = path.length; k > 0; k--) {
      const l = byPlace.get(placeOf(scope, path.slice(0, k)));
      if (l !== undefined) return l;
    }
    return undefined;
  };
}

export function elementOf({ source: s, kind }: ViewBlock): number {
  switch (s.k) {
    case "p":
    case "object":
    case "sect":
      return s.para.at;
    case "tbl":
      return s.table.at;
    case "row":
      return kind === "row" ? s.row.at : (s.cell?.at ?? -1);
    case "sdt":
      return s.sdt.at;
  }
}

/** The number of an element's paragraph in its part: its own, or that of the first paragraph in it. */
function paragraphsOf(n: Named): (el: number) => number {
  const before = new Int32Array(n.t.count + 1);
  for (let i = 0; i < n.t.count; i++) before[i + 1] = (before[i] ?? 0) + (n.name[i] === "w:p" ? 1 : 0);
  return (el) => before[el] ?? 0;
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

/** Word's id of the paragraph or row of each line that shows one, by the line. */
function* parasOf(view: DocView, lines: readonly Bare[]): Steps<Map<AnchorId, string>> {
  const parts = new Map(view.wdoc.stories.map((x) => [x.scope, x.named] as const));
  const idAt = (n: Named, el: number): string => attr(n, el, "w14", "paraId") ?? "";
  const count = new Map<string, number>();
  for (const n of parts.values())
    for (const [id, times] of yield* idsIn.steps(n)) count.set(id, (count.get(id) ?? 0) + times);
  const out = new Map<AnchorId, string>();
  const given = new Set<string>();
  // An object or a section break is in a paragraph whose id its own line has, where it has one.
  const apart = (l: Bare): number => (l.kind === "opaque" || l.kind === "section_mark" ? 1 : 0);
  for (const l of [...lines].sort((a, b) => apart(a) - apart(b))) {
    yield;
    const n = parts.get(l.scope);
    const id = n === undefined || l.el < 0 ? "" : idAt(n, l.el);
    const own = Number.parseInt(id, 16) >= COUNTED && count.get(id.toUpperCase()) === 1;
    if (!own || given.has(id)) continue;
    given.add(id);
    out.set(l.line, id);
  }
  return out;
}

/** The lines of `doc` as its folder has them, its blocks named as `map` names them. */
export function* layoutOf(files: readonly FolderFile[], base: FolderBase, doc: OpenDocument, map: AnchorMap): Steps<Layout> {
  const under = listedUnder(base);
  const pendingUnder = (line: AnchorId): readonly PendingChange[] => {
    const block = base.blocks.get(line)?.block;
    return block === undefined ? [] : under(block);
  };
  const view = yield* viewSteps(doc);
  const revisions = revisionsIn(view.wdoc);
  yield;
  const notes = newNotes(doc);
  yield;
  const elements = new Map(
    view.stories.flatMap((x) => x.blocks).map((b) => [placeOf(b.scope, b.path), elementOf(b)] as const),
  );
  const numbers = new Map(
    view.stories.flatMap((x) => x.blocks).flatMap((b) => (b.body.k === "text" && b.body.labelNow !== undefined && /[\p{L}\p{N}]/u.test(b.body.labelNow) ? [[placeOf(b.scope, b.path), b.body.labelNow] as const] : [])),
  );
  const entries = new Map(map.entries.map((e) => [e.anchor, e] as const));
  const places = new Map(view.wdoc.stories.map((x) => [x.scope, { partName: x.part, paragraph: paragraphsOf(x.named) }] as const));
  const lines: Bare[] = [];
  for (const f of files) {
    if (!f.editable) continue;
    for (const { anchor, text, at: fileLine, end } of writtenIn(f)) {
      yield;
      const entry = entries.get(anchor);
      if (entry === undefined) continue;
      const { anchor: line, scope, path, kind } = entry;
      const place = places.get(scope);
      const el = elements.get(placeOf(scope, path));
      const numberNow = numbers.get(placeOf(scope, path));
      if (place === undefined || el === undefined) continue;
      lines.push({
        line,
        part: partOf(scope),
        partName: place.partName,
        at: place.paragraph(el),
        text,
        ...(numberNow === undefined ? {} : { numberNow }),
        pending: pendingUnder(line).map((p) => pendingOf(p, revisions, notes)),
        scope,
        path,
        kind,
        el,
        file: f.path,
        fileLine,
        end,
      });
    }
  }
  const paras = yield* parasOf(view, lines);
  const comments = commentsBy(view, lines);
  yield;
  const fields = fieldsBy(doc, lines);
  yield;
  const body = lines.filter((l) => l.scope === "body");
  const last = body.findLast((l) => l.path.length === 1) ?? body.at(-1);
  // The page of the last section has no line of its own, so what is pending in it is on the line it ends with.
  const paged = (base.end ?? []).map((p) => pendingOf(p, revisions, notes));
  const all = lines.map((l): Laid => ({
    ...l,
    para: paras.get(l.line) ?? null,
    comments: comments.get(l.line) ?? [],
    fields: fields.get(l.line) ?? [],
    ...(l === last ? { pending: [...l.pending, ...paged] } : {}),
  }));
  const end = all[last === undefined ? -1 : lines.indexOf(last)];
  yield;
  const lineAt = atPlace(all);
  yield;
  const names = new Map(map.entries.map((e) => [placeOf(e.scope, e.path), e.anchor] as const));
  return {
    doc,
    lines: all,
    end: end === undefined ? null : { line: end, from: end.pending.length - paged.length },
    lineAt,
    anchorAt: (scope, path) => names.get(placeOf(scope, path)),
    lineOf: (anchor) => {
      const e = entries.get(anchor);
      return e === undefined ? undefined : lineAt(e.scope, e.path);
    },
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
