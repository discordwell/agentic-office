// Body files form one sequence; any other editable file is a sequence of its own.
import type { ProjectedBlock } from "@agentic-office/contracts";
import type { FolderBase, FolderBaseBlock, FolderFile, FolderLine, LineAt } from "@agentic-office/contracts/folder";
import type { AnchorId } from "@agentic-office/types";
import { joined, keptWith, partsOf } from "../../../core/kept.ts";
import { readFolderFile } from "./read.ts";
import { censusOf, markerDefaults } from "../render/census.ts";

export type Anchored = Exclude<FolderLine, { kind: "attach" }>;
export interface BaseEntry {
  readonly anchor: AnchorId;
  readonly line: Anchored;
  readonly block: ProjectedBlock;
  readonly cells: readonly (readonly AnchorId[])[] | null;
  readonly group: string;
  /** The line's place in its sequence, from 0. */
  readonly order: number;
}
export interface AttachEntry {
  readonly owner: AnchorId | null;
  readonly raw: string;
  readonly at: LineAt;
}
export interface BaseView {
  readonly base: FolderBase;
  readonly entries: ReadonlyMap<AnchorId, BaseEntry>;
  /** The lines known to have moved (FolderSwitches.went). */
  readonly went?: ReadonlySet<AnchorId>;
  readonly groups: ReadonlyMap<string, readonly BaseEntry[]>;
  readonly attach: ReadonlyMap<string, readonly AttachEntry[]>;
  /** Each file a save reads line by line. */
  readonly own: ReadonlyMap<string, OwnFile>;
  /** Each sequence's files, in order. */
  readonly files: ReadonlyMap<string, readonly FolderFile[]>;
  /** Read-only files as parsed, for the fence. */
  readonly readOnly: ReadonlyMap<string, readonly FolderLine[]>;
  /** The style a line of each marker key has with no tag (render/body.ts). */
  readonly defaults: ReadonlyMap<string, string>;
  /** The style a table cell's paragraph of each marker key has with no tag, where it has its own (render/body.ts). */
  readonly cellDefaults: ReadonlyMap<string, string>;
  /** No internal link and no REF or PAGEREF field, so a move loses no bookmark anything names. */
  readonly moveSafe: boolean;
  /** A save writes links, on new lines too (set_link expressible). */
  readonly links?: boolean;
  /** The save tracks its changes (the document's mode). */
  readonly tracked?: boolean;
  /** The tables an earlier save of the session kept by its rule (table-keep.ts): whether they keep is the agent's now. */
  readonly keptBefore?: ReadonlySet<AnchorId>;
  /** Those of this turn's saves: their keep goes back with the change it was written with, not by a line (looks.ts). */
  readonly keptNow?: ReadonlySet<AnchorId>;
  /** The looks this save changes on a line of styles.md, by a line's own field (looks.ts movedLooks). */
  readonly movedLooks?: ReadonlySet<string>;
}

export const isBody = (path: string): boolean => path === "body.md" || path.startsWith("body/");
export const groupOf = (path: string): string => (isBody(path) ? "body" : path);

const blocksBy = keptWith<readonly ProjectedBlock[]>();
/** The blocks of a folder's base in the parts it was put together of, each a list of its own in every rendering that has it. */
export const blocksIn = (base: FolderBase): readonly (readonly ProjectedBlock[])[] =>
  partsOf(base.blocks).map((part) => blocksBy(part, [], () => [...part.values()].map((b) => b.block)));

type Lines = ReadonlyMap<string, readonly FolderLine[]>;
/** Whether a file's lines are the very ones the base has: the agent wrote nothing in it. */
export const asItWas = (view: BaseView, path: string, lines: readonly FolderLine[] | undefined): boolean =>
  lines !== undefined && view.own.get(path)?.lines === lines;

/** The lines of the files the agent wrote in. */
const linesTouched = (view: BaseView, now: Lines): FolderLine[] =>
  [...now].flatMap(([path, lines]) => (asItWas(view, path, lines) ? [] : lines));

/**
 * What is read of a file's lines and of their blocks, kept by them where they are the base's own; read anew of any other.
 * `by`: what else it reads, as in keptWith.
 */
export function readOfFile<T>(): (view: BaseView, path: string, lines: readonly FolderLine[], by: readonly unknown[], read: () => T) => T {
  const kept = keptWith<T>();
  return (view, path, lines, by, read) => {
    const own = view.own.get(path);
    return own?.lines === lines ? kept(own, by, read) : read();
  };
}

/** The base's lines whose anchors no line of the agent's has, in order. */
export function linesGone(view: BaseView, now: Lines): BaseEntry[] {
  const held = new Set<string>(linesTouched(view, now).flatMap((l) => (l.kind === "attach" ? [] : [l.anchor])));
  return [...view.own].flatMap(([path, { lines }]) =>
    now.get(path) === lines
      ? []
      : lines.flatMap((l) => (l.kind === "attach" || l.anchor === "new" || held.has(l.anchor) ? [] : (view.entries.get(l.anchor) ?? []))),
  );
}

const BOOKMARK_FIELD = /⟦field (REF|PAGEREF)\b/u;
const refersBy = keptWith<boolean>();

const refersToBookmarks = (blocks: readonly ProjectedBlock[]): boolean =>
  refersBy(blocks, [], () =>
    blocks.some(
      (b) =>
        "text" in b &&
        (BOOKMARK_FIELD.test(b.text) || b.inline.some((t) => t.t === "link" && t.target.startsWith("#"))),
    ),
  );

export const baseView = (base: FolderBase): BaseView => viewBy(base, [], () => viewOfBase(base));
const viewBy = keptWith<BaseView>();

/** The lines of a file of the base, each with its block: the very object it was where both are. */
interface OwnFile {
  readonly lines: readonly FolderLine[];
  /** The blocks of the part of the base they stand in. */
  readonly blocks: ReadonlyMap<AnchorId, FolderBaseBlock> | undefined;
  readonly entries: ReadonlyMap<AnchorId, BaseEntry>;
  readonly attach: readonly AttachEntry[];
}
/** By the blocks: the lines are remembered with their file's text, which outlives a document. */
const ownBy = keptWith<OwnFile>();

/** `first`: how many lines of its sequence stand in the files before it. */
function ownFile(blocks: ReadonlyMap<AnchorId, FolderBaseBlock> | undefined, lines: readonly FolderLine[], group: string, first: number): OwnFile {
  const entries = new Map<AnchorId, BaseEntry>();
  const attach: AttachEntry[] = [];
  for (const line of lines) {
    if (line.kind === "attach") {
      attach.push({ owner: line.owner, raw: line.raw, at: line.at });
      continue;
    }
    const held = line.anchor === "new" ? undefined : blocks?.get(line.anchor);
    if (line.anchor === "new" || held === undefined) continue;
    entries.set(line.anchor, { anchor: line.anchor, line, block: held.block, cells: held.cells, group, order: first + entries.size });
  }
  return { lines, blocks, entries, attach };
}

function viewOfBase(base: FolderBase): BaseView {
  const own = new Map<string, OwnFile>();
  const groups = new Map<string, BaseEntry[]>();
  const attach = new Map<string, AttachEntry[]>();
  const files = new Map<string, FolderFile[]>();
  const readOnly = new Map<string, readonly FolderLine[]>();
  const parts = partsOf(base.blocks);
  for (const f of base.files) {
    const lines = readFolderFile(f, f.text).lines;
    if (!f.editable) {
      readOnly.set(f.path, lines);
      continue;
    }
    const group = groupOf(f.path);
    files.set(group, [...(files.get(group) ?? []), f]);
    const seq = groups.get(group) ?? [];
    const under = attach.get(group) ?? [];
    // The blocks of a file's lines stand in one part of the base's.
    const first = lines.find((l) => l.kind !== "attach" && l.anchor !== "new");
    const part = parts.find((p) => first?.kind !== "attach" && p.has(first?.anchor as AnchorId));
    const file = ownBy(part ?? lines, [group, seq.length, lines], () => ownFile(part, lines, group, seq.length));
    for (const e of file.entries.values()) seq.push(e);
    for (const a of file.attach) under.push(a);
    own.set(f.path, file);
    groups.set(group, seq);
    attach.set(group, under);
  }
  const blocks = blocksIn(base);
  const census = censusOf(blocks);
  return {
    base,
    entries: joined([...own.values()].map((f) => f.entries)),
    own,
    groups,
    attach,
    files,
    readOnly,
    defaults: markerDefaults(census),
    cellDefaults: markerDefaults(census, true),
    moveSafe: !blocks.some(refersToBookmarks),
  };
}
