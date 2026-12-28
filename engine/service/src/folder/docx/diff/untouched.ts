// The places of a folder the agent left as they were laid out: a line that stands there still with the same words, the
// same lines under it, the same line above and below it, and no line gone past it. A table is one place: a line of it
// that changed, came, went or moved touches all of it, since a merge is read off the lines beside it. A place nobody
// touched asks for nothing, so a change the diff reads there is a misreading of its own, and none is written
// (askedOnly); what a save changes there all the same refuses it (session/unasked.ts).
import type { FolderBase, FolderChange, FolderFile, LineAt } from "@agentic-office/contracts/folder";
import { remembering } from "@agentic-office/contracts/marks";
import type { AnchorId, DocOp } from "@agentic-office/types";
import { END_LINE } from "../parse/line.ts";
import { joined, keptWith } from "../../../core/kept.ts";
import { blocksIn, groupOf } from "./base.ts";
import { normalizedText } from "./read.ts";
import { STYLES_FILE } from "./styles.ts";

export interface Untouched {
  /** Whether a block is of such a place: one with a line of its own, or what a row's cells hold. */
  readonly has: (block: AnchorId) => boolean;
  /** The agent's line of such a block, where it has one of its own. */
  readonly line: (block: AnchorId) => LineAt | undefined;
}

type Files = ReadonlyMap<string, string>;
/** An anchored line with its `more` and ↳ lines, or a line with no anchor. */
interface Laid {
  readonly anchor: AnchorId | null;
  readonly at: LineAt;
  text: string;
}

const ANCHORED = /^\s*\{([0-9a-z]{6})\}(\+?)/u;

const LAID = remembering(() => new Map<string, readonly Laid[]>());

/** A file's lines. The body's last line holds no block, and is read on its own (diff/sections.ts). */
function laidIn(path: string, text: string): readonly Laid[] {
  const of = LAID(text);
  const laid = of.get(path) ?? laidAnew(path, text);
  of.set(path, laid);
  return laid;
}

function laidAnew(path: string, text: string): Laid[] {
  const out: Laid[] = [];
  normalizedText(text)
    .split("\n")
    .forEach((line, k) => {
      if (line.trim() === "" || line.endsWith(END_LINE)) return;
      const last = out.at(-1);
      const at = ANCHORED.exec(line);
      const goesOn = at === null ? /^\s*↳/u.test(line) : at[2] === "+";
      if (goesOn && last !== undefined) last.text += `\n${line}`;
      else out.push({ anchor: (at?.[1] as AnchorId | undefined) ?? null, at: { file: path, line: k + 1 }, text: line });
    });
  return out;
}

/** Lines in a row of a file: one, or all of a file the agent left as it was. */
interface Stretch {
  readonly first: Laid;
  readonly last: Laid;
  /** What tells it among the others: its line's anchor, or its file's path; null for a line with none. */
  readonly id: string | null;
  readonly text: string;
  /** Where such a file's lines stand, by their anchors. */
  readonly file: ReadonlyMap<AnchorId, LineAt> | null;
}
const lineAlone = (l: Laid): Stretch => ({ first: l, last: l, id: l.anchor, text: l.text, file: null });

const filed = keptWith<Stretch | null>();
/** A file's lines as one stretch; null where it has none, one has no anchor, or an anchor stands on two. */
const asOne = (f: FolderFile): Stretch | null =>
  filed(f, [], () => {
    const laid = laidIn(f.path, f.text);
    const [first, last] = [laid[0], laid.at(-1)];
    const file = new Map(laid.flatMap((l) => (l.anchor === null ? [] : [[l.anchor, l.at] as const])));
    return first === undefined || last === undefined || file.size < laid.length ? null : { first, last, id: `file ${f.path}`, text: "", file };
  });

/** The same line, by its anchor, or by its words where it has none; or none on either side. */
const same = (a: Laid | undefined, b: Laid | undefined): boolean =>
  a?.anchor === b?.anchor && ((a?.anchor ?? null) !== null || a?.text === b?.text);

/**
 * Of places in a row, each given by where it stands now (-1: gone), whether none that stood on one side of it stands on
 * the other: of two runs that changed places, either is the one that moved.
 */
function unpassed(now: readonly number[]): boolean[] {
  const least: number[] = [];
  let after = Number.POSITIVE_INFINITY;
  for (let k = now.length - 1; k >= 0; k--) {
    least[k] = after;
    if ((now[k] ?? -1) >= 0) after = Math.min(after, now[k] ?? after);
  }
  let before = -1;
  return now.map((at, k) => {
    const stays = at > before && at < (least[k] ?? 0);
    before = Math.max(before, at);
    return stays;
  });
}

const upBy = keptWith<ReadonlyMap<AnchorId, AnchorId>>();
/** The outermost table a block is in, by its anchor; the block itself where it is in none. */
function placesOf(base: FolderBase): (anchor: AnchorId) => AnchorId {
  const up = joined(
    blocksIn(base).map((blocks) =>
      upBy(blocks, [], () => new Map(blocks.flatMap((b) => (b.kind === "row" ? [[b.anchor, b.table] as const, ...b.cells.flat().map((c) => [c, b.anchor] as const)] : [])))),
    ),
  );
  return (anchor) => {
    let at = anchor;
    for (let k = up.size; k > 0 && up.has(at); k--) at = up.get(at) ?? at;
    return at;
  };
}

/** The base's lines of a sequence's files and the agent's, a file the agent left as it was as one stretch. */
function stretchesOf(files: readonly FolderFile[], now: Files): { readonly was: Stretch[]; readonly has: Stretch[] } {
  const left = files.map((f) => (now.get(f.path) === f.text ? asOne(f) : null));
  // A line written elsewhere with the anchor of one of its lines: then they are read line by line.
  const named = new Set(files.flatMap((f, k) => (left[k] === null ? laidIn(f.path, now.get(f.path) ?? "").flatMap((l) => l.anchor ?? []) : [])));
  const whole = left.map((s) => (s !== null && s.file !== null && ![...named].some((a) => s.file?.has(a)) ? s : null));
  const read = (textOf: (f: FolderFile) => string): Stretch[] => files.flatMap((f, k) => whole[k] ?? laidIn(f.path, textOf(f)).map(lineAlone));
  return { was: read((f) => f.text), has: read((f) => now.get(f.path) ?? "") };
}

/** `now`: the folder's files as the agent left them, by path. */
export function untouched(base: FolderBase, now: Files): Untouched {
  const placeOf = placesOf(base);
  const shown = new Map<AnchorId, LineAt>();
  const files: ReadonlyMap<AnchorId, LineAt>[] = [];
  const touched = new Set<AnchorId>();
  for (const own of Map.groupBy(base.files.filter((f) => f.editable), (f) => groupOf(f.path)).values()) {
    const { was, has } = stretchesOf(own, now);
    const at = Map.groupBy(has.keys(), (k) => has[k]?.id ?? null);
    const stands = was.map((l) => (l.id === null ? -1 : (at.get(l.id)?.[0] ?? -1)));
    const inPlace = unpassed(stands);
    was.forEach((l, k) => {
      if (l.id === null) return;
      const i = stands[k] ?? -1;
      const now = has[i];
      const once = at.get(l.id)?.length === 1 && inPlace[k] === true;
      const [above, below] = [same(was[k - 1]?.last, has[i - 1]?.last), same(was[k + 1]?.first, has[i + 1]?.first)];
      if (l.file !== null) {
        files.push(l.file);
        // Its lines but the first and the last have those beside them that they had.
        if (!once) for (const a of l.file.keys()) touched.add(placeOf(a));
        if (!above) touched.add(placeOf(l.first.anchor as AnchorId));
        if (!below) touched.add(placeOf(l.last.anchor as AnchorId));
      } else if (now?.text === l.text && once && above && below) shown.set(l.first.anchor as AnchorId, now.first.at);
      else touched.add(placeOf(l.first.anchor as AnchorId));
    });
  }
  const stand = joined([...files, shown]);
  const stays = (a: AnchorId): boolean => stand.has(placeOf(a)) && !touched.has(placeOf(a));
  return {
    has: (a) => base.blocks.has(a) && stays(a),
    line: (a) => (stays(a) ? stand.get(a) : undefined),
  };
}

const lineKey = (at: LineAt): string => `${at.file}:${at.line}`;

/**
 * What a save writes by a rule of its own on a line nobody touched: a caption kept with its table (captions.ts), the
 * bookmark on a heading that a link typed elsewhere leads to (heading-links.ts), and the header or footer a section
 * keeps as its own after a new break before it (section-plan.ts).
 */
function byRule(base: FolderBase, op: DocOp): boolean {
  if (op.op === "add_bookmark" || op.op === "set_section") return true;
  return op.op === "set_paragraph" && op.keepWithNext === true && base.captions?.includes(op.anchor) === true;
}

/**
 * The changes less those the diff read where nobody touched a line. A line that holds the mark of a note whose own line
 * was taken out of notes.md is asked for there (new-notes.ts), and a style's look on the style's line of styles.md.
 */
export function askedOnly(
  base: FolderBase,
  now: Files,
  { has, line }: Untouched,
  dropped: boolean,
): (changes: readonly FolderChange[]) => readonly FolderChange[] {
  // The line the change is told on stands there still: it is that of a block in a place nobody touched.
  const standing = (at: LineAt): boolean => {
    const own = laidIn(at.file, now.get(at.file) ?? "").find((l) => l.at.line === at.line)?.anchor ?? null;
    const stands = own === null ? undefined : line(own);
    return stands !== undefined && lineKey(stands) === lineKey(at);
  };
  const stray = (c: FolderChange): boolean => {
    if (c.c === "inserted") return false;
    if (c.c === "deleted") return c.anchors.every(has);
    const anchor = "table" in c ? c.table : c.anchor;
    if (!has(anchor) || c.at.file === STYLES_FILE || !standing(c.at)) return false;
    if (c.c === "text") return !dropped;
    return c.c !== "format" || !c.ops.every((op) => byRule(base, op));
  };
  return (changes) => (changes.some(stray) ? changes.filter((c) => !stray(c)) : changes);
}
