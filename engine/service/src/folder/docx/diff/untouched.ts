// The places of a folder the agent left as they were laid out: a line that stands there still with the same words, the
// same lines under it, the same line above and below it, and no line gone past it. A table is one place: a line of it
// that changed, came, went or moved touches all of it, since a merge is read off the lines beside it. A place nobody
// touched asks for nothing, so a change the diff reads there is a misreading of its own, and none is written
// (askedOnly); what a save changes there all the same refuses it (session/unasked.ts).
import type { FolderBase, FolderChange, LineAt } from "@agentic-office/contracts/folder";
import { remembering } from "@agentic-office/contracts/marks";
import type { AnchorId, DocOp } from "@agentic-office/types";
import { END_LINE } from "../parse/line.ts";
import { groupOf } from "./base.ts";
import { normalizedText } from "./read.ts";
import { STYLES_FILE } from "./styles.ts";

export interface Untouched {
  /** The blocks of such places: those with a line of their own, and what a row's cells hold. */
  readonly blocks: ReadonlySet<AnchorId>;
  /** The agent's lines there. */
  readonly lines: ReadonlyMap<AnchorId, LineAt>;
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

/** The outermost table a block is in, by its anchor; the block itself where it is in none. */
function placesOf(base: FolderBase): (anchor: AnchorId) => AnchorId {
  const up = new Map<AnchorId, AnchorId>();
  for (const [a, { block }] of base.blocks) {
    if (block.kind !== "row") continue;
    up.set(a, block.table);
    for (const c of block.cells.flat()) up.set(c, a);
  }
  return (anchor) => {
    let at = anchor;
    for (let k = up.size; k > 0 && up.has(at); k--) at = up.get(at) ?? at;
    return at;
  };
}

/** `now`: the folder's files as the agent left them, by path. */
export function untouched(base: FolderBase, now: Files): Untouched {
  const placeOf = placesOf(base);
  const groups = new Map<string, { readonly was: Laid[]; readonly has: Laid[] }>();
  for (const f of base.files) {
    if (!f.editable) continue;
    const g = groups.get(groupOf(f.path)) ?? { was: [], has: [] };
    g.was.push(...laidIn(f.path, f.text));
    g.has.push(...laidIn(f.path, now.get(f.path) ?? ""));
    groups.set(groupOf(f.path), g);
  }
  const shown = new Map<AnchorId, LineAt>();
  const touched = new Set<AnchorId>();
  for (const { was, has } of groups.values()) {
    const at = Map.groupBy(has.keys(), (k) => has[k]?.anchor ?? null);
    const stands = was.map((l) => (l.anchor === null ? -1 : (at.get(l.anchor)?.[0] ?? -1)));
    const inPlace = unpassed(stands);
    was.forEach((l, k) => {
      if (l.anchor === null) return;
      const i = stands[k] ?? -1;
      const now = has[i];
      const once = at.get(l.anchor)?.length === 1 && inPlace[k] === true;
      const beside = same(was[k - 1], has[i - 1]) && same(was[k + 1], has[i + 1]);
      if (now?.text === l.text && once && beside) shown.set(l.anchor, now.at);
      else touched.add(placeOf(l.anchor));
    });
  }
  const stays = (a: AnchorId): boolean => shown.has(placeOf(a)) && !touched.has(placeOf(a));
  return {
    blocks: new Set([...base.blocks.keys()].filter(stays)),
    lines: new Map([...shown].filter(([a]) => stays(a))),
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
  { blocks, lines }: Untouched,
  dropped: boolean,
): (changes: readonly FolderChange[]) => readonly FolderChange[] {
  const standing = new Set([...lines.values()].map(lineKey));
  const stray = (c: FolderChange): boolean => {
    if (c.c === "inserted") return false;
    if (c.c === "deleted") return c.anchors.every((a) => blocks.has(a));
    const anchor = "table" in c ? c.table : c.anchor;
    if (!blocks.has(anchor) || c.at.file === STYLES_FILE || !standing.has(lineKey(c.at))) return false;
    if (c.c === "text") return !dropped;
    return c.c !== "format" || !c.ops.every((op) => byRule(base, op));
  };
  return (changes) => (changes.some(stray) ? changes.filter((c) => !stray(c)) : changes);
}
