// project: one window of one story. A window holds whole ordinals, so a row never leaves its cells behind, and
// ends at its limit, its budget, or the end of what it reads; its footer gives the call that reads on.
import type {
  DocState,
  ProjectedBlock,
  Projection,
  ProjectionFooter,
  ProjectionHeader,
  ReadInput,
  ReadWindow,
  ViewContext,
} from "@agentic-office/contracts";
import { blockLines, headerLines } from "@agentic-office/contracts/view";
import { atOnce, type Steps } from "@agentic-office/contracts/turns";
import type { AnchorId } from "@agentic-office/types";
import { bindAnchors, type BoundDoc, type BoundStory } from "../anchors/bind.ts";
import { showsMarks } from "../marks/index.ts";
import { projectedBlock } from "./blocks.ts";
import { viewParts } from "./policy.ts";
import { viewOf } from "./view.ts";

/** doc.read's default limit: a next call leaves limit out when the window used it. */
export const DEFAULT_LIMIT = 60;
/** What the first and END lines take, at most, besides the header lines. */
const FRAME_CHARS = 400;

export function headerOf(view: ViewContext): ProjectionHeader {
  return {
    doc: view.name,
    file: view.file,
    draft: view.draft,
    mode: view.mode,
    editAuthor: view.viewer.author,
    changedSinceBase: view.changedSinceBase,
  };
}

/** Where an anchor is, or a RangeError: the session resolves every anchor before it calls the core. */
export function locate(
  bound: BoundDoc,
  anchor: AnchorId,
): { readonly story: BoundStory; readonly block: number } {
  const at = bound.at.get(anchor);
  const story = at === undefined ? undefined : bound.stories[at.story];
  if (at === undefined || story === undefined)
    throw new RangeError(`anchor ${anchor} is not in this draft`);
  return { story, block: at.block };
}

/** The index just past a heading's section: the next heading, outside every table, of its level or higher. */
export function sectionEnd(story: BoundStory, heading: number): number {
  const blocks = story.story.blocks;
  const own = blocks[heading];
  const level = own?.body.k === "text" ? (own.body.headingLevel ?? 9) : 9;
  for (let i = heading + 1; i < blocks.length; i++) {
    const b = blocks[i];
    if (
      b?.body.k === "text" &&
      b.body.cell === null &&
      b.body.headingLevel !== null &&
      b.body.headingLevel <= level
    )
      return i;
  }
  return blocks.length;
}

/** The first index of the ordinal group that holds block i. */
function groupStart(story: BoundStory, i: number, floor: number): number {
  const blocks = story.story.blocks;
  const ordinal = blocks[i]?.ordinal;
  let at = i;
  while (at > floor && blocks[at - 1]?.ordinal === ordinal) at--;
  return at;
}

function groupEnd(story: BoundStory, i: number, ceiling: number): number {
  const blocks = story.story.blocks;
  const ordinal = blocks[i]?.ordinal;
  let at = i + 1;
  while (at < ceiling && blocks[at]?.ordinal === ordinal) at++;
  return at;
}

interface Range {
  readonly story: BoundStory;
  readonly from: number;
  readonly to: number;
}

/** A window that starts at a row: its table and the header rows before it, which the read prints first. */
function contextOf(
  story: BoundStory,
  from: number,
  project: (i: number) => ProjectedBlock,
): ProjectedBlock[] {
  const first = story.story.blocks[from]?.body;
  if (first?.k !== "row") return [];
  const out = [project(first.table)];
  for (let i = first.table + 1; i < from;) {
    const row = story.story.blocks[i]?.body;
    if (row?.k !== "row" || row.table !== first.table || !row.header) break;
    const end = groupEnd(story, i, from);
    for (; i < end; i++) if (story.story.blocks[i]?.kind !== "cell") out.push(project(i));
  }
  return out;
}

function rangeOf(bound: BoundDoc, w: ReadWindow): Range | null {
  if (w.section !== undefined) {
    const h = locate(bound, w.section);
    const to = sectionEnd(h.story, h.block);
    const from = w.from === undefined ? h.block : locate(bound, w.from).block;
    return { story: h.story, from: groupStart(h.story, Math.min(from, to), h.block), to };
  }
  if (w.from !== undefined) {
    const f = locate(bound, w.from);
    return {
      story: f.story,
      from: groupStart(f.story, f.block, 0),
      to: f.story.story.blocks.length,
    };
  }
  const story = bound.stories.find((s) => s.story.scope === w.scope);
  return story === undefined ? null : { story, from: 0, to: story.story.blocks.length };
}

function nextInput(w: ReadWindow, story: BoundStory, at: number): ReadInput {
  const from = story.anchors[at] ?? "";
  return {
    ...(w.section === undefined ? {} : { section: w.section }),
    from,
    ...(story.story.scope === "body" ? {} : { scope: story.story.scope }),
    ...(w.limit === DEFAULT_LIMIT ? {} : { limit: w.limit }),
    ...(w.grid === true ? { grid: true } : {}),
  };
}

export const project = (state: DocState, window: ReadWindow, view: ViewContext): Projection => atOnce(projectSteps(state, window, view));

/** As project, in steps. */
export function* projectSteps(state: DocState, window: ReadWindow, view: ViewContext): Steps<Projection> {
  const bound = bindAnchors(viewOf(state.doc), state.anchors);
  const header = headerOf(view);
  const range = rangeOf(bound, window);
  const grid = window.grid === true ? { grid: true } : {};
  if (range === null || range.from >= range.to) {
    const total = range?.story.story.total ?? 0;
    return { header, blocks: [], footer: { complete: true, first: 0, last: 0, total }, ...grid };
  }
  const { story, to } = range;
  const wdoc = bound.view.wdoc;
  const parts = viewParts(view);
  const marks = showsMarks(view);
  const one = (i: number): ProjectedBlock =>
    projectedBlock(story, i, wdoc, view.viewer, parts, marks);
  const context = contextOf(story, range.from, one);
  const unbounded = window.budgetChars >= Number.MAX_SAFE_INTEGER;
  let budget = unbounded
    ? 0
    : window.budgetChars -
    FRAME_CHARS -
    headerLines(header).join("\n").length -
    blockLines(context, window.grid === true).join("\n").length;
  const blocks: ProjectedBlock[] = [];
  let at = range.from;
  let groups = 0;
  while (at < to && groups < Math.max(1, window.limit)) {
    yield;
    const end = groupEnd(story, at, to);
    const group: ProjectedBlock[] = [];
    // A cell is named by its row's grid, so a window holds no block of its own for it.
    for (let i = at; i < end; i++) if (story.story.blocks[i]?.kind !== "cell") group.push(one(i));
    const cost = unbounded ? 0 : blockLines(group, window.grid === true).join("\n").length + 1;
    if (groups > 0 && cost > budget) break;
    budget -= cost;
    blocks.push(...group);
    groups++;
    at = end;
  }
  const first = blocks[0]?.ordinal ?? 0;
  const last = blocks.at(-1)?.ordinal ?? 0;
  const total = story.story.total;
  const footer: ProjectionFooter =
    at >= to
      ? { complete: true, first, last, total }
      : { complete: false, first, last, total, next: nextInput(window, story, at) };
  const shows = story.story.shows === undefined ? {} : { shows: story.story.shows };
  return {
    header,
    blocks,
    footer,
    ...grid,
    ...(context.length === 0 ? {} : { context }),
    ...shows,
  };
}
