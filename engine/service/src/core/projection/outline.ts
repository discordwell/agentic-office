// outline: the body's headings to a depth, each with its size and other people's pending changes, the construct
// counts, the stories and what may be edited, and the turn. Headings past the budget are left for the next call,
// which the footer gives.
import { fillable, slotsOf } from "../constructs/slots.ts";
import type {
  DocOutline,
  DocState,
  OutlineInput,
  TurnLedger,
  ViewContext,
} from "@agentic-office/contracts";
import { lineText } from "@agentic-office/contracts/marks";
import { headingLine } from "@agentic-office/contracts/view";
import { atOnce, type Steps } from "@agentic-office/contracts/turns";
import type { AnchorId } from "@agentic-office/types";
import { bindAnchors, type BoundStory } from "../anchors/bind.ts";
import { showsMarks, styleMarksOf } from "../marks/index.ts";
import type { StyleSheet } from "../styles/index.ts";
import { constructCounts } from "./counts.ts";
import type { ViewBlock } from "./model.ts";
import { editabilityOf, storyPart, viewParts } from "./policy.ts";
import type { RawPending } from "./present.ts";
import { headerOf, locate, sectionEnd } from "./project.ts";
import { viewSteps } from "./view.ts";

/** doc.outline's default depth. */
export const DEFAULT_DEPTH = 2;
/** About the most a result holds (ReadInput.limit). */
export const RESULT_CHARS = 16_000;

export interface OutlineOptions {
  readonly depth?: number;
  /** List onward from this heading. */
  readonly from?: AnchorId;
  readonly budgetChars?: number;
}

type Heading = DocOutline["headings"][number];

/** A block's pending changes as the outline counts them: a text block's, and the rows a row lists as left out. */
function counted(b: ViewBlock | undefined): readonly RawPending[] {
  if (b?.body.k === "text") return b.body.pending;
  if (b?.body.k !== "row") return [];
  return [...b.body.deletedBefore, ...b.body.deletedAfter].flatMap((r) => [r.deletion, ...r.holds]);
}

function pendingByOthers(story: BoundStory, from: number, to: number, author: string): number {
  let n = 0;
  for (let i = from; i < to; i++)
    n += counted(story.story.blocks[i]).filter((p) => p.author !== author).length;
  return n;
}

/** `sheet`: the document's styles when the line shows marks, else null. */
function headingsOf(
  story: BoundStory,
  author: string,
  sheet: StyleSheet | null,
): { heading: Heading; at: number }[] {
  const out: { heading: Heading; at: number }[] = [];
  const blocks = story.story.blocks;
  for (const [i, b] of blocks.entries()) {
    if (b.body.k !== "text" || b.body.cell !== null || b.body.headingLevel === null) continue;
    const end = sectionEnd(story, i);
    const lastOrdinal = blocks[end - 1]?.ordinal ?? b.ordinal;
    const para = b.source.k === "p" ? b.source.para : null;
    const styleMarks = sheet === null ? undefined : styleMarksOf(sheet, para);
    out.push({
      at: i,
      heading: {
        anchor: story.anchors[i] ?? ("" as AnchorId),
        level: b.body.headingLevel,
        label: b.body.list?.label ?? null,
        text: b.body.text,
        ...(styleMarks === undefined
          ? {}
          : { marked: lineText({ text: b.body.text, inline: b.body.inline, styleMarks }) }),
        blocks: lastOrdinal - b.ordinal + 1,
        pendingByOthers: pendingByOthers(story, i, end, author),
      },
    });
  }
  return out;
}

function pendingTotals(
  stories: readonly BoundStory[],
  author: string,
): DocOutline["pendingRevisions"] {
  let yours = 0;
  let others = 0;
  for (const s of stories)
    for (const b of s.story.blocks)
      for (const p of counted(b)) {
        if (p.author === author) yours++;
        else others++;
      }
  return { yours, others };
}

export const outline = (state: DocState, view: ViewContext, turn: TurnLedger, opts: OutlineOptions = {}): DocOutline => atOnce(outlineSteps(state, view, turn, opts));

/** As outline, in steps. */
export function* outlineSteps(state: DocState, view: ViewContext, turn: TurnLedger, opts: OutlineOptions = {}): Steps<DocOutline> {
  const docView = yield* viewSteps(state.doc);
  yield;
  const bound = bindAnchors(docView, state.anchors);
  const body = bound.stories.find((s) => s.story.scope === "body");
  const author = view.viewer.author;
  const depth = opts.depth ?? DEFAULT_DEPTH;
  const sheet = showsMarks(view) ? docView.wdoc.sheet : null;
  const all = body === undefined ? [] : headingsOf(body, author, sheet);
  const fromAt = opts.from === undefined ? -1 : locate(bound, opts.from).block;
  yield;
  const first = all.findIndex((h) => h.at >= fromAt);
  const start = first === -1 ? all.length : first;
  const onward = all.slice(start).map((h) => h.heading);
  const deep = onward.filter((h) => h.level > depth);
  const listed = onward.filter((h) => h.level <= depth);
  let budget = (opts.budgetChars ?? RESULT_CHARS) - 2_000;
  let shown = 0;
  for (const h of listed) {
    budget -= headingLine(h).length + 1;
    if (budget < 0) break;
    shown++;
  }
  const cut = listed[shown];
  const footer: DocOutline["footer"] =
    cut === undefined
      ? { complete: true }
      : {
          complete: false,
          next: {
            from: cut.anchor,
            ...(opts.depth === undefined ? {} : { depth }),
          } satisfies OutlineInput,
        };
  const counts = constructCounts(docView, author);
  yield;
  return {
    header: headerOf(view),
    blocks: body?.story.total ?? 0,
    headings: listed.slice(0, shown),
    counts,
    replies: [...docView.wdoc.comments.values()].filter((c) => c.replyTo !== null).length,
    stories: docView.stories.map((s) => {
      const editable = editabilityOf(s.editable, s.scope, viewParts(view));
      const closed = !editable.edit && editable.why === "protected_part";
      return {
        scope: s.scope,
        blocks: s.total,
        editable,
        ...(s.shows === undefined ? {} : { shows: s.shows }),
        ...(closed ? { part: storyPart(s) } : {}),
      };
    }),
    pendingRevisions: pendingTotals(bound.stories, author),
    slots: fillable(slotsOf(bound)),
    protectedParts: view.policy.protectedParts(view.file),
    turn,
    notListed: deep.length + (listed.length - shown),
    footer,
    // The session fills these, one per listed heading: a SourceAnchor names the file version, which the core lacks.
    sources: [],
  };
}
