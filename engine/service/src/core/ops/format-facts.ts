// A block's formatting as a format receipt names it (FormatFacts): its paragraph's own style (in a cell too, where the
// projection shows the table's), its list as the projection shows it, the runs of the spans a run format named, each
// with the marks it shows and its character style's name, and for a paragraph format its spacing as the style and its
// own properties give it.
import type { DocState, FormatFacts, FormattedRun, ParaFacts } from "@agentic-office/contracts";
import type { AnchorId } from "@agentic-office/types";
import { AnchorMapMismatch, bindAnchors } from "../anchors/bind.ts";
import { viewOf } from "../projection/view.ts";
import {
  borderOf,
  displayName,
  edgeOf,
  marksOf,
  mergePara,
  paragraphStyleName,
  readRunProps,
  styleParaProps,
  type ParaProps,
} from "../styles/index.ts";
import { child, type Named, type WDoc, type WPara } from "../wml/index.ts";
import { layoutOf } from "./layout.ts";

export interface Span {
  readonly from: number;
  readonly to: number;
}

/** The text block `anchor` names in `state`, with its document model and story elements, or null. */
function located(state: DocState, anchor: AnchorId) {
  let bound;
  try {
    bound = bindAnchors(viewOf(state.doc), state.anchors);
  } catch (error) {
    if (error instanceof AnchorMapMismatch) return null;
    throw error;
  }
  const at = bound.at.get(anchor);
  const story = at === undefined ? undefined : bound.stories[at.story];
  const b = at === undefined ? undefined : story?.story.blocks[at.block];
  if (b === undefined || b.body.k !== "text" || b.source.k !== "p") return null;
  const wdoc = bound.view.wdoc;
  const n = wdoc.stories.find((s) => s.part === story?.story.part)?.named;
  return { body: b.body, para: b.source.para, wdoc, n };
}

/** The runs of the spans, adjacent ones with the same marks and character style joined. */
function runsOf(wdoc: WDoc, n: Named, para: WPara, spans: readonly Span[]): FormattedRun[] {
  const layout = layoutOf(para, wdoc, (el) => n.name[el] === "w:t");
  const runs: FormattedRun[] = [];
  for (const s of layout?.segments ?? []) {
    if (s.k !== "text" && s.k !== "char") continue;
    for (const span of spans) {
      const from = Math.max(span.from, s.from);
      const to = Math.min(span.to, s.to);
      if (to <= from) continue;
      const rStyle = readRunProps(n, child(n, s.leaf.run, "w:rPr")).rStyle;
      const run: FormattedRun = {
        text: (layout?.text ?? "").slice(from, to),
        marks: marksOf(s.leaf.props),
        characterStyle: rStyle === null ? null : displayName(wdoc.sheet, rStyle, rStyle),
      };
      const last = runs.at(-1);
      const joins =
        last !== undefined &&
        last.characterStyle === run.characterStyle &&
        last.marks.join() === run.marks.join();
      if (joins) runs[runs.length - 1] = { ...last, text: last.text + run.text };
      else runs.push(run);
    }
  }
  return runs;
}

const JC: Readonly<Record<string, string>> = { both: "justify", start: "left", end: "right" };
const rounded = (v: number): number => Math.round(v * 100) / 100;

/** A border kind as a receipt says it. */
const BORDER_WORDS: Readonly<Record<string, string>> = {
  box: "box",
  top: "line above",
  bottom: "line below",
  left: "bar at left",
  other: "other sides",
};

/** "box in 2F5496", "line above": the border a paragraph draws; null for none. */
function borderWords(p: ParaProps): string | null {
  const b = borderOf(p);
  const words = BORDER_WORDS[b.sides];
  if (words === undefined) return null;
  return b.color === "AUTO" ? words : `${words} in ${b.color}`;
}

/** Paragraph properties as a receipt says them: points, lines, the alignment a reader sees, a border and a fill. */
export function paraFacts(p: ParaProps): ParaFacts {
  const line = p.line ?? 240;
  const border = borderWords(p);
  const lineSpacing =
    p.lineRule === "exact"
      ? `exactly ${rounded(line / 20)} pt`
      : p.lineRule === "atLeast"
        ? `at least ${rounded(line / 20)} pt`
        : `${rounded(line / 240)} ${line === 240 ? "line" : "lines"}`;
  return {
    spaceBefore: rounded((p.before ?? 0) / 20),
    spaceAfter: rounded((p.after ?? 0) / 20),
    lineSpacing,
    keepWithNext: p.keepNext === true,
    align: JC[edgeOf(p.align ?? "left", p.bidi)] ?? edgeOf(p.align ?? "left", p.bidi),
    ...(border === null ? {} : { border }),
    ...(p.fill === undefined || p.fill === "none" ? {} : { shade: p.fill }),
    ...(p.pageBreak === true ? { pageBreak: true as const } : {}),
    ...(p.keepLines === true ? { keepLines: true as const } : {}),
  };
}

/**
 * The facts of the block `anchor` names in `state`, or null when the state does not show it as text. `paragraph`:
 * with its spacing.
 */
export function formatFactsOf(
  state: DocState,
  anchor: AnchorId,
  spans: readonly Span[],
  paragraph = false,
): FormatFacts | null {
  const at = located(state, anchor);
  if (at === null) return null;
  const list = at.body.list;
  const runs =
    at.n === undefined || spans.length === 0 ? [] : runsOf(at.wdoc, at.n, at.para, spans);
  const own = mergePara(styleParaProps(at.wdoc.sheet, at.para.styleId), at.para.para);
  return {
    style: paragraphStyleName(at.wdoc.sheet, at.para.styleId),
    list: list === null ? null : { ...list },
    runs,
    ...(paragraph ? { paragraph: paraFacts(own) } : {}),
  };
}
