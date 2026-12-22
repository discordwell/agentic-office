// The runs of new text in a paragraph (paragraph.ts): the look of the text it replaces or stands beside, or of the
// paragraph's mark where there is none, with the marks the agent gave its pieces.
import type { TurnStamp } from "@agentic-office/types";
import type { CharSeg, Segment, TextSeg } from "../../ops/layout.ts";
import type { Region } from "../../ops/diff.ts";
import { withCopies } from "../../ops/field-copy.ts";
import { formatFor } from "../../ops/marked.ts";
import { readRevision } from "../read/shape.ts";
import { nextRunProps, withFormat } from "./format.ts";
import type { RevisionIds } from "./ids.ts";
import { copiedRunProps, markItems } from "./new-look.ts";
import type { ParagraphEdit } from "./paragraph.ts";
import { pieceProps } from "./split-formats.ts";
import { insertedControl, newRun, type W } from "./xml.ts";

export const shown = (s: Segment): s is TextSeg | CharSeg => s.k === "text" || s.k === "char";

/** Whether a region's new text goes in among the words of run `run`: in place of some of them, or between two. */
function among(e: ParagraphEdit, r: Region, run: number): boolean {
  const of = e.layout.segments.filter((s): s is TextSeg | CharSeg => shown(s) && s.leaf.run === run);
  return r.from < r.to
    ? of.some((s) => s.from < r.to && s.to > r.from)
    : of.some((s) => s.from < r.from) && of.some((s) => s.to > r.from);
}

/**
 * The runs of a region's new text: one with the copied properties, or one per piece the agent marked. Text typed among
 * words under another author's pending format change is under it too, so a reject takes that look off the whole phrase:
 * tracked, under an id of its own, as these words can go again.
 */
export function newRuns(
  e: ParagraphEdit,
  w: W,
  r: Region,
  source: number | undefined,
  ids: RevisionIds,
  stamp: TurnStamp,
): string {
  const wrap = (inner: string): string =>
    inner === "" ? "" : `<${w.el("rPr")}>${inner}</${w.el("rPr")}>`;
  const mark = source === undefined ? markItems(e.n, e.para.at) : null;
  const under = (change: number): boolean =>
    source !== undefined &&
    among(e, r, source) &&
    !e.own(readRevision(e.n, change, "format"));
  const plain = copiedRunProps(e.n, source);
  const rPr =
    mark === null ? copiedRunProps(e.n, source, under) : wrap(mark.map((x) => x.xml).join(""));
  const piece = (props: string): string =>
    e.direct === true ? props : pieceProps(props, () => ids.unrecorded());
  const run = (props: string, text: string): string =>
    withCopies(text, e.copies, (words) => newRun(w, piece(props), words), insertedControl(w, ids, stamp));
  if (r.runs === undefined) return run(rPr, r.text);
  const next = e.layout.segments.find((s): s is TextSeg | CharSeg => shown(s) && s.to > r.to)?.leaf.run;
  return r.runs
    .map((part) => {
      if (part.marks === null) return run(rPr, part.text);
      if (mark !== null)
        return run(wrap(withFormat(w, mark, formatFor(part.marks, {}))), part.text);
      const like = part.side === "after" ? (next ?? source) : source;
      const have = e.layout.segments.find((s): s is TextSeg | CharSeg => shown(s) && s.leaf.run === like);
      const format = formatFor(part.marks, have?.leaf.props ?? {});
      const look = wrap(nextRunProps(e.n, like ?? e.para.at, format));
      return run(like === source && look === plain ? rPr : look, part.text);
    })
    .join("");
}
