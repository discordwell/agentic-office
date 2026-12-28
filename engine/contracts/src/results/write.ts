// A refusal and a PDF's receipt as their reader has them: the outcome on the first line and again on the last, and under
// a tight budget never without the reason, an anchor, a displaced operation or the ledger line. Beside them the words a
// receipt shares: how a write is recorded, and one decision of a review.
import { TIMEOUTS, type CallRenderer, type ToolName, type Unknown } from "@agentic-office/tools";
import type { ChangeMode } from "@agentic-office/types";
import type { AskedChange, Refused } from "../receipt.ts";
import type { ReviewDecision } from "../ops.ts";
import type { PdfViewSwitches } from "../pdf/projection.ts";
import type { PdfApplied } from "../pdf/receipt.ts";
import { pdfAppliedLines } from "../pdf-view/receipt.ts";
import { FB_VIEW } from "../pdf-view/words.ts";
import { changedSinceLines, KIND_WORDS, turnLine } from "../view/lines.ts";
import { namedReasonLines } from "./reason.ts";
import { drop, fit, keep, type Line } from "./text.ts";

const COMMENT_OPS: ReadonlySet<AskedChange["kind"]> = new Set([
  "add_comment",
  "reply_comment",
  "resolve_comment",
  "delete_comment",
]);

/**
 * How a write's changes reached the document, on both layouts: comments are written; a review, which Word does not
 * track, is made directly, as the card counts it; any other write follows the mode. Only a tracked change has a name.
 */
export function writtenAs(
  kinds: readonly AskedChange["kind"][],
  mode: ChangeMode,
  author: string,
): string {
  const all = (test: (k: AskedChange["kind"]) => boolean): boolean =>
    kinds.length > 0 && kinds.every(test);
  if (all((k) => COMMENT_OPS.has(k))) return "written";
  return mode === "direct" || all((k) => k === "review_revisions" || COMMENT_OPS.has(k))
    ? "made directly"
    : `tracked as "${author}"`;
}

/** Each displaced operation with the person whose version won; both texts may be cut. */
function displacedLines(turn: Refused["turn"]): Line[] {
  return turn.displaced.flatMap((d) => [
    keep(
      `displaced: your op ${d.op} on {${d.anchor}}, by ${d.actor.author}'s change. Do not restore text a person replaced.`,
    ),
    drop(`  theirs: ${d.theirs}`, 3),
    drop(`  yours: ${d.yours}`, 3),
  ]);
}

/** One decision of a review: "accepted rev:12, insertion by Talia Ferro (and rev:13 with it)". */
export function decisionLine(d: ReviewDecision): string {
  const verb = d.choice === "accept" ? "accepted" : "rejected";
  const who = d.author === "" ? "no author" : d.author;
  const along = d.with.length === 0 ? "" : ` (and ${d.with.join(", ")} with it)`;
  const raised = d.raised === undefined ? "" : `: "${d.raised}" went into the upper of the joined cells`;
  return `${verb} ${d.key}, ${KIND_WORDS[d.kind]} by ${who}${along}${raised}`;
}

function nextLines(r: Refused, render: CallRenderer): Line[] {
  if (r.next === "send_corrected_call")
    return [keep(`Send instead: ${render.call(r.sendInstead.tool, r.sendInstead.input)}`)];
  const person =
    r.reason.code === "stale_target" && r.reason.by.kind === "person"
      ? ". Decide from the text now. Do not restore text a person replaced."
      : "";
  return [keep(`next: ${r.next}${person}`)];
}

const refusedFirst = (r: Refused, tool: ToolName): string =>
  `REFUSED ${tool} · nothing was written · draft stays ${r.draft}`;
const refusedEnd = (r: Refused): string => `END refused · nothing written · draft ${r.draft}`;

/**
 * In plain a field is named by its full name only: a closest field drops the label the reason carries, and
 * a button's state ("/1") prints alone, so no button's printed words reach the plain arm. A list's /Opt text is the
 * file's, and stays.
 */
function forView(reason: Refused["reason"], arm: PdfViewSwitches): Refused["reason"] {
  if (arm.view !== "plain") return reason;
  if (reason.code === "field_not_found")
    return { ...reason, closest: reason.closest.map((c) => ({ ...c, label: null })) };
  if (reason.code === "value_not_a_choice")
    return {
      ...reason,
      choices: reason.choices.map((c) =>
        c.export.startsWith("/") ? { ...c, shown: c.export } : c,
      ),
    };
  return reason;
}

function refusedLines(
  r: Refused,
  tool: ToolName,
  render: CallRenderer,
  arm: PdfViewSwitches,
): Line[] {
  return [
    keep(refusedFirst(r, tool)),
    ...namedReasonLines(forView(r.reason, arm), render),
    ...nextLines(r, render),
    ...changedSinceLines(r.changedSinceBase).map(keep),
    ...displacedLines(r.turn),
    keep(turnLine(r.turn)),
    keep(refusedEnd(r)),
  ];
}

function unknownLines(u: Unknown, tool: ToolName): Line[] {
  const seconds = Math.round(TIMEOUTS.socketCall.ms / 1000);
  const cause =
    u.cause === "host_unreachable"
      ? "the tool host could not be reached"
      : `the tool host did not answer in ${seconds} seconds`;
  return [
    keep(`UNKNOWN ${tool} · ${cause} · this call may or may not have been applied`),
    keep(
      "to find out: send exactly the same call again. It cannot apply twice. If it had landed, the result says replayed.",
    ),
    keep("END unknown · send the same call again"),
  ];
}

/** `arm`: the session's PDF switches, for a PDF result; a caller that renders no PDF result omits it. */
export function renderRefusal(
  refused: Refused,
  tool: ToolName,
  budgetChars: number,
  r: CallRenderer,
  arm: PdfViewSwitches = FB_VIEW,
): string {
  return fit(refusedLines(refused, tool, r, arm), budgetChars);
}

/** A PDF write's result. */
export function renderWriteResult(
  result: PdfApplied | Refused | Unknown,
  tool: ToolName,
  budgetChars: number,
  r: CallRenderer,
  arm: PdfViewSwitches = FB_VIEW,
): string {
  switch (result.outcome) {
    case "applied":
      return fit(pdfAppliedLines(result, tool, arm), budgetChars);
    case "refused":
      return renderRefusal(result, tool, budgetChars, r, arm);
    case "unknown":
      return fit(unknownLines(result, tool), budgetChars);
  }
}
