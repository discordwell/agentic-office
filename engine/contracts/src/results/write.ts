// A write result as the model reads it: the outcome on the first line and again on the last. Under a tight budget it
// drops proven-unchanged surfaces first, then notes, then before text, and never the outcome, an actor, an anchor, a
// place, a displaced operation or the ledger line.
import { TIMEOUTS, type CallRenderer, type ToolName, type Unknown } from "@agentic-office/tools";
import type { ChangeMode, ToolActor } from "@agentic-office/types";
import type {
  AskedChange,
  Applied,
  ChangedUnit,
  Refused,
  SurfaceFact,
  WriteResult,
} from "../receipt.ts";
import type { ReviewDecision } from "../ops.ts";
import type { PdfViewSwitches } from "../pdf/projection.ts";
import type { PdfApplied } from "../pdf/receipt.ts";
import { pdfAppliedLines } from "../pdf-view/receipt.ts";
import { FB_VIEW } from "../pdf-view/words.ts";
import type { ProjectedBlock } from "../projection.ts";
import { blockLines } from "../view/blocks.ts";
import { changedSinceLines, KIND_WORDS, plural, storyName, turnLine } from "../view/lines.ts";
import { FORMAT_OPS, formatLines, formatUnitLines } from "./format.ts";
import { namedReasonLines } from "./reason.ts";
import { noteText } from "./notes.ts";
import { drop, fit, keep, placeText, type Line } from "./text.ts";

function surfaceName(f: SurfaceFact): string {
  return "story" in f.surface ? storyName(f.surface.story) : f.surface.part;
}

/** The parts a person knows by name. Every other part is only counted. */
const KNOWN_PARTS: ReadonlyMap<string, string> = new Map([
  ["/word/styles.xml", "styles"],
  ["/word/numbering.xml", "numbering"],
  ["/word/settings.xml", "settings"],
]);
const HEADERS_AND_FOOTERS = "headers and footers";
const isHeaderOrFooter = (f: SurfaceFact): boolean =>
  "story" in f.surface && (f.surface.story.startsWith("hdr") || f.surface.story.startsWith("ftr"));
const AND_LIST = new Intl.ListFormat("en", { type: "conjunction" });

/** "headers and footers, footnotes, styles, and 5 other parts of the file" */
function unchangedText(surfaces: readonly SurfaceFact[]): string {
  // "headers and footers" would claim a changed header too, so then each one is named.
  const together = surfaces.filter(isHeaderOrFooter).every((s) => s.state === "proven_unchanged");
  const named = new Set<string>();
  let others = 0;
  for (const s of surfaces) {
    if (s.state !== "proven_unchanged") continue;
    if ("story" in s.surface) {
      named.add(together && isHeaderOrFooter(s) ? HEADERS_AND_FOOTERS : storyName(s.surface.story));
      continue;
    }
    const known = KNOWN_PARTS.get(s.surface.part);
    if (known === undefined) others++;
    else named.add(known);
  }
  const rest = others === 0 ? [] : [`${plural(others, "other part")} of the file`];
  return AND_LIST.format([...named, ...rest]);
}

function surfaceLines(surfaces: readonly SurfaceFact[]): Line[] {
  const of = (state: SurfaceFact["state"]): string[] =>
    surfaces.filter((s) => s.state === state).map(surfaceName);
  const out: Line[] = [];
  const changed = of("proven_changed");
  const notProven = of("not_proven");
  if (changed.length > 0) out.push(drop(`proven changed: ${changed.join(", ")}`, 2));
  if (notProven.length > 0) out.push(drop(`not proven unchanged: ${notProven.join(", ")}`, 2));
  if (surfaces.some((s) => s.state === "proven_unchanged"))
    out.push(drop(`proven unchanged: ${unchangedText(surfaces)}`, 1));
  return out;
}

const by = (actor: ToolActor, result: ToolActor): string =>
  actor.author === result.author ? "" : ` · by "${actor.author}"`;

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

/** A comment write changes no text: its evidence is the comment, on the words its thread covers. */
function commentLines(a: AskedChange, changed: readonly ChangedUnit[]): Line[] {
  const key = a.evidence.kept[0];
  const u = changed.find((x) => x.change === "comment" && x.comment === key);
  return u?.change === "comment" ? [drop(`  ${u.comment} on "${u.quote}": ${u.text}`, 3)] : [];
}

/** The text after: an insert's new blocks in the read's form, each beside its anchor and a table as a grid. */
function nowLines(a: AskedChange): Line[] {
  if (a.blocks !== undefined && a.blocks.length > 0)
    return blockLines(a.blocks, true).map((l) => drop(`  ${l}`, 4));
  const e = a.evidence;
  return e.after === "" ? [] : [drop(`  now: ${e.marked ?? e.after}`, 4)];
}

const IN_TABLE: ReadonlySet<ProjectedBlock["kind"]> = new Set(["row", "cell"]);

function opLines(
  a: AskedChange,
  units: ReadonlyMap<string, ChangedUnit>,
  actor: ToolActor,
  changed: readonly ChangedUnit[],
): Line[] {
  // An insert's new blocks print below with their rows and cells, so the head names only the blocks of the story: a
  // row's or a cell's place is no block of the document.
  const named =
    a.blocks === undefined || a.blocks.length === 0
      ? a.anchors
      : a.blocks
          .filter((b) => !IN_TABLE.has(b.kind) && !("inCell" in b && b.inCell !== null))
          .map((b) => b.anchor);
  const anchors = named
    .map((x) => {
      const unit = units.get(x);
      return unit === undefined
        ? `{${x}}`
        : `{${x}} (${placeText(unit.place)})${by(unit.actor, actor)}`;
    })
    .join(", ");
  const e = a.evidence;
  const matched = e.matched === null ? "" : ` · matched ${e.matched.occurrence} of ${e.matched.of}`;
  const verb = {
    replace_text: "",
    insert_blocks: "inserted ",
    delete_blocks: "deleted ",
    revert_ops: "restored ",
    review_revisions: "reviewed ",
    add_comment: "commented on ",
    reply_comment: "replied on ",
    resolve_comment: "resolved on ",
    delete_comment: "deleted a comment on ",
    set_style: "styled ",
    set_list: "listed ",
    format_runs: "formatted ",
    set_paragraph: "spaced ",
    set_table: "restyled ",
    fill_slot: "filled ",
    fill_place: "filled ",
    insert_note: "added a note on ",
    set_link: "set a link on ",
    set_control: "set a control on ",
    add_bookmark: "added a bookmark on ",
    set_custom_xml: "wrote an entry ",
    set_check: "ticked a box on ",
    set_alt: "wrote alt text on ",
    set_equation: "rewrote an equation on ",
    set_ref: "led a cross-reference on ",
    set_box: "rewrote a text box ",
    set_properties: "set the file's properties ",
    set_section: "set the page setup of ",
    update_toc: "updated the table of contents ",
  }[a.kind];
  // Each item names what became of it: an atom in place or deleted, other authors' changes untouched.
  const kept = e.kept.length === 0 ? "" : ` · ${e.kept.join(", ")}`;
  const landed = `  landed as: ${plural(e.landedAs.deletedWords, "word")} deleted, ${plural(e.landedAs.insertedWords, "word")} inserted${kept}`;
  const head = keep(`op ${a.op} · ${verb}${anchors}${matched}`);
  if (COMMENT_OPS.has(a.kind)) return [head, ...commentLines(a, changed)];
  if (FORMAT_OPS.has(a.kind)) return [head, ...formatLines(a, changed)];
  return [
    head,
    ...(e.before === "" ? [] : [drop(`  before: ${e.markedBefore ?? e.before}`, 3)]),
    ...nowLines(a),
    drop(landed, 2),
  ];
}

const CHANGE_WORDS = {
  text: "edited",
  inserted: "inserted",
  deleted: "deleted",
  comment: "comment written",
  format: "formatted",
} as const;

/** Each displaced operation with the person whose version won; both texts may be cut. */
function displacedLines(turn: Applied["turn"]): Line[] {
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

/**
 * A review op's lines: what it decided, in the blocks the receipt changed, which are its own, since a review op is
 * alone in its batch, and the first block's text now. Words count only when the accepted text changed: an accepted
 * insertion was already in it.
 */
function reviewLines(x: AskedChange, a: Applied): Line[] {
  const decided = a.decisions.filter((d) => d.op === x.op).map(decisionLine);
  const blocks = a.changed.map((u) => `{${u.anchor}} (${placeText(u.place)})`).join(", ");
  const w = x.evidence.landedAs;
  return [
    keep(`op ${x.op} · ${decided.join("; ")}${blocks === "" ? "" : ` in ${blocks}`}`),
    ...nowLines(x),
    ...(w.deletedWords + w.insertedWords === 0
      ? []
      : [
          drop(
            `  landed as: ${plural(w.deletedWords, "word")} deleted, ${plural(w.insertedWords, "word")} inserted`,
            2,
          ),
        ]),
  ];
}

function appliedLines(a: Applied, tool: ToolName): Line[] {
  const mode = writtenAs(
    a.asked.map((x) => x.kind),
    a.mode,
    a.actor.author,
  );
  const review = a.asked.some((x) => x.kind === "review_revisions");
  const first = a.replayed
    ? `APPLIED ${tool} · replayed: this exact call was already applied as op ${a.asked[0]?.op ?? "?"}. Nothing new was written · draft ${a.draft.after} · ${mode}`
    : `APPLIED ${tool} · ${plural(review ? a.decisions.length : a.asked.length, "change")} · draft ${a.draft.before} → ${a.draft.after} · ${mode}`;
  const units = new Map(a.changed.map((u) => [u.anchor as string, u]));
  const named = new Set(a.asked.flatMap((x) => x.anchors as readonly string[]));
  const rest = a.changed
    .filter((u) => !review && !named.has(u.anchor))
    .flatMap((u) => [
      keep(
        `{${u.anchor}} (${placeText(u.place)}) · ${CHANGE_WORDS[u.change]}${by(u.actor, a.actor)}`,
      ),
      ...(u.change === "format" ? formatUnitLines(u) : []),
    ]);
  return [
    keep(first),
    ...a.asked.flatMap((x) =>
      x.kind === "review_revisions" ? reviewLines(x, a) : opLines(x, units, a.actor, a.changed),
    ),
    ...rest,
    // One line per note: each format of a new list notes the same definition.
    ...[...new Set(a.notes.map(noteText))].map((n) => drop(n, 2)),
    ...surfaceLines(a.surfaces),
    ...changedSinceLines(a.changedSinceBase).map(keep),
    ...displacedLines(a.turn),
    keep(turnLine(a.turn)),
    keep(`END applied · draft ${a.draft.after} · use base ${a.draft.after} for your next write`),
  ];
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

/**
 * The bare-refusal arm: the first line, the code and the END line, with no closest text, no candidates, no
 * corrected call and no next step. The structured result and the ledger stay as they are.
 */
export function renderBareRefusal(refused: Refused, tool: ToolName): string {
  return [refusedFirst(refused, tool), refused.reason.code, refusedEnd(refused)].join("\n");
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

export function renderWriteResult(
  result: WriteResult | PdfApplied,
  tool: ToolName,
  budgetChars: number,
  r: CallRenderer,
  arm: PdfViewSwitches = FB_VIEW,
): string {
  switch (result.outcome) {
    case "applied":
      return result.format === "pdf"
        ? fit(pdfAppliedLines(result, tool, arm), budgetChars)
        : fit(appliedLines(result, tool), budgetChars);
    case "refused":
      return renderRefusal(result, tool, budgetChars, r, arm);
    case "unknown":
      return fit(unknownLines(result, tool), budgetChars);
  }
}
