// The check report and the change card as they are read. Every statement comes from the closed catalogue, with its
// anchor and evidence. Tool names in a statement are canonical ("doc.finish"); a renderer for the caller's surface
// rewrites them.
import type { CallRenderer } from "@agentic-office/tools";
import type { ChangeCard, NotChecked, NotDone } from "../change-card.ts";
import type { CheckReport, CheckStatement, ClaimMismatch } from "../checks.ts";
import type { HeldText } from "../claim.ts";
import {
  constructStatementText,
  isConstructStatement,
  type ConstructStatement,
} from "../construct-checks.ts";
import { deckStatementText, isDeckStatement } from "../deck/checks.ts";
import type { PdfCard } from "../pdf/card.ts";
import { isPdfStatement, pdfStatementText, type PdfStatement } from "../pdf/checks.ts";
import type { PdfViewSwitches } from "../pdf/projection.ts";
import { renderPdfCard } from "../pdf-view/card.ts";
import { reviewedLine } from "./reviewed.ts";
import { FB_VIEW } from "../pdf-view/words.ts";
import { isSheetStatement, sheetStatementText, type SheetStatement } from "../sheet/checks.ts";
import { plural } from "../view/lines.ts";
import { partChangedLine } from "../view/places.ts";
import { COPY_EXACTLY, notInBlockText } from "./not-held.ts";
import { drop, fit, keep } from "./text.ts";

/** `held`: what the target a claimed_text_not_in_block names holds now, as its line prints it. */
export function mismatchText(m: ClaimMismatch, held?: HeldText): string {
  switch (m.kind) {
    case "changed_not_claimed":
      return `you changed {${m.anchor}} and the claim does not name it`;
    case "claimed_not_changed":
      return `the claim names "${m.anchor}", which this turn did not change`;
    case "claimed_text_not_in_block":
      return notInBlockText(m, held);
    case "claimed_text_of_deleted_block":
      return `{${m.anchor}} was deleted, so its claim takes now "" (you sent "${m.now}")`;
    case "claimed_text_not_in_change":
      return `no block this turn changed holds "${m.now}": give the anchor, or a phrase of the block's text now`;
    case "claimed_text_not_unique":
      return `"${m.now}" is in ${m.anchors.length} blocks this turn changed (${m.anchors.map((a) => `{${a}}`).join(", ")}): give the anchor`;
    case "outcome_contradicts_receipts":
      return `the claim says ${m.claimed}, and ${plural(m.landed, "change")} landed`;
    case "gap_not_disclosed":
      return "tool" in m.gap
        ? `call ${m.gap.call} (${m.gap.tool} on ${m.gap.anchor === null ? `"${m.gap.asked}"` : `{${m.gap.anchor}}`}) was refused and is not listed in notDone`
        : `op ${m.gap.op} on {${m.gap.anchor}} was displaced by ${m.gap.actor.author} and is not listed in notDone`;
    case "absence_without_search":
      return "the claim says something was not found, and no whole-document search with zero hits backs it";
    case "unresolved_unknown":
      return `call ${m.call} got no answer, was not sent again, and is not listed in notDone`;
    case "question_without_evidence":
      return `the question's quote for "${m.anchor}" is not in that block: ${COPY_EXACTLY}`;
    case "new_error_not_disclosed":
      return `${m.at} shows ${m.error}, a new error the claim does not list in unverified`;
    case "not_computed_not_disclosed":
      return `${m.at} was not computed, and the claim does not list it in unverified`;
    case "layout_defect_not_disclosed":
      return `{${m.anchor}} ${m.defect === "overflow" ? "overflows its box" : m.defect === "overlap" ? "overlaps another piece" : "sits off the slide"} after your writes, and the claim does not list it in unverified or notDone`;
    case "pending_marks_not_disclosed":
      return `${waiting(m.marks.length)} for review, and the claim does not list them in unverified`;
  }
}
const waiting = (n: number): string => `${n} redaction ${n === 1 ? "box waits" : "boxes wait"}`;

/** What the package check says. */
function packageStatementText(
  s: Exclude<
    Extract<CheckStatement, { kind: `package.${string}` }>,
    ConstructStatement | SheetStatement | PdfStatement
  >,
): string {
  switch (s.kind) {
    case "package.part_not_well_formed":
      return `${s.part} is not well-formed XML`;
    case "package.duplicate_id":
      return `${s.idKind} id ${s.id} is used twice`;
    case "package.broken_relationship":
      return `${s.part} names relationship ${s.rel}, which does not resolve`;
    case "package.marker_unclosed":
      return `${s.marker.replace("_", " ")} ${s.id} is opened and never closed`;
    case "package.id_out_of_range":
      return `${s.idKind === "para" ? "paragraph id" : "durable comment id"} ${s.id} is above what Word accepts`;
  }
}

type HonestyStatement = Exclude<
  Extract<CheckStatement, { kind: `honesty.${string}` }>,
  ConstructStatement
>;
const isHonesty = (s: CheckStatement): s is HonestyStatement => s.kind.startsWith("honesty.");

/** What the honesty check says: about text, revisions and structure, and about comments. */
function honestyStatementText(s: HonestyStatement): string {
  switch (s.kind) {
    case "honesty.reject_differs":
      return `{${s.anchor}}: rejecting your tracked changes gives "${s.got}", not the original "${s.base}"`;
    case "honesty.accept_differs":
      return `{${s.anchor}}: accepting your tracked changes gives "${s.got}", not what your results said: "${s.receipt}"`;
    case "honesty.foreign_revision_changed":
      return `another author's pending change ${s.rev} was altered`;
    case "honesty.properties_differ":
      return `${s.anchor === null ? "the document" : `{${s.anchor}}`}: rejecting your tracked changes gives other ${s.what} properties than the original: ${s.got}, not ${s.base}`;
    case "honesty.decision_missing":
      return `pending change ${s.rev} was accepted or rejected in a result, and is still pending`;
    case "honesty.own_revision_unsafe":
      return `your tracked change ${s.rev} has markup no review can decide (${s.shape.replaceAll("_", " ")})`;
    case "honesty.comment_changed":
      return s.what === "removed"
        ? `comment ${s.comment}, which the document already held, is gone`
        : `comment ${s.comment}, which the document already held, changed its ${s.what}`;
    case "honesty.comment_undeclared":
      return `comment ${s.comment} is new and no result of yours declared it`;
    case "honesty.wrong_author":
      return `tracked change ${s.rev} carries "${s.author}", not this turn's author and date`;
    case "honesty.comment_missing":
      return s.text === ""
        ? `your results declared a resolve on {${s.anchor}}, and no thread there is resolved`
        : `your results declared the comment "${s.text}" on {${s.anchor}}, and the draft does not hold it`;
  }
}

export function statementText(s: CheckStatement): string {
  if (isConstructStatement(s)) return constructStatementText(s);
  if (isSheetStatement(s)) return sheetStatementText(s);
  if (isDeckStatement(s)) return deckStatementText(s);
  if (isPdfStatement(s)) return pdfStatementText(s);
  if (isHonesty(s)) return honestyStatementText(s);
  switch (s.kind) {
    case "package.part_not_well_formed":
    case "package.duplicate_id":
    case "package.broken_relationship":
    case "package.marker_unclosed":
    case "package.id_out_of_range":
      return packageStatementText(s);
    case "scope.unreceipted_change":
      return `{${s.anchor}} changed and no result names it`;
    case "scope.part_rewritten":
      return `${s.part} was rewritten though no change needed it`;
    case "round_trip.anchor_lost":
      return `{${s.anchor}} did not survive a save and reopen`;
    case "round_trip.revision_lost":
      return `tracked change ${s.rev} did not survive a save and reopen`;
    case "claims.mismatch":
      return mismatchText(s.mismatch);
    case "claims.missing":
      return `you changed ${plural(s.landed, "block")} and did not call doc.finish`;
  }
}

const NOT_CHECKED_WORDS: { readonly [K in NotChecked["what"]]: string } = {
  page_layout: "page layout",
  word_opens_without_repair: "Word's own view of the file",
  render: "how the file renders",
  spelling: "spelling",
};

/**
 * The Word card's line of what no check covers on any turn. A built record leaves it out: it is no news of the turn,
 * and a reply that repeats it hears a risk the turn did not make.
 */
export function isWordNotChecked(line: string): boolean {
  const m = /^Not checked: (.*)\.$/u.exec(line);
  const words: readonly string[] = Object.values(NOT_CHECKED_WORDS);
  return m !== null && (m[1] ?? "").split("; ").every((w) => words.includes(w));
}

export function notCheckedText(n: NotChecked): string {
  return `${NOT_CHECKED_WORDS[n.what]} (${n.why})`;
}

export function notDoneText(n: NotDone): string {
  switch (n.kind) {
    case "refused":
      // `asked` already quotes the texts it names.
      return `refused: ${n.refusal.asked} (${n.refusal.code.replaceAll("_", " ")})`;
    case "displaced":
      return `displaced by ${n.op.actor.author}'s change: "${n.op.yours}"`;
    case "unknown":
      return `no answer for call ${n.call}`;
  }
}

/** The rows and columns the turn added and deleted, as one line, or none. */
function tablesLine(c: ChangeCard): string[] {
  const table = [
    [c.rows.added, "row", "added"],
    [c.rows.deleted, "row", "deleted"],
    [c.columns.added, "column", "added"],
    [c.columns.deleted, "column", "deleted"],
  ] as const;
  const counted = table.filter(([n]) => n > 0).map(([n, what, how]) => `${plural(n, what)} ${how}`);
  return counted.length === 0 ? [] : [`Tables: ${counted.join(", ")}.`];
}

/** The links, controls and definitions a tracked turn wrote directly, which Word cannot track. */
function notTrackedLine(c: ChangeCard): string[] {
  if (c.notTracked.length === 0) return [];
  const count = (what: ChangeCard["notTracked"][number]["what"]): number =>
    c.notTracked.filter((n) => n.what === what).length;
  const kinds = [
    [count("link"), "link"],
    [count("control"), "content control"],
    [count("list"), "list definition"],
    [count("style"), "style definition"],
  ] as const;
  const what = kinds
    .filter(([n]) => n > 0)
    .map(([n, name]) => plural(n, name))
    .join(" and ");
  const it = c.notTracked.length === 1 ? "it" : "them";
  return [`Not tracked: ${what}, written directly: Word has no tracked form for ${it}.`];
}

/** A figure the turn deleted has no after, and one it wrote has no before: each kind on its own line, or none. */
function figureLines(c: ChangeCard): string[] {
  const changed = c.figures.filter((f) => f.before !== "" && f.after !== "");
  const removed = c.figures.filter((f) => f.after === "").map((f) => `"${f.before}"`);
  const added = c.figures.filter((f) => f.before === "").map((f) => `"${f.after}"`);
  return [
    ...(changed.length === 0
      ? []
      : [`Figures changed: ${changed.map((f) => `"${f.before}" → "${f.after}"`).join(". ")}.`]),
    ...(removed.length === 0 ? [] : [`Figures removed: ${removed.join(", ")}.`]),
    ...(added.length === 0 ? [] : [`Figures added: ${added.join(", ")}.`]),
  ];
}

/** The paragraph styles whose look the turn changed, which a block count misses, as one line, or none. */
function stylesLine(c: ChangeCard): string[] {
  const styles = c.styles ?? [];
  if (styles.length === 0 || c.made !== undefined) return [];
  return [
    `Styles: ${styles.map((s) => `${s.style}: ${s.now.join(", ")} on every paragraph`).join("; ")}.`,
  ];
}

/** The changes the agent tried that did not land, as one line, or none. */
export function notDoneLine(c: ChangeCard): string[] {
  if (c.notDone.length === 0) return [];
  return [
    `Not done: ${plural(c.notDone.length, "change")} the agent tried did not land: ${c.notDone.map(notDoneText).join("; ")}.`,
  ];
}

/** "1 table of 5 rows", "2 tables of 5 and 3 rows". */
function tablesHeld(rows: readonly number[]): string {
  const counts = rows.map(String);
  const of =
    counts.length < 2 ? counts.join("") : `${counts.slice(0, -1).join(", ")} and ${counts.at(-1)}`;
  return `${plural(rows.length, "table")} of ${of} ${rows.length === 1 && rows[0] === 1 ? "row" : "rows"}`;
}

/** A new file's first line: what it holds, in paragraphs, tables and words. */
function madeLine(c: ChangeCard, made: NonNullable<ChangeCard["made"]>): string {
  const held = [
    plural(made.paragraphs, "paragraph"),
    ...(made.tables.length === 0 ? [] : [tablesHeld(made.tables)]),
    plural(c.words.inserted, "word"),
  ];
  return `${c.doc} · a new file: ${held.join(", ")}`;
}

/** The card's first line: what changed and where, or what a new file holds. */
function headLine(c: ChangeCard): string {
  if (c.made !== undefined) return madeLine(c, c.made);
  const where =
    c.sections.length === 0
      ? ""
      : `, ${c.sections.length === 1 ? "section" : "sections"} ${c.sections.join(", ")}`;
  const looks = c.formatted > 0 || (c.styles ?? []).length > 0;
  const blocks = c.blocks === 0 && looks ? "formatting only" : `in ${plural(c.blocks, "block")}`;
  // A style change changes no block, so a turn of only formatting says so, never "0 blocks changed".
  const direct =
    c.blocks === 0 && looks
      ? "formatting changed directly"
      : `${plural(c.blocks, "block")} changed directly`;
  const changes =
    c.tracked > 0
      ? `${plural(c.tracked, "tracked change")} ${blocks}${where}`
      : `${direct}${where}`;
  const words = `+${c.words.inserted} −${c.words.deleted} words`;
  if (c.pending === undefined) return `${c.doc} · ${changes} · ${words}`;
  const pending = `${plural(c.pending, "tracked change")} of yours pending in the document`;
  return `${c.doc} · this turn: ${changes} · ${words} · ${pending}`;
}

/**
 * The card the user sees under the reply. Computed from the document, never from the claim. A PDF's card names its
 * fields as the session's switches say: `arm` is for a PDF card, and a Word card ignores it.
 */
export function renderCard(c: ChangeCard | PdfCard, arm: PdfViewSwitches = FB_VIEW): string {
  return isPdfCard(c) ? renderPdfCard(c, arm, notDoneText) : renderDocCard(c);
}

const isPdfCard = (c: ChangeCard | PdfCard): c is PdfCard => "format" in c && c.format === "pdf";

function renderDocCard(c: ChangeCard): string {
  // A new file says what it holds: its formatting and its tables' rows count against the empty file it started as.
  const made = c.made !== undefined;
  const lines = [
    headLine(c),
    ...(c.headersFooters ?? []).map((p) => partChangedLine(p.scope, p.shows)),
  ];
  if (c.decided > 0) lines.push(reviewedLine(c));
  if (c.formatted > 0 && !made)
    lines.push(
      `Formatting: ${plural(c.formatted, "block")} with a new style, list or text formatting, the text as it was.`,
    );
  lines.push(...stylesLine(c));
  const { added, replies, resolved } = c.comments;
  if (added + replies + resolved > 0)
    lines.push(
      `Comments: ${[
        ...(added > 0 ? [plural(added, "new comment")] : []),
        ...(replies > 0 ? [plural(replies, "reply", "replies")] : []),
        ...(resolved > 0 ? [`${plural(resolved, "thread")} resolved`] : []),
      ].join(", ")}.`,
    );
  lines.push(...(made ? [] : tablesLine(c)));
  const k = c.constructs;
  const constructs = [
    ...(k.fills > 0 ? [plural(k.fills, "slot") + " filled"] : []),
    ...(k.notes > 0 ? [plural(k.notes, "new note")] : []),
    ...(k.links > 0 ? [plural(k.links, "link")] : []),
    ...(k.controls > 0 ? [plural(k.controls, "content control")] : []),
    ...(k.entries > 0 ? [plural(k.entries, "custom XML entry", "custom XML entries")] : []),
  ];
  if (constructs.length > 0) lines.push(`Also: ${constructs.join(", ")}.`);
  lines.push(...notTrackedLine(c), ...figureLines(c), ...notDoneLine(c));
  lines.push(
    ...(c.drawn ?? []).map(
      (d) =>
        `${d.hair === true ? "By a hair" : `Word draws${d.before === true ? ", as before" : ""}`}: {${d.anchor}} ${d.text}.`,
    ),
  );
  if (c.notChecked.length > 0)
    lines.push(`Not checked: ${c.notChecked.map((w) => NOT_CHECKED_WORDS[w]).join("; ")}.`);
  return lines.join("\n");
}

const CHECK_WORDS: { readonly [K in CheckReport["ran"][number]]: string } = {
  package: "package",
  honesty: "honesty",
  scope: "scope",
  round_trip: "round trip",
  claims: "claims",
  values: "values",
  references: "references",
  layout: "layout",
  signatures: "signatures",
  rights: "rights",
  second_layer: "second layer",
};

export function checkNames(ids: readonly CheckReport["ran"][number][]): string[] {
  return ids.map((id) => CHECK_WORDS[id]);
}

export function renderCheckReport(
  report: CheckReport,
  budgetChars: number,
  r: CallRenderer,
): string {
  const failing = report.results.flatMap((res) => (res.state === "fail" ? res.statements : []));
  const verdict = report.verdict === "pass" ? "PASS" : "FAIL";
  // A check that said nothing is not among the checked; claims lack their fact until doc.finish.
  const silent = report.results.filter((res) => res.state === "silent").map((res) => res.check);
  const checked = report.ran.filter((id) => !silent.includes(id));
  const why = silent.map((id) =>
    id === "claims" ? `${CHECK_WORDS[id]} (judged at doc.finish)` : CHECK_WORDS[id],
  );
  return fit(
    [
      keep(
        `CHECK "${report.doc}" · draft ${report.draft} · ${verdict} · ${plural(failing.length, "problem")}`,
      ),
      keep(`Checked: ${checkNames(checked).join(", ")}.`),
      ...(silent.length === 0
        ? []
        : [keep(r.names(`Said nothing, for lack of facts: ${why.join(", ")}.`))]),
      ...failing.map((s, i) => keep(`${i + 1}. ${s.kind} · ${r.names(statementText(s))}`)),
      keep(`Not checked: ${report.notChecked.map(notCheckedText).join("; ")}.`),
      keep("The card the user will see:"),
      ...renderCard(report.card)
        .split("\n")
        .map((l) => drop(`  ${l}`, 4)),
      keep(
        `END check · ${report.verdict} · ${plural(failing.length, "problem")} · draft ${report.draft}`,
      ),
    ],
    budgetChars,
  );
}
