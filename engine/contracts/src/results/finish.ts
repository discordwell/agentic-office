// doc.finish's result and the turn statement as they are read. The statement's text is rendered from its fields, so
// the account and the facts cannot drift apart.
import type { CallRenderer, CorrectedCall } from "@agentic-office/tools";
import type { CallId } from "@agentic-office/types";
import type { TurnStatement } from "../checks.ts";
import type { FinishResult } from "../claim.ts";
import type { PdfViewSwitches } from "../pdf/projection.ts";
import { FB_VIEW } from "../pdf-view/words.ts";
import type { InputIssue } from "../refusal.ts";
import { plural } from "../view/lines.ts";
import { SAVED_ON_CLOSE } from "../tools/finish.ts";
import { mismatchText, notDoneLine, notDoneText, renderCard, statementText } from "./check.ts";
import { reasonLines } from "./reason.ts";
import { renderBuiltResult } from "./built.ts";
import { renderDeckCard } from "./deck-card.ts";
import { renderSheetCard, sheetMismatchText } from "./sheet-card.ts";
import { drop, fit, keep, type Line } from "./text.ts";
import { noteText, uncheckedText } from "./notes.ts";

const SAVED: { readonly [K in TurnStatement["documents"][number]["applied"]]: string } = {
  applied: "saved",
  applied_with_conflicts: "saved, with changes a person's edit displaced",
  failed_checks: "These changes failed ao's checks and were not saved",
  nothing_to_apply: "nothing to save",
};

const savedText = (d: {
  readonly committed: string | null;
  readonly applied: keyof typeof SAVED;
}): string =>
  d.committed === null ? SAVED[d.applied] : `${SAVED[d.applied]} as version ${d.committed}`;

/** A PDF's card, named as the session's switches say; one the turn left as it was shows what did not land. */
function pdfLines(s: Omit<TurnStatement, "text">, arm: PdfViewSwitches): string[] {
  return (s.pdfs ?? []).flatMap((d) => {
    const unchanged = d.applied === "nothing_to_apply" && d.changes.length === 0;
    const card = unchanged
      ? d.card.notDone.map((n) => `Not done: ${notDoneText(n)}.`)
      : renderCard(d.card, arm).split("\n");
    return [`${d.card.doc}: ${savedText(d)}`, ...card];
  });
}

/** The statement's text, from its other fields. `arm`: the session's PDF switches, when the turn holds a PDF. */
export function renderStatement(
  s: Omit<TurnStatement, "text">,
  arm: PdfViewSwitches = FB_VIEW,
): string {
  const lines = [`TURN ${s.terminal} · outcome ${s.outcome} · checks ${s.checks}`];
  for (const d of s.documents) {
    // A document the turn left as it was shows no card: "nothing to save" says so, then only what did not land.
    const unchanged = d.applied === "nothing_to_apply" && d.changes.length === 0;
    const card = unchanged ? notDoneLine(d.card) : renderCard(d.card).split("\n");
    lines.push(`${d.card.doc}: ${savedText(d)}`, ...card);
  }
  for (const w of s.workbooks ?? []) {
    const saved =
      w.committed === null ? SAVED[w.applied] : `${SAVED[w.applied]} as version ${w.committed}`;
    const unchanged = w.applied === "nothing_to_apply" && w.changes.length === 0;
    lines.push(
      `${w.card.doc}: ${saved}`,
      ...(unchanged ? [] : renderSheetCard(w.card).split("\n")),
    );
  }
  for (const d of s.decks ?? []) {
    const unchanged = d.applied === "nothing_to_apply" && d.changes.length === 0;
    lines.push(
      `${d.card.doc}: ${savedText(d)}`,
      ...(unchanged ? [] : renderDeckCard(d.card).split("\n")),
    );
  }
  lines.push(...pdfLines(s, arm));
  for (const u of s.unconfirmed ?? []) lines.push(`not confirmed: ${u.text}`);
  lines.push(`claim: first ${s.claim.first}, final ${s.claim.final}`);
  return lines.join("\n");
}

/** A claim not accepted at its last attempt, as every surface says it: the folder's doc_save says it too. */
export const CLOSED_WITH_MISMATCH =
  "no attempts left: the turn was closed and the mismatch recorded";

/** The repairs of the input, one line each, as a write result prints them. */
const noteLines = (f: FinishResult): Line[] => (f.notes ?? []).map((n) => keep(noteText(n)));

/** A workbook session's finish: its claim problems name cells, and a claim not accepted comes with the claim to send. */
export interface FinishOptions {
  readonly sheet?: boolean;
  /** A deck session's: its claim problems name slides and pieces, and a claim not accepted comes with its fix. */
  readonly deck?: boolean;
  /** A PDF session's: a claim not accepted comes with the claim the drafts support. */
  readonly pdf?: boolean;
  /** A session of several formats: its files are named together, and a claim not accepted comes with its fix. */
  readonly formats?: readonly ("docx" | "xlsx" | "pptx" | "pdf")[];
  /** The doc.finish call that claims what the drafts hold now, with every gap disclosed. */
  readonly fix?: CorrectedCall | null;
}

interface SessionWords {
  /** "fix the workbook or the claim". */
  readonly files: string;
  /** How the model names things to the user. */
  readonly naming: string;
  /** Claim problems in a workbook's words, by cell. */
  readonly cells: boolean;
  /** Whether a claim not accepted comes with the claim the drafts support. */
  readonly fix: boolean;
}

function wordsOf(o: FinishOptions): SessionWords {
  const formats = o.formats ?? [];
  if (formats.length > 1) {
    const by = [
      ...(formats.includes("pptx") ? ["slides by number and title"] : []),
      ...(formats.includes("xlsx") ? ["cells as the user does, by row and column"] : []),
    ];
    const naming =
      by.length === 0 ? "with no anchors" : `naming ${by.join(" and ")}, with no anchors`;
    return { files: "files", naming, cells: false, fix: true };
  }
  if (o.sheet === true)
    return {
      files: "workbook",
      naming: "naming each cell as the user does, by its row and column, not by its address alone",
      cells: true,
      fix: true,
    };
  if (o.pdf === true) return { files: "PDF", naming: "with no anchors", cells: false, fix: true };
  if (o.deck === true)
    return {
      files: "deck",
      naming: "naming slides by number and title, with no anchors",
      cells: false,
      fix: true,
    };
  return { files: "document", naming: "with no anchors", cells: false, fix: false };
}

/** The mismatches a workbook's finish lists before it counts the rest. */
const LISTED = 30;

/** doc.finish's result: a built closing call's record (built.ts), or the stated claim's verdict. */
export function renderFinishResult(
  f: FinishResult,
  budgetChars: number,
  r: CallRenderer,
  options: FinishOptions = {},
): string {
  if ("invalid" in f || "notJudged" in f || f.built === undefined)
    return renderStated(f, budgetChars, r, options);
  return renderBuiltResult(f, f.built, budgetChars, (t) => r.names(t), wordsOf(options).naming);
}

function renderStated(
  f: FinishResult,
  budgetChars: number,
  r: CallRenderer,
  options: FinishOptions,
): string {
  const words = wordsOf(options);
  if (f.accepted) {
    const said =
      f.statement.outcome === "no_change"
        ? "nothing was changed"
        : "the claim matches what was written";
    const notes = f.notes ?? [];
    const unchecked = notes.flatMap((n) =>
      n.note === "claim_cells_unchecked" ? [` · ${uncheckedText(n)}`] : [],
    );
    return fit(
      [
        keep(`ACCEPTED doc.finish · ${said}${unchecked.join("")} · the turn is closed`),
        ...f.statement.text.split("\n").map(keep),
        ...notes.filter((n) => n.note !== "claim_cells_unchecked").map((n) => keep(noteText(n))),
        keep(
          `END finish · accepted · now tell the user what changed in the ${words.files}, in plain words, ${words.naming}`,
        ),
      ],
      budgetChars,
    );
  }
  if ("notJudged" in f) return notJudgedText(f.notJudged, noteLines(f), budgetChars, r);
  const left =
    f.attemptsLeft === 0
      ? CLOSED_WITH_MISMATCH
      : "invalid" in f
        ? "1 attempt left: send the claim in the shape doc.finish takes"
        : `1 attempt left: fix the ${words.files} or the claim, then call doc.finish again`;
  const fix = options.fix ?? null;
  // A workbook's mismatches are listed to a cap: hundreds of cells make a result too long for a client to show.
  const mismatches = "invalid" in f ? [] : f.mismatches;
  const shown = words.cells ? mismatches.slice(0, LISTED) : mismatches;
  const more = mismatches.length - shown.length;
  const body: Line[] =
    "invalid" in f
      ? invalidLines(f.invalid)
      : [
          ...shown.map((m, i) => {
            if (words.cells)
              return keep(`${i + 1}. claims.mismatch · ${r.names(sheetMismatchText(m))}`);
            const held =
              m.kind === "claimed_text_not_in_block"
                ? f.held?.find((h) => h.anchor === m.anchor)
                : undefined;
            return keep(`${i + 1}. claims.mismatch · ${r.names(mismatchText(m, held))}`);
          }),
          ...(more > 0 ? [keep(`and ${plural(more, "more problem")} of the same kinds`)] : []),
          ...f.failing.flatMap((c) =>
            c.statements.map((s) => keep(`- ${s.kind} · ${r.names(statementText(s))}`)),
          ),
        ];
  const problems =
    "invalid" in f
      ? f.invalid.length
      : f.mismatches.length + f.failing.reduce((n, c) => n + c.statements.length, 0);
  // With no attempt left the turn closed: what it saved, as an accepted finish says it.
  const closed = "statement" in f && f.statement !== undefined ? f.statement.text.split("\n") : [];
  const claim =
    fix === null || !words.fix
      ? []
      : [
          // Dropped first when the result would not fit: then the mismatches above say what to name.
          drop(`the claim the drafts support: ${r.call(fix.tool, fix.input)}`, 3),
          keep(SAVED_ON_CLOSE),
        ];
  return fit(
    [
      keep(`NOT ACCEPTED doc.finish · ${plural(problems, "problem")} · ${left}`),
      ...body,
      ...claim,
      ...closed.map(keep),
      ...noteLines(f),
      keep(`END finish · not accepted · ${plural(f.attemptsLeft, "attempt")} left`),
    ],
    budgetChars,
  );
}

/** T2's answer to a finish sent while a refused write is open and undisclosed: no attempt is used. */
function notJudgedText(
  calls: readonly CallId[],
  notes: readonly Line[],
  budgetChars: number,
  r: CallRenderer,
): string {
  const named = calls.map((c) => `call ${c}`).join(", ");
  return fit(
    [
      keep(
        `NOT JUDGED doc.finish · ${named} ${calls.length === 1 ? "was" : "were"} refused, so this claim was not judged and used no attempt`,
      ),
      keep(
        `fix: resend ${calls.length === 1 ? "it" : "each"} as its result says, or list ${calls.length === 1 ? "it" : "them"} in notDone, then send ${r.name("doc.finish")} again`,
      ),
      ...notes,
      keep("END not judged · no attempt used"),
    ],
    budgetChars,
  );
}

/** A claim parseClaim refused, as the invalid_input refusal of any other tool states it. */
function invalidLines(issues: readonly InputIssue[]): Line[] {
  return reasonLines({ code: "invalid_input", issues });
}

/** One line for the end-of-turn check: why the last doc.finish was not read as a claim. */
export function invalidClaimText(issues: readonly InputIssue[]): string {
  return `the last doc.finish was not read as a claim: ${invalidLines(issues)
    .map((l) => l.text)
    .join(" ")}`;
}

/** One line for the end-of-turn check: a write landed after the closing call, which the turn then saved again. */
export const reopenedText = (landed: number): string =>
  `you changed the document after your closing call: send the closing call again (${plural(landed, "block")} changed this turn)`;

/** The doc.finish call that claims these changes: the fix for claims.missing. */
export function finishFix(
  changes: readonly { readonly anchor: string; readonly now: string }[],
): CorrectedCall {
  return {
    tool: "doc.finish",
    input: {
      outcome: "edited",
      changes: changes.map((c) => ({ anchor: c.anchor, now: c.now, summary: "…" })),
    },
  };
}
