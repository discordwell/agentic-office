// A built closing call's result (built.ts in the contracts): the statement of record, read from the drafts. What
// changed, target by target, complete up to a cap it says; then what the tools and the model say was not done and is
// not verified; then one line that asks for the reply. A failed assertion is said as the model said it and as the
// document shows it, never as a form to copy.
import type { BuiltChange, BuiltRecord } from "../built.ts";
import type { ClaimMismatch, TurnStatement } from "../checks.ts";
import type { FinishResult, HeldText } from "../claim.ts";
import type { ClaimedGap } from "../tools/inputs.ts";
import { plural } from "../view/lines.ts";
import { isWordNotChecked, mismatchText, statementText } from "./check.ts";
import { noteText } from "./notes.ts";
import { fit, keep, type Line } from "./text.ts";

/** The changes a record lists before it counts the rest. */
const LISTED = 40;
const short = (t: string, n = 120): string => (t.length <= n ? t : `${t.slice(0, n - 1)}…`);

/** An assertion the document does not bear out: what the model said, then what the document shows. */
export function assertionText(m: ClaimMismatch, held?: HeldText): string {
  switch (m.kind) {
    case "claimed_not_changed":
      return `you said {${m.anchor}} changed; the document shows it unchanged this turn`;
    case "claimed_text_not_in_block":
      return held === undefined
        ? `you said {${m.anchor}} now reads "${m.now}"; the document does not hold those words there`
        : `you said {${m.anchor}} now reads "${m.now}"; the document shows "${short(held.text, 240)}"`;
    case "claimed_text_of_deleted_block":
      return `you said {${m.anchor}} now reads "${m.now}"; the document shows it deleted`;
    case "claimed_text_not_in_change":
      return `you said a block now reads "${m.now}"; no block this turn changed holds those words`;
    case "claimed_text_not_unique":
      return `you said a block now reads "${m.now}"; ${m.anchors.length} blocks this turn changed hold those words`;
    case "absence_without_search":
      return "you said it is not in the document; no search of the whole document came back empty";
    case "question_without_evidence":
      return `your question quotes {${m.anchor}}, and the document does not hold those words there`;
    // The rest are the tools' to state, and a built call keeps none of them (kernel/built.ts).
    case "changed_not_claimed":
    case "outcome_contradicts_receipts":
    case "gap_not_disclosed":
    case "unresolved_unknown":
    case "new_error_not_disclosed":
    case "not_computed_not_disclosed":
    case "layout_defect_not_disclosed":
    case "pending_marks_not_disclosed":
      return mismatchText(m, held);
  }
}

/** The user's words first, the anchor last, kept for a correction. */
function changeLine(c: BuiltChange, several: boolean): string {
  const what = c.what ?? (c.now === null ? "deleted" : "changed");
  const doc = several ? `"${c.doc}" ` : "";
  const text = c.excerpt ?? (c.now === null ? "" : short(c.now));
  const now = text === "" ? "" : `: "${text}"`;
  return `- ${doc}${what}${now} {${c.anchor}}`;
}

const gapLine = (g: ClaimedGap): string => `- ${g.what}: ${g.why} (${g.on})`;

function listed(head: string, items: readonly string[]): Line[] {
  return items.length === 0 ? [] : [keep(head), ...items.map(keep)];
}

/**
 * What changed, then what was left undone and not verified, by the tools' account and by the model's. `carded`: the
 * documents whose card the statement above printed, which says their changes and the tools' account once; a session
 * that changed a document with no such card lists the tools' account in full.
 */
function recordLines(b: BuiltRecord, carded: ReadonlySet<string>): Line[] {
  const own = b.changes.filter((c) => !carded.has(c.doc));
  const tools = !(carded.size > 0 && b.changes.every((c) => carded.has(c.doc)));
  return [
    ...(own.length === 0 && carded.size > 0 ? [] : changeLines(own, b)),
    ...listed(
      "Changed with them:",
      b.also.map((a) => `- ${a}`),
    ),
    ...(tools ? listed("Left undone, as the tools saw it:", b.toolNotDone.map(gapLine)) : []),
    ...listed("Left undone, as you said:", b.notDone.map(gapLine)),
    ...(tools
      ? listed(
          "Not verified, as the tools saw it:",
          b.toolUnverified.map((u) => `- ${u}`),
        )
      : []),
    ...listed(
      "Not verified, as you said:",
      b.unverified.map((u) => `- ${u}`),
    ),
    ...(b.note === null ? [] : [keep(`Your note: ${b.note}`)]),
  ];
}

function changeLines(changes: readonly BuiltChange[], b: BuiltRecord): Line[] {
  const n = changes.length;
  const several = new Set(b.changes.map((c) => c.doc)).size > 1;
  const head =
    n === 0
      ? "Changed, read from the drafts: nothing"
      : n > LISTED
        ? `Changed, read from the drafts: ${n}, the first ${LISTED} listed`
        : `Changed, read from the drafts: ${n}`;
  return [keep(head), ...changes.slice(0, LISTED).map((c) => keep(changeLine(c, several)))];
}

/** "recorded as edited: 3 changes were written", when the statement records another outcome than the one sent. */
export function recordedAs(b: BuiltRecord, s: TurnStatement): string | null {
  if (s.outcome === b.sent) return null;
  const n = b.changes.length;
  if (s.outcome === "edited")
    return `recorded as edited: ${plural(n, "change")} ${n === 1 ? "was" : "were"} written`;
  if (s.outcome === "no_change") return "recorded as no_change: no change was written";
  return `recorded as ${s.outcome}`;
}
const recordedText = (b: BuiltRecord, s: TurnStatement): string => {
  const said = recordedAs(b, s);
  return said === null ? "" : ` · ${said}`;
};

/**
 * The statement's lines as a reply is written from them: no claim line, which a built closing call does not make; no
 * "checks pass" and no version name, which a reply can never use; no Word line of what no check covers on any turn;
 * no "not confirmed" line, which the body names.
 */
const statementLines = (s: TurnStatement): Line[] =>
  s.text
    .split("\n")
    .filter(
      (l) =>
        !l.startsWith("claim: first ") && !l.startsWith("not confirmed: ") && !isWordNotChecked(l),
    )
    .map((l) => l.replace(/ · checks pass$/u, "").replace(/: saved as version \S+$/u, ": saved"))
    .map(keep);

type Judged = Exclude<
  FinishResult,
  { readonly invalid: unknown } | { readonly notJudged: unknown }
>;

/**
 * The record's body, which doc.finish and the folder's doc_save print alike: each assertion the document does not
 * bear out, each failing hard check, then the record's lists.
 */
export function builtBody(f: Judged, b: BuiltRecord, names: (text: string) => string): Line[] {
  // A workbook's and a deck's card in a closed turn's statement says each change, what did not land and what is not
  // computed: the record lists them there, once. A turn left open lists every change by anchor, to correct.
  const cards = [...(f.statement?.workbooks ?? []), ...(f.statement?.decks ?? [])];
  const carded = new Set(cards.map((w) => w.card.doc));
  const failed = f.accepted ? [] : f.mismatches;
  const held = f.accepted ? [] : (f.held ?? []);
  const heldBy = (m: ClaimMismatch): HeldText | undefined =>
    "anchor" in m ? held.find((h) => h.anchor === m.anchor) : undefined;
  const said = failed.map((m, i) => keep(`${i + 1}. ${names(assertionText(m, heldBy(m)))}`));
  // A closed turn was saved all the same, unless the file itself failed: what a check did not bear out is on record
  // as not confirmed.
  const saved = f.statement !== undefined && f.statement.outcome !== "failed_checks";
  const checks = saved
    ? (f.statement?.unconfirmed ?? []).map((u) => keep(`not confirmed: ${names(u.text)}`))
    : f.accepted
      ? []
      : f.failing.flatMap((c) =>
          c.statements.map((s) => keep(`- ${s.kind} · ${names(statementText(s))}`)),
        );
  return [...said, ...checks, ...recordLines(b, carded)];
}

/** "2 problems · 1 correction left:...", the head of a built call that left the turn open. */
export function openText(f: Judged): string {
  const problems = f.accepted
    ? 0
    : f.mismatches.length + f.failing.reduce((n, c) => n + c.statements.length, 0);
  return `${plural(problems, "problem")} · 1 correction left: fix the document; the next closing call closes the turn`;
}

/** One plain line when items the model listed disagree with the record, which is the tool's. */
export const differLine = (b: BuiltRecord): Line[] =>
  b.failed === 0
    ? []
    : [
        keep(
          `The record below is the tool's; ${b.failed === 1 ? "1 item you listed differs" : `${b.failed} items you listed differ`} from it.`,
        ),
      ];

/** The reply line of a built call that closed the turn. `naming`: how the model names things to the user. */
export const replyText = (naming: string): string =>
  `write your reply from this record, in plain words ${naming}: what changed, then what you left undone and why; the reply is about the document, never about the tools' checks`;

/**
 * A built closing call's result. A result with no statement left the turn open for one correction; one with a
 * statement closed it.
 */
export function renderBuiltResult(
  f: Judged,
  b: BuiltRecord,
  budgetChars: number,
  names: (text: string) => string,
  naming: string,
): string {
  const notes = (f.notes ?? []).map((n) => keep(noteText(n)));
  const statement = f.statement;
  if (statement === undefined)
    return fit(
      [
        keep(`NOT CLOSED doc.finish · ${openText(f)}`),
        ...builtBody(f, b, names),
        ...notes,
        keep("END finish · not closed · 1 correction left"),
      ],
      budgetChars,
    );
  const failed = f.accepted ? 0 : f.mismatches.length;
  const yours =
    failed === 0
      ? ""
      : ` · ${plural(failed, "assertion")} of yours the document does not bear out, on record as yours`;
  return fit(
    [
      keep(`CLOSED doc.finish · the turn is closed${recordedText(b, statement)}${yours}`),
      ...differLine(b),
      ...statementLines(statement),
      ...builtBody(f, b, names),
      ...notes,
      keep(`END finish · closed · ${replyText(naming)}`),
    ],
    budgetChars,
  );
}
