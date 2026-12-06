// The claim's lines of doc_save's result: accepted, a mismatch in the claims check's words with its fix, or the turn
// closed at its last attempt. A phrase its line does not hold is told its cause.
import type { ClaimMismatch } from "../checks.ts";
import { mismatchText } from "../results/check.ts";
import { notHeldText } from "../results/not-held.ts";
import { replyText } from "../results/built.ts";
import { CLOSED_WITH_MISMATCH } from "../results/finish.ts";
import { keep, type Line } from "../results/text.ts";
import type { ChangeLine, ClaimedLine, ClaimReport } from "./report.ts";
import type { LineAt } from "./types.ts";

/** "a", "a and b", "a, b and c". */
export function listed(items: readonly string[]): string {
  if (items.length <= 1) return items[0] ?? "";
  return `${items.slice(0, -1).join(", ")} and ${items.at(-1) ?? ""}`;
}

export type NotAccepted = Exclude<ClaimReport, { k: "accepted" }>;

function fixLine(missed: readonly string[], lineOf: ReadonlyMap<string, LineAt>): Line {
  const at = missed.flatMap((a) => (lineOf.has(a) ? [lineOf.get(a)?.line ?? 0] : []));
  const back =
    at.length === 0
      ? "put it back"
      : `put ${at.length === 1 ? "line" : "lines"} ${listed(at.map(String))} back`;
  return keep(
    `fix: ${back} and call doc_save again, or add ${listed(missed.map((a) => `{${a}}`))} to changes`,
  );
}

/** What the turn a last mismatch closed saved, in the typed finish's sentence: the version, or why nothing. */
function closedText(c: Extract<ClaimReport, { k: "closed" }>): string {
  if (c.version !== null) return `${CLOSED_WITH_MISMATCH} · saved as version ${c.version}`;
  const why = c.failedChecks ? "the changes failed ao's checks" : "the turn changed nothing";
  return `${CLOSED_WITH_MISMATCH} · nothing was saved: ${why}`;
}

/** The claim's last line: accepted, closed at its last attempt, or not accepted with an attempt left. */
function verdictLine(c: ClaimReport): Line {
  if (c.k === "accepted")
    return keep(
      `claim: accepted${c.version === null ? "" : ` · saved as version ${c.version}`} · this turn is saved`,
    );
  return keep(`claim: not accepted · ${c.k === "closed" ? closedText(c) : leftOf(c)}`);
}

export function claimLines(c: ClaimReport, lines: readonly ChangeLine[]): Line[] {
  if (c.k === "accepted") return [verdictLine(c)];
  const out = mismatchLines(c, lines);
  return c.k === "mismatch" ? out : [...out, verdictLine(c)];
}

/** How a line whose ↳ lines the turn wrote is claimed: a comment or a review has no line of its own. */
function attachedLine(a: ClaimedLine): Line {
  const phrase = a.text === null ? "" : `, such as "${a.text.split(" ").slice(0, 3).join(" ")}"`;
  return keep(
    `claim: a ↳ line is claimed by the line it is under: {${a.anchor}} with a phrase of that line's text${phrase}`,
  );
}

/** A phrase its line does not hold, as doc.finish says it, and what the ↳ lines written under it read. */
function notHeldLine(
  m: Extract<ClaimMismatch, { kind: "claimed_text_not_in_block" }>,
  line: ClaimedLine | undefined,
): Line {
  const attached = line?.attached ?? [];
  const under =
    attached.length === 0
      ? ""
      : `; your ↳ ${attached.length === 1 ? "line under it reads" : "lines under it read"} ${listed(attached.map((a) => `"${a}"`))}`;
  return keep(`claim: ${notHeldText(m.anchor, m.now, line?.text ?? null, under)}`);
}

/** Each mismatch in the claims check's words, a missed change first; a fix only while an attempt is left. */
function mismatchLines(c: NotAccepted, lines: readonly ChangeLine[]): Line[] {
  const lineOf = new Map(
    lines.flatMap((l) =>
      "anchor" in l && l.anchor !== null ? [[l.anchor as string, l.at] as const] : [],
    ),
  );
  const out: Line[] = [];
  const missed = c.mismatches.flatMap((m) => (m.kind === "changed_not_claimed" ? [m.anchor] : []));
  if (missed.length > 0) {
    const named =
      c.named.length === 0
        ? "no block"
        : `${listed(c.named.map((a) => (a === "+" ? '"+"' : `{${a}}`)))} only`;
    out.push(
      keep(
        `claim: your changes name ${named}. ${listed(missed.map((a) => `{${a}}`))} changed and your claim does not name ${missed.length === 1 ? "it" : "them"}.`,
      ),
    );
    if (c.k === "mismatch") out.push(fixLine(missed, lineOf));
  }
  const quoted = new Set<string>();
  for (const m of c.mismatches)
    if (m.kind === "claimed_text_not_in_change")
      // The folder's only claim by text is "+": its text is in no line the turn added.
      out.push(keep(`claim: no line you added holds "${m.now}"`));
    else if (m.kind === "claimed_text_not_in_block") {
      quoted.add(m.anchor);
      const line = c.lines.find((l) => l.anchor === m.anchor);
      out.push(notHeldLine(m, line));
    } else if (m.kind !== "changed_not_claimed") out.push(keep(`claim: ${mismatchText(m)}`));
  const hints = c.lines.filter((l) => l.attached.length > 0 && !quoted.has(l.anchor));
  return [...out, ...hints.map(attachedLine)];
}

export const leftOf = (c: NotAccepted): string =>
  c.k === "mismatch" && c.attemptsLeft === 1 ? "1 attempt left" : "no attempt left";

/**
 * The last line of a built closing save (built.ts): saved with the reply to write, or one correction left. A later
 * save is kept too, which the line says, so a fix left to make is made and not reported as lost.
 */
export function builtEnd(c: ClaimReport): string {
  if (c.k === "mismatch") return "END not closed · 1 correction left";
  const saved =
    c.k === "accepted" || c.version !== null ? "the document is saved" : "nothing was saved";
  return `END ${c.k === "accepted" ? "applied" : "closed"} · ${saved} · to change more, edit and call doc_save again · else ${replyText("with no anchors")}`;
}
