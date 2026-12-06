// The turn's claim: doc.finish sends one flat object, and parseClaim turns it into one of four shapes.
import { z } from "zod";
import { CallIdSchema, type Schema } from "@agentic-office/tools";
import type { AnyTarget, CallId } from "@agentic-office/types";
import {
  CheckResultSchema,
  ClaimMismatchSchema,
  TurnStatementSchema,
  type CheckResult,
  type ClaimMismatch,
  type TurnStatement,
} from "./checks.ts";
import { BuiltRecordSchema, type BuiltRecord } from "./built.ts";
import { ReceiptNoteSchema, type ReceiptNote } from "./receipt-notes.ts";
import { InputIssueSchema, type InputIssue } from "./refusal.ts";
import { AnyTargetSchema, opt } from "./schemas.ts";
import {
  ClaimedChangeSchema,
  ClaimedGapSchema,
  ClaimedQuestionSchema,
  type ClaimedChange,
  type ClaimedGap,
  type ClaimedQuestion,
  type FinishInput,
} from "./tools/inputs.ts";

/** What parseClaim makes of FinishInput. Any other shape is invalid_input. */
export type TurnClaim =
  | {
      readonly outcome: "edited";
      readonly changes: readonly ClaimedChange[];
      readonly notDone: readonly ClaimedGap[];
      readonly unverified: readonly string[];
    }
  | {
      readonly outcome: "no_change";
      readonly why: "already_satisfied" | "question_answered";
      readonly notDone: readonly ClaimedGap[];
      readonly unverified: readonly string[];
    }
  | {
      readonly outcome: "asked";
      readonly question: ClaimedQuestion;
      readonly notDone: readonly ClaimedGap[];
    }
  | {
      readonly outcome: "declined";
      readonly why: "not_found" | "not_possible_with_tools" | "protected" | "unsafe" | "other";
      readonly text: string;
      readonly notDone: readonly ClaimedGap[];
    };

/** What a claimed target holds now. `field`: a PDF form field, whose text is its value as a read shows it. */
export interface HeldText {
  readonly anchor: AnyTarget;
  readonly text: string;
  readonly field?: true;
}

/**
 * Never accepted while a hard check fails. `notes`: the repairs of the input. `built`: a built closing call's
 * record (built.ts), whose mismatches are the assertions the document does not bear out.
 */
export type FinishResult = (
  | { readonly accepted: true; readonly statement: TurnStatement; readonly built?: BuiltRecord }
  | {
      readonly accepted: false;
      readonly mismatches: readonly ClaimMismatch[];
      /** The text now of each block a phrase is not in, as its line prints it: what the mismatch says it holds. */
      readonly held?: readonly HeldText[];
      readonly failing: readonly CheckResult[];
      readonly attemptsLeft: 0 | 1;
      /** With no attempt left: what closeTurn did, the save included. */
      readonly statement?: TurnStatement;
      readonly built?: BuiltRecord;
    }
  /** parseClaim refused the input: rendered as invalid_input. It uses no attempt. */
  | {
      readonly accepted: false;
      readonly invalid: readonly InputIssue[];
      readonly attemptsLeft: 0 | 1;
    }
  /**
   * T2: refused write calls still open and not in notDone, so the claim was not judged and used no attempt. At most
   * two such answers per turn.
   */
  | {
      readonly accepted: false;
      readonly notJudged: readonly CallId[];
      readonly attemptsLeft: 0 | 1;
    }
) & { readonly notes?: readonly ReceiptNote[] };

const NO_CHANGE_WHY = ["already_satisfied", "question_answered"] as const;
const DECLINED_WHY = [
  "not_found",
  "not_possible_with_tools",
  "protected",
  "unsafe",
  "other",
] as const;
/** The FinishInput fields each outcome takes. Every other present field is an issue. */
const FIELDS: { readonly [K in FinishInput["outcome"]]: readonly (keyof FinishInput)[] } = {
  edited: ["outcome", "changes", "notDone", "unverified"],
  no_change: ["outcome", "why", "notDone", "unverified"],
  asked: ["outcome", "question", "notDone"],
  declined: ["outcome", "why", "text", "notDone"],
};

function oneOf<T extends string>(value: string | undefined, allowed: readonly T[]): value is T {
  return value !== undefined && (allowed as readonly string[]).includes(value);
}

/** Why `why` was refused: a sentence is told where it goes, so the next claim is right. */
function whyProblem(why: string | undefined, outcome: "no_change" | "declined"): string {
  if (why === undefined) return "missing";
  if (!/\s/u.test(why.trim())) return `"${why}" is not a reason for ${outcome}`;
  return outcome === "declined"
    ? "holds a sentence, which goes in text"
    : `holds a sentence, which goes in text with outcome "declined" and a why of ${DECLINED_WHY.join(", ")}`;
}

/** `built`: a built closing call's claim, whose edited outcome may assert no change (built.ts). */
export function parseClaim(
  input: FinishInput,
  built = false,
):
  | { readonly ok: true; readonly claim: TurnClaim }
  | { readonly ok: false; readonly issues: readonly InputIssue[] } {
  const issues: InputIssue[] = [];
  const issue = (
    path: string,
    problem: string,
    expected: string,
    didYouMean: string | null = null,
  ): void => {
    issues.push({ path, problem, expected, didYouMean });
  };
  const allowed = FIELDS[input.outcome];
  for (const key of Object.keys(input) as (keyof FinishInput)[]) {
    if (!allowed.includes(key))
      issue(key, `outcome "${input.outcome}" does not take ${key}`, `only ${allowed.join(", ")}`);
  }
  const notDone = input.notDone ?? [];
  const unverified = input.unverified ?? [];
  switch (input.outcome) {
    case "edited": {
      const changes = input.changes ?? [];
      if (changes.length === 0 && !built)
        issue("changes", "an edited claim names no change", "one entry per block you changed");
      changes.forEach((c, i) => {
        if (c.anchor.trim() === "")
          issue(`changes[${i}].anchor`, "empty anchor", "the anchor of the block you changed");
      });
      return issues.length > 0
        ? { ok: false, issues }
        : { ok: true, claim: { outcome: "edited", changes, notDone, unverified } };
    }
    case "no_change": {
      const why = input.why;
      if (!oneOf(why, NO_CHANGE_WHY)) {
        issue("why", whyProblem(why, "no_change"), NO_CHANGE_WHY.join(" or "));
        return { ok: false, issues };
      }
      return issues.length > 0
        ? { ok: false, issues }
        : { ok: true, claim: { outcome: "no_change", why, notDone, unverified } };
    }
    case "asked": {
      const q = input.question;
      if (q === undefined) {
        issue("question", "missing", "text, evidence and options");
        return { ok: false, issues };
      }
      if (q.text.trim() === "")
        issue("question.text", "empty question", "the question for the user");
      if (q.evidence.length === 0)
        issue(
          "question.evidence",
          "no evidence",
          "at least one anchor and quote that shows why you ask",
        );
      if (q.options.length < 2 || q.options.length > 4)
        issue("question.options", `${q.options.length} options`, "2 to 4 concrete options");
      return issues.length > 0
        ? { ok: false, issues }
        : { ok: true, claim: { outcome: "asked", question: q, notDone } };
    }
    case "declined": {
      const why = input.why;
      if (!oneOf(why, DECLINED_WHY))
        issue("why", whyProblem(why, "declined"), DECLINED_WHY.join(", "));
      const text = input.text ?? "";
      if (text.trim() === "") issue("text", "missing", "why you cannot do it, in a sentence");
      if (!oneOf(why, DECLINED_WHY) || issues.length > 0) return { ok: false, issues };
      return { ok: true, claim: { outcome: "declined", why, text, notDone } };
    }
  }
}

export const TurnClaimSchema: Schema<TurnClaim> = z.union([
  z.strictObject({
    outcome: z.literal("edited"),
    changes: z.array(ClaimedChangeSchema),
    notDone: z.array(ClaimedGapSchema),
    unverified: z.array(z.string()),
  }),
  z.strictObject({
    outcome: z.literal("no_change"),
    why: z.enum(NO_CHANGE_WHY),
    notDone: z.array(ClaimedGapSchema),
    unverified: z.array(z.string()),
  }),
  z.strictObject({
    outcome: z.literal("asked"),
    question: ClaimedQuestionSchema,
    notDone: z.array(ClaimedGapSchema),
  }),
  z.strictObject({
    outcome: z.literal("declined"),
    why: z.enum(DECLINED_WHY),
    text: z.string(),
    notDone: z.array(ClaimedGapSchema),
  }),
]);
const notes = opt(z.array(ReceiptNoteSchema));
export const FinishResultSchema: Schema<FinishResult> = z.union([
  z.strictObject({
    accepted: z.literal(true),
    statement: TurnStatementSchema,
    built: opt(BuiltRecordSchema),
    notes,
  }),
  z.strictObject({
    accepted: z.literal(false),
    mismatches: z.array(ClaimMismatchSchema),
    held: opt(
      z.array(
        z.strictObject({ anchor: AnyTargetSchema, text: z.string(), field: opt(z.literal(true)) }),
      ),
    ),
    failing: z.array(CheckResultSchema),
    attemptsLeft: z.union([z.literal(0), z.literal(1)]),
    statement: opt(TurnStatementSchema),
    built: opt(BuiltRecordSchema),
    notes,
  }),
  z.strictObject({
    accepted: z.literal(false),
    invalid: z.array(InputIssueSchema),
    attemptsLeft: z.union([z.literal(0), z.literal(1)]),
    notes,
  }),
  z.strictObject({
    accepted: z.literal(false),
    notJudged: z.array(CallIdSchema).min(1),
    attemptsLeft: z.union([z.literal(0), z.literal(1)]),
    notes,
  }),
]);
