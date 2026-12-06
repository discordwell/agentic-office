// doc.review's wire input as the core's review_revisions op: exactly one selection (keys, an author with or without
// one turn's date, or all), each key in the registry's form. A list is a read and never reaches here.
import type { InputIssue, RefusalReason, ReviewInput } from "@agentic-office/contracts";
import type { ReviewRevisions, ReviewSelector, RevisionKey } from "@agentic-office/types";

const KEY = /^rev:-?\d+$/u;

const issue = (path: string, problem: string, expected: string, didYouMean: string | null) => ({
  path,
  problem,
  expected,
  didYouMean,
});

function selectorOf(input: ReviewInput): ReviewSelector | InputIssue {
  const keys = input.keys ?? [];
  const chosen = [keys.length > 0, input.author !== undefined, input.all === true].filter(Boolean);
  if (chosen.length !== 1)
    return issue(
      "",
      chosen.length === 0 ? "no selection" : "more than one selection",
      "exactly one of keys, author (with date for one turn) or all: true",
      null,
    );
  if (input.date !== undefined && input.author === undefined)
    return issue("date", "date without author", "author with date, for one turn", null);
  for (const [k, key] of keys.entries())
    if (!KEY.test(key)) {
      const digits = key.match(/-?\d+/u)?.[0];
      return issue(
        `keys[${k}]`,
        `${JSON.stringify(key)} is not a revision key`,
        "a key as doc.review lists it, such as rev:12",
        digits === undefined ? null : `rev:${digits}`,
      );
    }
  if (keys.length > 0) return { by: "keys", keys: keys as RevisionKey[] };
  if (input.author !== undefined)
    return input.date === undefined
      ? { by: "author", author: input.author }
      : { by: "turn", author: input.author, date: input.date };
  return { by: "all" };
}

/** The op an accept or reject sends, or invalid_input naming what to fix. */
export function reviewOp(
  input: ReviewInput,
):
  | { readonly ok: true; readonly op: ReviewRevisions }
  | { readonly ok: false; readonly reason: RefusalReason } {
  const fail = (i: InputIssue): { ok: false; reason: RefusalReason } => ({
    ok: false,
    reason: { code: "invalid_input", issues: [i] },
  });
  if (input.action === "list")
    return fail(issue("action", "a list decides nothing", '"accept" or "reject"', null));
  if (input.base === undefined)
    return fail(issue("base", "missing", "the draft number from your latest result", null));
  const select = selectorOf(input);
  if (!("by" in select)) return fail(select);
  return { ok: true, op: { op: "review_revisions", choice: input.action, select } };
}
