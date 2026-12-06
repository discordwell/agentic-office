import { describe, expect, it } from "vitest";
import { NEXT_STEP, REFUSAL_CODES } from "../../../codes.ts";
import type { RefusalReason } from "../../../refusal.ts";
import { folderNextStep } from "../../tool.ts";
import { FOLDER_PROBLEM_CODES, type FolderProblemCode } from "../../types.ts";

/** Each code, its step, and what the step asks. */
const SPEC_TABLE: readonly (readonly [FolderProblemCode, string, string])[] = [
  ["line_unparsed", "fix_input_and_resend", "the nearest form it could be"],
  ["anchor_unknown", "choose_candidate", "with the nearest issued anchors"],
  ["anchor_twice", "fix_input_and_resend", "keep it on one line"],
  ["anchor_dropped", "choose_candidate", "both candidates' texts; put the right anchor back"],
  ["moved", "fix_input_and_resend", "put it back, or delete it and write it as a new line"],
  ["read_only_changed", "fix_input_and_resend", "paste it back"],
  ["not_expressible", "fix_input_and_resend", "restore it and list the ask in notDone"],
  ["markup_unclosed", "fix_input_and_resend", "write \\* for a literal asterisk"],
  ["table_shape", "fix_input_and_resend", "a row's cells as the table has them"],
  ["no_model_block", "fix_input_and_resend", "the plain line as instead"],
  ["outcome_with_changes", "fix_input_and_resend", 'undo them, or send "edited"'],
  ["edit_failed_open", "fix_input_and_resend", "redo it, or list it in notDone"],
  ["reapply_displaced", "ask_user", "leave it"],
  ["folder_unchanged", "fix_input_and_resend", "call doc_save again"],
  ["claim_invalid", "fix_input_and_resend", "the claim's issues, as invalid_input"],
  ["displaced", "fix_input_and_resend", "read the file again; decide from the person's text"],
  ["turn_saved", "stop", "say in your reply what was not saved"],
  ["core", "the reason's own step", "the core's reason, mapped to the line"],
];

/** A code's step. core: whether every core reason keeps its own step, and a core problem with no reason stops. */
function stepOf(code: FolderProblemCode): string {
  if (code !== "core") return folderNextStep({ code, reason: null });
  const own = REFUSAL_CODES.every(
    (r) => folderNextStep({ code, reason: { code: r } as RefusalReason }) === NEXT_STEP[r],
  );
  return own && folderNextStep({ code, reason: null }) === "stop"
    ? "the reason's own step"
    : "not the reason's own step";
}

describe("the step after each folder problem", () => {
  it("problem steps: the table names every code once, and only FolderProblemCode's", () => {
    expect(SPEC_TABLE.map(([code]) => code).sort()).toEqual([...FOLDER_PROBLEM_CODES].sort());
  });

  it.each(SPEC_TABLE)("problem steps: %s maps to %s (%s)", (code, step) => {
    expect(stepOf(code)).toBe(step);
  });
});
