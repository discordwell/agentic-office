// doc_save's entry in the engine's table, and the step after each folder problem. ao's save is the folder's.
import { defineTool, type ToolManifest } from "@agentic-office/tools";
import { NEXT_STEP, type NextStep } from "../codes.ts";
import { FinishInputSchema, type FinishInput } from "../tools/inputs.ts";
import {
  SaveResultSchema,
  type FolderProblem,
  type FolderProblemCode,
  type SaveResult,
} from "./types.ts";

export const docSave: ToolManifest<FinishInput, SaveResult> = defineTool<FinishInput, SaveResult>({
  name: "doc.save",
  wireName: "doc_save",
  cli: { group: "doc", command: "save" },
  description: "",
  input: FinishInputSchema,
  output: SaveResultSchema,
  risk: "write",
  egress: "none",
  returnsFacts: false,
  owner: "office",
  test: "",
  evalFixture: "",
  realValueArgs: [],
});

type PlainStep = Exclude<NextStep, "send_corrected_call">;
/**
 * A fix is made in the folder and sent as one more doc_save, which is the core's fix_input_and_resend. `core` takes its
 * reason's step: folderNextStep.
 */
export const FOLDER_NEXT_STEP: { readonly [K in Exclude<FolderProblemCode, "core">]: PlainStep } = {
  line_unparsed: "fix_input_and_resend",
  anchor_unknown: "choose_candidate",
  anchor_twice: "fix_input_and_resend",
  anchor_dropped: "choose_candidate",
  moved: "fix_input_and_resend",
  read_only_changed: "fix_input_and_resend",
  not_expressible: "fix_input_and_resend",
  markup_unclosed: "fix_input_and_resend",
  table_shape: "fix_input_and_resend",
  no_model_block: "fix_input_and_resend",
  outcome_with_changes: "fix_input_and_resend",
  edit_failed_open: "fix_input_and_resend",
  reapply_displaced: "ask_user",
  folder_unchanged: "fix_input_and_resend",
  claim_invalid: "fix_input_and_resend",
  displaced: "fix_input_and_resend",
  // No save is refused turn_saved; the code stays so that recorded results still parse.
  turn_saved: "stop",
};

/** A core problem with no reason is a core fault. */
export function folderNextStep(p: Pick<FolderProblem, "code" | "reason">): PlainStep {
  return p.code === "core" ? NEXT_STEP[p.reason?.code ?? "core_fault"] : FOLDER_NEXT_STEP[p.code];
}
