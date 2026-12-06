// The Word arm switches: one parsed value of an arm file's [domain.doc] table reaches the session's handlers
// (DocPolicy.docArm) and how a refusal renders. surfaceFor gives the engine's table, which ao reads for the operations
// its folder expresses and createDocTools binds by name.
import { z } from "zod";
import type { Schema, ToolManifest } from "@agentic-office/tools";
import { DOC_TOOLS } from "./tools/index.ts";

export interface DocArmSwitches {
  /** T1 edit-by-text: doc.edit may name its text with no anchor. */
  readonly editTargets: "anchor" | "anchor_or_text";
  /** T2 finish-with-writes: doc.finish may go in the message of the writes it claims. */
  readonly finishWithWrites: boolean;
  /** T3 batch-prompt: one sentence that asked for independent writes in one message. */
  readonly batchSentence: boolean;
  /** T4 tight-descriptions. */
  readonly descriptions: "full" | "tight";
  /** bare-refusal: a refusal rendered as its first line, its code and its END line. */
  readonly refusals: "full" | "bare";
  /** Marks in the line view: lines show bold, italic and the other run marks, and writes take them. */
  readonly lineMarks: boolean;
}

/** cc-mcp's switches: what every caller that names no arm gets. */
export const CONTROL_SWITCHES: DocArmSwitches = {
  editTargets: "anchor",
  finishWithWrites: false,
  batchSentence: false,
  descriptions: "full",
  refusals: "full",
  lineMarks: true,
};

/** The switches that change the text the model reads. bare-refusal changes only how a refusal renders. */
const TEXT_SWITCHES = ["editTargets", "finishWithWrites", "batchSentence", "descriptions"] as const;

/**
 * An arm file's [domain.doc] table: a missing key takes CONTROL_SWITCHES' value, an unknown key is refused. Two text
 * switches together are refused too.
 */
export const DocArmSwitchesSchema: Schema<DocArmSwitches> = z
  .strictObject({
    editTargets: z.enum(["anchor", "anchor_or_text"]).default(CONTROL_SWITCHES.editTargets),
    finishWithWrites: z.boolean().default(CONTROL_SWITCHES.finishWithWrites),
    batchSentence: z.boolean().default(CONTROL_SWITCHES.batchSentence),
    descriptions: z.enum(["full", "tight"]).default(CONTROL_SWITCHES.descriptions),
    refusals: z.enum(["full", "bare"]).default(CONTROL_SWITCHES.refusals),
    lineMarks: z.boolean().default(CONTROL_SWITCHES.lineMarks),
  })
  .refine((s) => TEXT_SWITCHES.filter((k) => s[k] !== CONTROL_SWITCHES[k]).length <= 1, {
    message: `at most one of ${TEXT_SWITCHES.join(", ")} differs from the control`,
  });

/** The Word session's table, for an arm. */
interface DocSurface {
  /** DOC_TOOLS, in order. */
  readonly manifests: readonly ToolManifest[];
  /** Always empty: the engine's table carries no text. */
  readonly instructions: string;
}

/** The engine's Word table, whatever the switches. */
export function surfaceFor(_switches: DocArmSwitches): DocSurface {
  return { manifests: DOC_TOOLS, instructions: "" };
}
