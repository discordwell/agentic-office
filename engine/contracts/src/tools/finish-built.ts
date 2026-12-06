// doc.finish in built mode (built.ts): one schema for every format, since the record the tool answers with says what
// each format's changes are; it offers no list. withClosing puts it in place of
// any table's doc.finish.
import type { ToolManifest } from "@agentic-office/tools";
import { FinishInputBuiltSchema, type ClosingMode } from "../built.ts";
import { docFinish } from "./finish.ts";

export const docFinishBuilt: ToolManifest = { ...docFinish, input: FinishInputBuiltSchema };

/** A table's manifests under a closing mode: built mode's doc.finish in place of the stated one. */
export function withClosing(
  manifests: readonly ToolManifest[],
  closing: ClosingMode,
): readonly ToolManifest[] {
  return closing === "stated"
    ? manifests
    : manifests.map((m) => (m.name === docFinish.name ? docFinishBuilt : m));
}
