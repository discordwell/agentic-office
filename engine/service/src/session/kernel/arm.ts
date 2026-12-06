// The document whose arm switches a call reads: the one the call names. A host serves one arm, so a call that names no
// document it can resolve reads the session's first one's; the format reads its switches.
import {
  FinishInputSchema,
  FinishInputWithWritesSchema,
  type FinishInputWithWrites,
} from "@agentic-office/contracts";
import type { FileId } from "@agentic-office/types";
import { documents, resolveDoc } from "./docs.ts";
import type { WireSchema } from "./input.ts";
import type { KernelState, Parts } from "./state.ts";

export async function armFile<X extends Parts>(
  s: KernelState<X>,
  raw: unknown,
): Promise<FileId | null> {
  const doc =
    typeof raw === "object" && raw !== null && "doc" in raw && typeof raw.doc === "string"
      ? raw.doc.trim()
      : undefined;
  const named = await resolveDoc(s, doc);
  if (named.ok) return named.file;
  return (await documents(s))[0]?.file ?? null;
}

/** doc.finish's wire schema: T2's lets a claimed change leave out its anchor. */
export const finishSchema = (withWrites: boolean): WireSchema<FinishInputWithWrites> =>
  withWrites ? FinishInputWithWritesSchema : FinishInputSchema;
