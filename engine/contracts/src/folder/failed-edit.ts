// The failed edits the driver reports: a file tool call on a folder file that failed or was cancelled. They cross
// a process, so they have a schema.
import { z } from "zod";
import { CallIdSchema, type Schema } from "@agentic-office/tools";
import type { CallId } from "@agentic-office/types";

/** The file tools whose edits the driver reports. */
export const EDIT_TOOLS = ["Edit", "Write", "MultiEdit"] as const;
/** cancelled: the call was cancelled with a failed sibling of its message. */
export const EDIT_ERRORS = [
  "not_found",
  "not_unique",
  "not_read",
  "stale",
  "cancelled",
  "other",
] as const;
/** A file tool call on a folder file that failed or was cancelled. */
export interface FailedEdit {
  readonly call: CallId;
  readonly tool: (typeof EDIT_TOOLS)[number];
  readonly file: string;
  readonly old: string | null;
  readonly fresh: string | null;
  readonly error: (typeof EDIT_ERRORS)[number];
}

export const FailedEditSchema: Schema<FailedEdit> = z.strictObject({
  call: CallIdSchema,
  tool: z.enum(EDIT_TOOLS),
  file: z.string(),
  old: z.nullable(z.string()),
  fresh: z.nullable(z.string()),
  error: z.enum(EDIT_ERRORS),
});
