// The folder session: composed over a DocSession's public doors, `trial`, `apply` and `finish`, so the folder adds no
// second write path. The driver's edit notices and the folder checker's statements cross a process, so each
// has a schema.
import { z } from "zod";
import { CallIdSchema, type Schema, type Unknown } from "@agentic-office/tools";
import type { CallId } from "@agentic-office/types";
import type { DocTurnCheck } from "../core.ts";
import type { PersonChangeNote } from "../projection.ts";
import { EDIT_ERRORS, EDIT_TOOLS, FailedEditSchema, type FailedEdit } from "./failed-edit.ts";
import { LineAtSchema, type LineAt, type SaveResult } from "./types.ts";

/** A file tool call on a folder file as the driver saw its result: the `folder.edit_seen` message. */
export interface EditSeen {
  readonly call: CallId;
  readonly tool: FailedEdit["tool"];
  readonly file: string;
  readonly old: string | null;
  readonly fresh: string | null;
  /** null: the call succeeded. */
  readonly failed: FailedEdit["error"] | null;
}
export interface FolderSession {
  /** doc_save. */
  save(input: unknown, call: CallId): Promise<SaveResult>;
  /** The PreToolUse hook's call before each file tool: a person's version levelled into the folder. */
  sync(): Promise<readonly PersonChangeNote[]>;
  editSeen(e: EditSeen): void;
  /** The folder's checker, beside the engine's. */
  turnCheck(): Promise<DocTurnCheck>;
  /** Forwarded to DocSession.clientUnknown. */
  clientUnknown(call: CallId, cause: Unknown["cause"]): Promise<void>;
}
/** The folder checker's closed catalogue. */
export type FolderStatement =
  | { readonly kind: "folder.unsaved"; readonly at: readonly LineAt[] }
  | { readonly kind: "folder.edit_failed"; readonly edits: readonly FailedEdit[] };

export const EditSeenSchema: Schema<EditSeen> = z.strictObject({
  call: CallIdSchema,
  tool: z.enum(EDIT_TOOLS),
  file: z.string(),
  old: z.nullable(z.string()),
  fresh: z.nullable(z.string()),
  failed: z.nullable(z.enum(EDIT_ERRORS)),
});
export const FolderStatementSchema: Schema<FolderStatement> = z.union([
  z.strictObject({ kind: z.literal("folder.unsaved"), at: z.array(LineAtSchema).min(1) }),
  z.strictObject({
    kind: z.literal("folder.edit_failed"),
    edits: z.array(FailedEditSchema).min(1),
  }),
]);
