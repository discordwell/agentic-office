// The folder session: composed over a DocSession's public doors, `trial`, `apply` and `finish`, so the folder adds no
// second write path. The driver's edit notices and the folder checker's statements cross a process, so each
// has a schema.
import type { Unknown } from "@agentic-office/tools";
import type { CallId } from "@agentic-office/types";
import type { DocTurnCheck } from "../core.ts";
import type { PersonChangeNote } from "../projection.ts";
import type { FailedEdit } from "./failed-edit.ts";
import type { LineAt, SaveResult } from "./types.ts";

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
  /** The folder's checker, beside the engine's. */
  turnCheck(): Promise<DocTurnCheck>;
  /** Forwarded to DocSession.clientUnknown. */
  clientUnknown(call: CallId, cause: Unknown["cause"]): Promise<void>;
}
/** The folder checker's closed catalogue. */
export type FolderStatement =
  | { readonly kind: "folder.unsaved"; readonly at: readonly LineAt[] }
  | { readonly kind: "folder.edit_failed"; readonly edits: readonly FailedEdit[] };
