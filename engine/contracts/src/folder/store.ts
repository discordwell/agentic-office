import type { FileId } from "@agentic-office/types";
import type { FolderFile } from "./types.ts";

export interface FolderStore {
  /** Every file of the document's folder as it is now. */
  read(doc: FileId): Promise<readonly FolderFile[]>;
  /** Each file through a temporary name and a rename, so a reader sees the old file or the new one, never part. */
  write(doc: FileId, files: readonly FolderFile[]): Promise<void>;
}
