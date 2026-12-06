// One folder file with its hash (FolderFile): what the store reads and the session writes.
import type { FolderFile } from "@agentic-office/contracts/folder";
import type { Sha256 } from "@agentic-office/types";
import { digest } from "@agentic-office/crypto/keyless";

export function folderFile(path: string, text: string, why: string | null): FolderFile {
  const sha256 = digest("sha256", new TextEncoder().encode(text)).slice("sha256:".length) as Sha256;
  return { path, editable: why === null, why, text, sha256 };
}

/** The file with this text, its hash computed again. */
export const withText = (f: FolderFile, text: string): FolderFile =>
  f.text === text
    ? f
    : { ...folderFile(f.path, text, f.why), ...(f.writable === true ? { writable: true } : {}) };
