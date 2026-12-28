// A save's key for a repeat (Idempotency): the hash of its input and of the folder it reads, every file of every
// document. An applied save is kept under the key of the folder it left, so a resend over that folder finds it.
import { digest } from "@agentic-office/crypto/keyless";
import type { FolderBase, FolderFile } from "@agentic-office/contracts/folder";
import type { FileId } from "@agentic-office/types";

const hash = (text: string): string => digest("sha256", new TextEncoder().encode(text));
/** A file's hash: the one it was laid out with, where the agent left it so. */
const hashIn = (files: readonly FolderFile[], path: string, text: string): string => {
  const file = files.find((f) => f.path === path);
  return file?.text === text ? `sha256:${file.sha256}` : hash(text);
};

export function keyOf(
  input: unknown,
  docs: readonly {
    readonly doc: { readonly file: FileId; readonly base: FolderBase };
    readonly agent: ReadonlyMap<string, string>;
  }[],
): string {
  const folder = docs.map((d) => [
    d.doc.file,
    [...d.agent].sort((a, b) => a[0].localeCompare(b[0])).map(([path, text]) => [path, hashIn(d.doc.base.files, path, text)]),
  ]);
  return `${hash(JSON.stringify(input) ?? "")}:${hash(JSON.stringify(folder))}`;
}
