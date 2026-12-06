// A save's key for a repeat (Idempotency): the hash of its input and of the folder it reads, every file of every
// document. An applied save is kept under the key of the folder it left, so a resend over that folder finds it.
import { digest } from "@agentic-office/crypto/keyless";
import type { FileId } from "@agentic-office/types";

const hash = (text: string): string => digest("sha256", new TextEncoder().encode(text));

export function keyOf(
  input: unknown,
  docs: readonly {
    readonly doc: { readonly file: FileId };
    readonly agent: ReadonlyMap<string, string>;
  }[],
): string {
  const folder = docs.map((d) => [
    d.doc.file,
    [...d.agent].sort((a, b) => a[0].localeCompare(b[0])),
  ]);
  return `${hash(JSON.stringify(input) ?? "")}:${hash(JSON.stringify(folder))}`;
}
