// A picture is the same picture by its bytes: its part's name changes with whoever writes the file.
import type { OpenDocument } from "@agentic-office/contracts";
import type { PartName } from "@agentic-office/types";
import { crc32, partBytes, relationshipsOf } from "../../core/index.ts";

/** Its length and checksum; "" for none or one that cannot be read. */
export function mediaSign(doc: OpenDocument, part: PartName | null): string {
  const bytes = part === null ? undefined : partBytes(doc, part);
  return bytes?.ok === true ? `${bytes.bytes.length}:${crc32(bytes.bytes)}` : "";
}

/** The part a relationship of `from` leads to, or null. */
export const partAt = (doc: OpenDocument, from: PartName, rel: string | null): PartName | null =>
  relationshipsOf(doc, from).find((r) => r.id === rel)?.part ?? null;
