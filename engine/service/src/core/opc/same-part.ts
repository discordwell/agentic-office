// Whether a part or a whole file holds the same bytes in two documents, without inflating what was copied.
import type { OpenDocument } from "@agentic-office/contracts";
import { DEFAULT_LIMITS } from "./limits.ts";
import { openPackage, packageParts, partBytes, slotOf } from "./package.ts";
import { sameBytes, samePacked } from "./packed.ts";

/**
 * Whether the part holds the same bytes, uncompressed, in both documents: false when either lacks it or cannot be
 * read. A part neither edited shares its slot or its archive entry, and an entry copied into a saved package keeps its
 * compressed bytes, which inflate the same: those compare without inflating, as a write's checks compare every part.
 */
export function samePart(a: OpenDocument, b: OpenDocument, name: string): boolean {
  const [x, y] = [slotOf(a, name), slotOf(b, name)];
  if (x === undefined || y === undefined) return false;
  if (x.part === y.part || (x.data !== null && x.data === y.data)) return true;
  if (x.data === null && y.data === null && x.entry !== null && y.entry !== null)
    if (samePacked(x.entry, y.entry)) return true;
  const [bx, by] = [partBytes(a, name), partBytes(b, name)];
  return bx !== undefined && by !== undefined && bx.ok && by.ok && sameBytes(bx.bytes, by.bytes);
}

/** Whether two files are the same byte for byte, or two Office files with the same parts, however each program packed them. */
export function sameFile(a: Uint8Array, b: Uint8Array): boolean {
  if (sameBytes(a, b)) return true;
  const [x, y] = [a, b].map((f) => openPackage(f, DEFAULT_LIMITS, ["wordprocessing", "spreadsheet", "presentation"]));
  if (x?.ok !== true || y?.ok !== true) return false;
  const parts = packageParts(x.doc);
  return parts.length === packageParts(y.doc).length && parts.every((p) => samePart(x.doc, y.doc, p.name));
}
