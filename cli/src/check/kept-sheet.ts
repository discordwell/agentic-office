// Whether a workbook of another name is an edit of one at all: a new one that only takes figures from a given one keeps
// none of its sheets, and held against it each of them would be "gone", while the given file still stands there.
import { keepsASheet } from "@agentic-office/service/ao/check";
import { readBook } from "@agentic-office/service/ao/found";

/** A workbook ao cannot read is held against the other, as its check says what is wrong with it. */
export function keepsSheetOf(old: Uint8Array, now: Uint8Array): boolean {
  const [was, is] = [readBook(old), readBook(now)];
  return typeof was === "string" || typeof is === "string" || keepsASheet(was.model, is.model);
}
