// A Word file as it is now against the file as it was: what the engine's check finds in the two files.
import { DEFAULT_LIMITS, openPackage } from "@agentic-office/service/core";
import { wordAlone, wordChange, wordUntrue } from "@agentic-office/service/ao/check";
import { today } from "../left-untrue.ts";
import type { Part } from "./parts.ts";
import { unopened } from "./say.ts";

/** The parts of a Word file's check. `old`: the file as it was, null where none is known. */
export function wordParts(old: Uint8Array | null, bytes: Uint8Array): Part[] {
  const now = openPackage(bytes, DEFAULT_LIMITS);
  if (!now.ok) return [() => [unopened("Word", now.refusal.detail)], () => []];
  const was = old === null ? null : openPackage(old, DEFAULT_LIMITS);
  if (was?.ok !== true) return [() => wordAlone(now.doc), () => []];
  return [() => wordChange(was.doc, now.doc), () => wordUntrue(was.doc, now.doc, today())];
}
