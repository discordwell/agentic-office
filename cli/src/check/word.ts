// A Word file as it is now against the file as it was: what the engine's check finds in the two files.
import { DEFAULT_LIMITS, openPackage } from "@agentic-office/service/core";
import { wordAlone, wordChange, type Finding } from "@agentic-office/service/ao/check";
import { today } from "../left-untrue.ts";
import { unopened } from "./say.ts";

/** `old`: the file as it was, null where none is known. */
export function wordFound(old: Uint8Array | null, bytes: Uint8Array): Finding[] {
  const now = openPackage(bytes, DEFAULT_LIMITS);
  if (!now.ok) return [unopened("Word", now.refusal.detail)];
  const was = old === null ? null : openPackage(old, DEFAULT_LIMITS);
  return was?.ok === true ? wordChange(was.doc, now.doc, today()) : wordAlone(now.doc);
}
