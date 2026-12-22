import type { ValueInput } from "@agentic-office/types";

/** The words a typed value shows; null for a formula, whose words are not known until it is worked out. */
export function wordsOf(v: ValueInput): string | null {
  if (typeof v === "string") return v.startsWith("=") ? null : v;
  if (v === null || typeof v !== "object") return v === null ? "" : String(v);
  return "text" in v ? v.text : "date" in v ? v.date : String(v.number);
}
