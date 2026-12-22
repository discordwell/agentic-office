// Words of a Word file that hold a soft hyphen as a character, which Word shows as a hyphen wherever they stand: one line
// for all of them. Those of the old file are its owner's.
import { cut, softHyphenated, type Finding } from "@agentic-office/service/ao/check";
import type { WordLook } from "./parts.ts";

const NAMED = 3;

export function softHyphenFindings(at: WordLook): Finding[] {
  const had = new Set(at.was === null ? [] : softHyphenated(at.was));
  const now = softHyphenated(at.now).filter((w) => !had.has(w));
  if (now.length === 0) return [];
  const words = [...new Set(now)];
  const more = words.length - NAMED;
  return [{
    key: "soft hyphens",
    at: "the text",
    seen: `${words.slice(0, NAMED).map((w) => `"${cut(w, 40)}"`).join(", ")}${more > 0 ? ` and ${more} more` : ""} ${words.length === 1 ? "holds" : "hold"} a soft hyphen as a character (U+00AD), which Word shows as a hyphen in the middle of a line too`,
    fix: "Write Word's own mark in its place, <w:softHyphen/> between two w:t of the run, or take it out",
    rank: 1,
  }];
}
