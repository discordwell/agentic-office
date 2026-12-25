// Sentences of a Word file that name a table or figure of a number no caption has.
import { cut, listed, lostCaptions, type Finding, type LostCaption } from "@agentic-office/service/ao/check";
import type { WordLook } from "./parts.ts";

/** "1", "1 and 3", "1 to 4". */
const numbers = (all: readonly number[]): string => (all.length > 2 && (all.at(-1) ?? 0) - (all[0] ?? 0) === all.length - 1 ? `${all[0]} to ${all.at(-1)}` : listed(all.map(String)));

const lineOf = ({ named, sentence, of, has }: LostCaption): Finding => ({
  key: `lost caption ${named}`,
  at: `"${cut(sentence)}"`,
  seen: `the file has no caption "${named}", only ${of} ${numbers(has)}`,
  fix: `Put right the number there, or say in your reply where ${named} is`,
  rank: 1,
});

/** One line for each caption that is missing. A file without any may hold them as pictures, before the change and after it. */
export function lostCaptionFindings({ was, now }: WordLook): Finding[] {
  const had = new Set(was === null ? [] : lostCaptions(was).map((l) => l.named));
  const all = lostCaptions(now).filter((l) => l.has.length > 0 && !had.has(l.named));
  return all.filter((l, i) => all.findIndex((m) => m.named === l.named) === i).map(lineOf);
}
