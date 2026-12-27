// A numbered list of a Word file that goes on counting under a new heading, where each heading's steps should start at 1.
// A file that numbered through before, or that does so on purpose, keeps its way.
import { countedOn, cut, stoodCounted, type Finding } from "@agentic-office/service/ao/check";
import type { WordLook } from "./parts.ts";

const NAMED = 4;

export function countingFindings(at: WordLook): Finding[] {
  const { was } = at;
  const now = countedOn(at.now, was === null);
  if (now.starts.length === 0 || now.meant || (was !== null && countedOn(was, false).starts.length > 0)) return [];
  // The steps of one list, which a heading parts now, may be meant to keep their numbers.
  const starts = was === null ? now.starts : now.starts.filter((s) => !stoodCounted(was, s));
  if (starts.length === 0) return [];
  const named = starts.slice(0, NAMED).map((s, k) => `"${cut(s.heading, 40)}"${k === 0 ? " starts" : ""} at ${s.number}`);
  const more = starts.length - NAMED;
  const all = more > 0 ? [...named, `${more} more`] : named;
  const one = starts.length === 1;
  const said = all.length === 1 ? all.join("") : `${all.slice(0, -1).join(", ")} and ${all.at(-1) ?? ""}`;
  return [
    {
      key: `counting on ${starts.map((s) => s.heading).join("|")}`,
      at: "the text",
      seen: `a numbered list goes on counting under ${one ? "a new heading" : "new headings"}: ${said}`,
      fix: `Start it at 1 ${one ? "there" : "under each"}: a w:num of its own${one ? "" : " for each"}, with a w:startOverride of 1`,
      rank: 1,
    },
  ];
}
