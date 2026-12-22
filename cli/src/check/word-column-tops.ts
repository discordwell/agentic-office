// A column of a Word file's text that begins a line lower than the one beside it.
import { columnTops, type Finding } from "@agentic-office/service/ao/check";
import { fresh, type WordLook } from "./parts.ts";

export const columnTopFindings = (at: WordLook): Finding[] =>
  fresh(at, (doc) => {
    const tops = columnTops(doc);
    if (tops.length === 0) return [];
    const one = tops.length === 1;
    const names = tops.map((t) => `"${t}"`).join(" and ");
    return [
      {
        key: `column top ${names}`,
        at: `the column${one ? "" : "s"} that begin${one ? "s" : ""} with ${names}`,
        seen: `an empty line stands above ${one ? "it, so it begins" : "each, so they begin"} lower than the column before, since the column break ends the paragraph before ${one ? "it" : "them"}`,
        fix: `Put the column break into the paragraph of ${one ? "those words" : "those words, each"}, before its first word`,
        rank: 3,
      },
    ];
  });
