// A page number typed as a figure in a Word file's header or footer, where every page shows the same.
import { typedPage, type Finding } from "@agentic-office/service/ao/check";
import { fresh, type WordLook } from "./parts.ts";

export const typedPageFindings = (at: WordLook): Finding[] =>
  fresh(at, (doc) => {
    const typed = typedPage(doc);
    if (typed === null) return [];
    return [
      {
        key: `typed page ${typed.at}`,
        at: `the ${typed.at}`,
        seen: `"${typed.words}" is typed there, so every page shows that same number`,
        fix: "Put a PAGE field in place of the figure, and a NUMPAGES field in place of a count of the pages",
        rank: 1,
      },
    ];
  });
