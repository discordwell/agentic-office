// A Word file's list of contents that is typed words, with no page beside its entries, though the pages are numbered.
import { plainContents, type Finding } from "@agentic-office/service/ao/check";
import { fresh, type WordLook } from "./parts.ts";

export const plainContentsFindings = (at: WordLook): Finding[] =>
  fresh(at, (doc) => {
    const entries = plainContents(doc);
    if (entries === null) return [];
    return [
      {
        key: "contents typed plain",
        at: "the contents list",
        seen: `its ${entries} entries are typed words with no page numbers, in a file whose pages are numbered`,
        fix: "Make it a TOC field that holds its entries, each with its page: Word fills an empty one only when it is asked to",
        rank: 2,
      },
    ];
  });
