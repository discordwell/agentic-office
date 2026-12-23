// A page number typed as a figure in a Word file's header or footer, where every page shows the same, alone or before
// the field that counts.
import { doubledPage, typedPage, type Finding } from "@agentic-office/service/ao/check";
import { fresh, type WordLook } from "./parts.ts";

export const typedPageFindings = (at: WordLook): Finding[] =>
  fresh(at, (doc) => {
    const [typed, doubled] = [typedPage(doc), doubledPage(doc)];
    if (doubled !== null) {
      const word = doubled.words.replace(/\d+$/u, "");
      return [{ key: `doubled page ${doubled.at}`, at: `the ${doubled.at}`, seen: `"${doubled.words}" stands before the page number: the number it showed was typed behind the words as well, on every page`, fix: `Write "${word}" there, and leave the PAGE field as it is`, rank: 1 }];
    }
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
