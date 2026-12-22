// A page number of a Word file's header or footer in another size than the words it stands among.
import { numberSizes, type Finding } from "@agentic-office/service/ao/check";
import { fresh, type WordLook } from "./parts.ts";

export const numberSizeFindings = (at: WordLook): Finding[] =>
  fresh(at, (doc) => {
    const all = numberSizes(doc);
    const [first] = all;
    if (first === undefined) return [];
    const where = [...new Set(all.map((x) => `the ${x.at}`))].join(" and ");
    return [
      {
        key: `number size ${where}`,
        at: where,
        seen: `the page number stands there in ${first.number} pt among words of ${first.words} pt`,
        fix: "Give the run in the page number's field the size of those words",
        rank: 3,
      },
    ];
  });
