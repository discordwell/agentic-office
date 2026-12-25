// The typed numbers of a Word file's headings or captions that count wrong, as a part put in or taken out leaves them.
// A count that was off the same way in the old file is its writer's.
import { cut, typedCounts, type Finding, type TypedCount } from "@agentic-office/service/ao/check";
import { fresh, type WordLook } from "./parts.ts";

const NUMBER_ON = "Number them on in their order, and what the text refers to with them";

function lineOf({ of, before, at, number, without }: TypedCount): Finding {
  const place = { key: `typed count ${of} ${number} ${without?.[0] ?? "twice"}`, at: of === "heading" ? "the headings" : `the captions of each ${of}`, rank: 2 } as const;
  if (without === null) return { ...place, seen: `two in a row have the number ${number}, "${cut(before)}" and "${cut(at)}"`, fix: NUMBER_ON };
  const [first, last] = without;
  return {
    ...place,
    seen: `"${cut(at)}" comes after "${cut(before)}", with ${first === last ? `no ${first}` : `none of ${first} to ${last}`} between them`,
    fix: `${NUMBER_ON}, or say in your reply that they stay as they are`,
  };
}

/** One line for the headings and one for each kind of caption: who mends the first place numbers on from there. */
export const typedCountFindings = (at: WordLook): Finding[] => {
  const all = fresh(at, (doc) => typedCounts(doc).map(lineOf));
  return all.filter((f, i) => all.findIndex((g) => g.at === f.at) === i);
};
