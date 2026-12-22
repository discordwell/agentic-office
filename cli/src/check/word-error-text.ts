// The error a Word file prints where a contents list, a reference or another field found nothing to show: "Error!
// Bookmark not defined." One finding for each place it can stand in, the list, the text, a header or a note, with the
// words beside the first ones. An error the old file prints as often is its owner's.
import { cut, errorTexts, type ErrorText, type Finding } from "@agentic-office/service/ao/check";
import type { WordLook } from "./parts.ts";

const NAMED = 3;

/** Those of `now` past as many as `was` held, the ones that stand beside other words than there first. */
function added(was: readonly ErrorText[], now: readonly ErrorText[]): readonly ErrorText[] {
  const had = new Set(was.map((e) => e.beside));
  const more = now.length - was.length;
  return more <= 0 ? [] : [...now.filter((e) => !had.has(e.beside)), ...now.filter((e) => had.has(e.beside))].slice(0, more);
}

/** `"Fees", "Boats" and 2 more`, "" where no words stand beside them. */
function besides(all: readonly ErrorText[]): string {
  const words = [...new Set(all.map((e) => e.beside).filter((w) => /\p{L}/u.test(w)))];
  const more = words.length - NAMED;
  return `${words.slice(0, NAMED).map((w) => `"${cut(w, 40)}"`).join(", ")}${more > 0 ? ` and ${more} more` : ""}`;
}

const PLACES = { text: "the text", header: "a header or footer", note: "a note" } as const;

function finding(all: readonly ErrorText[]): Finding {
  const [first] = all as readonly [ErrorText];
  const [words, one] = [besides(all), all.length === 1];
  const text = `"${cut(first.text, 60)}"`;
  if (first.of === "list")
    return {
      key: "errortext list",
      at: "the contents list",
      seen: `${one ? "an entry prints" : `${all.length} entries print`} ${text} where the page number goes${words === "" ? "" : `: ${words}`}`,
      fix: "Write its entries again from the headings, each with its page",
      rank: 1,
    };
  return {
    key: `errortext ${first.of} ${first.in}`,
    at: PLACES[first.in],
    seen: `it prints ${text}${one ? "" : ` in ${all.length} places`}${words === "" ? "" : `${one ? " in" : ":"} ${words}`}`,
    fix: first.of === "field" ? "Write the number or the words of the place it means there, and lead its field to a bookmark that is in the file" : "Write the number or the words it stands for there",
    rank: 1,
  };
}

export function errorTextFindings(at: WordLook): Finding[] {
  const kind = (e: ErrorText): string => `${e.of === "list" ? "list" : e.in} ${e.of}`;
  const was = Map.groupBy(at.was === null ? [] : errorTexts(at.was), kind);
  return [...Map.groupBy(errorTexts(at.now), kind)].flatMap(([k, now]) => {
    const all = added(was.get(k) ?? [], now);
    return all.length === 0 ? [] : [finding(all)];
  });
}
