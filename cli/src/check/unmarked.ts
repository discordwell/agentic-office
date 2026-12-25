// Highlights with a note on each that a request asked for and that no document has: the turn changed none and made none,
// and its reply speaks of the passages as though that were what was asked. Silent where the reply says anything of marks,
// as one does that asks where they are wanted, and for "highlight" alone, which may ask for nothing but an answer.
import { existsSync } from "node:fs";
import { basename, join } from "node:path";
import { keptIn, linesIn } from "./copy-of.ts";
import { askedIn } from "./left-beside.ts";

const MARKS_ASKED =
  /(?<!\b(?:not|don't|never|without)\s(?:\w+\s)?)\bhighlight(?:ing)?\b[^.?!\n]{1,160}\b(?:(?:notes?|comments?)\s(?:on|by|beside|next to|against)|add(?:ing)?\s(?:an?\s)?(?:\w+\s)?(?:notes?|comments?)\s(?:to|for))\s(?:each|every|them|it)\b/iu;
const MARKS_TOLD = /highlight|annotat|\bmark(?:s|ed|ing)?\b/iu;

/** The line that says so, if it is due. `dir`: the session's folder of copies. */
export function unmarked(dir: string, reply: string): string[] {
  if (reply.trim() === "" || MARKS_TOLD.test(reply) || !MARKS_ASKED.test(askedIn(dir))) return [];
  const documents = [...keptIn(dir).keys()];
  const [one] = documents;
  if (one === undefined || linesIn(join(dir, "changed")).some((f) => existsSync(f))) return [];
  const [is, of] = documents.length === 1 ? [`"${basename(one)}" is as it was`, "it"] : ["every document here is as it was", "the document"];
  return [
    `The request asks for highlights with a note on each, and ${is}, with no marked copy beside it: your answer does not say so. Highlight the passages in a copy of ${of}, each with its note on it, or say in your answer that they stand there alone and not in the file.`,
  ];
}
