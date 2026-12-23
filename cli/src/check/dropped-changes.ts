// A deck or a Word file that the drafts of several people were joined into, all of which lay there with the text they
// started from when the request came: what one of them changed alone and the joined file lacks.
import { cut, deckLines, lostInMerge, wordLines, wordRead, type Draft, type Finding, type LostChange } from "@agentic-office/service/ao/check";
import { DEFAULT_LIMITS, openPackage } from "@agentic-office/service/core";
import { readOf } from "./deck-shown.ts";
import { bytesOf, kindOf } from "./kinds.ts";

/** So many drafts are read, and a text with two changes to it needs three. */
const DRAFTS = 8;
const LEAST = 3;
/** Changes of one draft named one by one; past this many the rest are counted. */
const NAMED = 3;

function partsOf(path: string): Draft["parts"] {
  if (kindOf(path) === "pptx") {
    const read = readOf(bytesOf(path));
    return typeof read === "string" ? [] : deckLines.parts(read);
  }
  const read = openPackage(bytesOf(path), DEFAULT_LIMITS, ["wordprocessing"]);
  return read.ok ? wordLines.parts(wordRead(read.doc)) : [];
}

/** Letters that two texts begin with alike, from which on they are quoted from a little before they part. */
const ALIKE = 30;
const LEAD = 12;
/** Two texts, each from where the difference shows in a quote. */
function parted(a: string, b: string): readonly [string, string] {
  let k = 0;
  while (k < a.length && a[k] === b[k]) k++;
  const from = k < ALIKE ? 0 : a.lastIndexOf(" ", k - LEAD) + 1;
  return from === 0 ? [a, b] : [`…${a.slice(from)}`, `…${b.slice(from)}`];
}

/** `"a" to "b"`. */
const changed = (was: string, now: string): string => parted(was, now).map((t) => `"${cut(t)}"`).join(" to ");

const said = ({ by, on, was, now, after }: LostChange): Finding => ({
  key: `not joined in ${now}`,
  at: on.name,
  seen: was === null ? `"${by}" puts in "${cut(now)}" after "${cut(after)}", and it is not here` : `"${by}" changes ${changed(was, now)}, which nobody else touched, and the old words stand here`,
  fix: "Take the change over, or say in your reply why it is left out",
  rank: 1,
});

/** `kept`: the copy of each document that lay there, by its path. */
export function droppedChanges(file: string, kept: ReadonlyMap<string, string>, nameOf: (file: string) => string): Finding[] {
  const kind = kindOf(file);
  const drafts = [...kept].filter(([was]) => kindOf(was) === kind);
  if ((kind !== "pptx" && kind !== "docx") || drafts.length < LEAST || drafts.length > DRAFTS) return [];
  const lost = lostInMerge({ name: nameOf(file), parts: partsOf(file) }, drafts.map(([was, at]) => ({ name: nameOf(was), parts: partsOf(at) })));
  return [...Map.groupBy(lost, (l) => l.by)].flatMap(([by, all]) => {
    const more = all.length - NAMED;
    const rest: Finding = { key: `not joined in either ${by}`, at: "the file", seen: `${more} more ${more === 1 ? "change" : "changes"} of "${by}" that nobody else touched ${more === 1 ? "is" : "are"} not here`, fix: "Go through that draft against the one they started from", rank: 1 };
    return [...all.slice(0, NAMED).map(said), ...(more > 0 ? [rest] : [])];
  });
}
