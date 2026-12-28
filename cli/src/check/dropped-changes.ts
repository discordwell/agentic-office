// A document that the drafts of several people were joined into, all of which lay there with the one they started from
// when the request came: what one of them changed alone and the joined file lacks.
import type { OpenDocument } from "@agentic-office/contracts";
import { beforeChanges, cut, deckLines, lostInBooks, lostInMerge, sharedStart, wordLines, wordRead, type BookDraft, type Draft, type Finding, type LostChange } from "@agentic-office/service/ao/check";
import { DEFAULT_LIMITS, openPackage } from "@agentic-office/service/core";
import { modelOf } from "@agentic-office/service/folder/xlsx";
import { readDeckOf } from "@agentic-office/service/ao/found";
import { bytesOf, kindOf } from "./kinds.ts";

/** So many drafts are read; and a file of two drafts needs these and the one they started from, but for Word files, which may hold that themselves. */
const DRAFTS = 8;
const LEAST = 3;
/** Changes of one draft that are all named one by one; of more than these the first are, and the rest are counted. */
const ALL_NAMED = 6;
const NAMED = 3;

const inDeck = (path: string): Draft["parts"] => {
  const read = readDeckOf(bytesOf(path));
  return typeof read === "string" ? [] : deckLines.parts(read);
};
const wordParts = (doc: OpenDocument): Draft["parts"] => wordLines.parts(wordRead(doc));
const docIn = (path: string): OpenDocument | null => {
  const read = openPackage(bytesOf(path), DEFAULT_LIMITS, ["wordprocessing"]);
  return read.ok ? read.doc : null;
};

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

const LEFT_OUT = "Take the change over, or say in your reply why it is left out";
/** What `by` did, and what stands in the joined file instead. */
function saidOf({ by, was, now, after, more }: LostChange): string {
  if (after === null) return `"${by}" alone gives it notes, "${cut(now ?? "")}", and here it has none`;
  if (was === null) return `"${by}" alone puts in "${cut(now ?? "")}" after "${cut(after)}", and it is not here`;
  if (now !== null) return `"${by}" changes ${changed(was, now)}, which nobody else touched, and the old words stand here`;
  return `"${by}" alone takes out "${cut(was)}"${more === 0 ? "" : ` and ${more} more ${more === 1 ? "line" : "lines"} beside it`}, and ${more === 0 ? "it stands" : "they stand"} here`;
}
const said = (l: LostChange): Finding => ({ key: `not joined in ${l.now ?? l.was ?? ""}`, at: l.on.name, seen: saidOf(l), fix: LEFT_OUT, rank: 1 });

type Kept = readonly (readonly [string, string])[];
type Dropped = readonly { readonly by: string; readonly finding: Finding }[];

const textSaid = (joined: Draft, drafts: readonly Draft[]): Dropped => lostInMerge(joined, drafts).map((l) => ({ by: l.by, finding: said(l) }));

/** Two Word files that record what they changed hold the text they started from themselves. */
function inWord(file: string, drafts: Kept, nameOf: (file: string) => string): Dropped {
  const docs = drafts.flatMap(([was, at]) => { const doc = docIn(at); return doc === null ? [] : [{ name: nameOf(was), doc }]; });
  const joined = docIn(file);
  if (joined === null) return [];
  const start = sharedStart(docs.flatMap(({ name, doc }) => { const old = beforeChanges(doc); return old === null ? [] : [{ name, parts: wordParts(old) }]; }));
  return textSaid({ name: nameOf(file), parts: wordParts(joined) }, [...docs.map(({ name, doc }) => ({ name, parts: wordParts(doc) })), ...(start === null ? [] : [start])]);
}

function inBook(file: string, drafts: Kept, nameOf: (file: string) => string): Dropped {
  const read = (was: string, at: string): BookDraft[] => {
    const book = modelOf(bytesOf(at));
    return typeof book === "string" ? [] : [{ name: nameOf(was), book }];
  };
  const [joined] = read(file, file);
  if (joined === undefined) return [];
  return lostInBooks(joined, drafts.flatMap(([was, at]) => read(was, at))).map(({ by, at, does, here, words }) => ({
    by,
    finding: { key: `not joined in ${words}`, at, seen: `"${by}" ${does}, and ${here}`, fix: LEFT_OUT, rank: 1 },
  }));
}

/** What the file lacks of its drafts, by its kind. */
const IN: Readonly<Partial<Record<string, (file: string, drafts: Kept, nameOf: (file: string) => string) => Dropped>>> = {
  docx: inWord,
  pptx: (file, drafts, nameOf) => textSaid({ name: nameOf(file), parts: inDeck(file) }, drafts.map(([was, at]) => ({ name: nameOf(was), parts: inDeck(at) }))),
  workbook: inBook,
};

/** `kept`: the copy of each document that lay there, by its path. */
export function droppedChanges(file: string, kept: ReadonlyMap<string, string>, nameOf: (file: string) => string): Finding[] {
  const kind = kindOf(file);
  const drafts = [...kept].filter(([was]) => kindOf(was) === kind);
  if (kind === null || drafts.length < (kind === "docx" ? 2 : LEAST) || drafts.length > DRAFTS) return [];
  const lost = IN[kind]?.(file, drafts, nameOf) ?? [];
  return [...Map.groupBy(lost, (l) => l.by)].flatMap(([by, all]) => {
    const more = all.length <= ALL_NAMED ? 0 : all.length - NAMED;
    const rest: Finding = { key: `not joined in either ${by}`, at: "the file", seen: `${more} more ${more === 1 ? "change" : "changes"} of "${by}" that nobody else touched ${more === 1 ? "is" : "are"} not here`, fix: "Go through that draft against the one they started from", rank: 1 };
    return [...all.slice(0, all.length - more).map((l) => l.finding), ...(more > 0 ? [rest] : [])];
  });
}
