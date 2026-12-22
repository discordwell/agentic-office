// Which note of an earlier draft a note of a later one is, so the checks compare what a note says, not its number or
// its w:id. A note added before others moves their numbers and ids (wml/note-parts.ts idsInOrder) and keeps their
// anchors; a rejected deletion brings a note back with its id and new anchors (revisions/write/remap.ts), and a note a
// tracked deletion struck keeps its reference and shows no anchor. So a note is the earlier note that holds one of its
// anchors, else one of those left (matchedNotes).
import type { AnchorId } from "@agentic-office/types";
import { noteAt } from "../projection/flatten.ts";
import { noteKeyed } from "../wml/index.ts";
import type { BoundDoc } from "./bind.ts";

/** A shown note: its paragraphs' anchors in reading order, and their words without its own mark. */
interface ShownNote {
  readonly anchors: AnchorId[];
  words: string;
}
type Notes = ReadonlyMap<string, ShownNote>;

/** Each shown note, by "fn:<w:id>" or "en:<w:id>". */
function shownNotes(b: BoundDoc): Notes {
  const out = new Map<string, ShownNote>();
  for (const s of b.stories) {
    const story = b.view.wdoc.stories.find((x) => x.scope === s.story.scope);
    if (story === undefined || (story.scope !== "fn" && story.scope !== "en")) continue;
    s.story.blocks.forEach((v, i) => {
      const key = v.source.k === "p" ? noteAt(story, v.source.para.at) : null;
      const anchor = s.anchors[i];
      if (key === null || anchor === undefined) return;
      const note = out.get(key) ?? { anchors: [], words: "" };
      note.anchors.push(anchor);
      const text = v.body.k === "text" ? v.body.text : "";
      note.words += `${text.replace(/^⟦(?:fn|en) [0-9]+⟧ ?/u, "")}\n`;
      out.set(key, note);
    });
  }
  return out;
}

const sameKind = (a: string, b: string): boolean => a.slice(0, 3) === b.slice(0, 3);

/**
 * Each note of `after`, by its key, with the key of the note of `before` it is; null for a new note. Notes keep their
 * order, but a note added above others takes the id of one of them. So of the notes no anchor tells: one a tracked
 * deletion struck, which shows no paragraph, is one of those left of `before`, in order, where as many are left; one a
 * rejected deletion brought back is one left with its words; any other is the one with its id.
 */
export function matchedNotes(before: BoundDoc, after: BoundDoc): Map<string, string | null> {
  const [was, now] = [shownNotes(before), shownNotes(after)];
  const owner = new Map([...was].flatMap(([key, n]) => n.anchors.map((a) => [a, key] as const)));
  const out = new Map<string, string | null>();
  const left = new Set(before.view.wdoc.noteNumbers.keys());
  const match = (key: string, note: string | undefined): void => {
    if (note === undefined || out.has(key)) return;
    out.set(key, note);
    left.delete(note);
  };
  for (const [key, n] of now) match(key, n.anchors.map((a) => owner.get(a)).find((k) => k !== undefined));
  const numbered = [...after.view.wdoc.noteNumbers.keys()];
  for (const kind of ["fn:", "en:"]) {
    const struck = numbered.filter((k) => sameKind(k, kind) && !out.has(k) && !now.has(k));
    const lost = [...left].filter((k) => sameKind(k, kind));
    if (struck.length === lost.length) struck.forEach((key, k) => match(key, lost[k]));
  }
  for (const [key, n] of now)
    match(key, [...left].find((k) => sameKind(k, key) && was.get(k)?.words === n.words));
  for (const key of numbered) match(key, left.has(key) ? key : undefined);
  for (const key of numbered) if (!out.has(key)) out.set(key, null);
  return out;
}

/**
 * Both drafts' match texts with each note token naming its note alike in both (wml/notes.ts noteKeyed): by its key in
 * `before`, and a new note by the anchor of its first paragraph, as a write declares it (constructs/write-notes.ts).
 */
export function keyedNotes(
  before: BoundDoc,
  after: BoundDoc,
): readonly [(text: string) => string, (text: string) => string] {
  const first = shownNotes(after);
  const names = new Map(
    [...matchedNotes(before, after)].map(([key, was]) => [key, was ?? first.get(key)?.anchors[0] ?? key]),
  );
  const own = new Map([...before.view.wdoc.noteNumbers.keys()].map((k) => [k, k]));
  return [
    noteKeyed(before.view.wdoc.noteNumbers, own),
    noteKeyed(after.view.wdoc.noteNumbers, names),
  ];
}
