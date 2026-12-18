// Which note of an earlier draft a note of a later one is, so the checks compare what a note says, not its number or
// its w:id. A note added before others moves their numbers and ids (wml/note-parts.ts idsInOrder) and keeps their
// anchors; a rejected deletion brings a note back with its id and new anchors (revisions/write/remap.ts). So a note is
// the earlier note that holds one of its anchors, else the one with its id.
import type { AnchorId } from "@agentic-office/types";
import { noteAt } from "../projection/flatten.ts";
import { noteKeyed } from "../wml/index.ts";
import type { BoundDoc } from "./bind.ts";

/** Each shown note's anchors in reading order, by "fn:<w:id>" or "en:<w:id>". */
function noteAnchors(b: BoundDoc): Map<string, AnchorId[]> {
  const out = new Map<string, AnchorId[]>();
  for (const s of b.stories) {
    const story = b.view.wdoc.stories.find((x) => x.scope === s.story.scope);
    if (story === undefined || (story.scope !== "fn" && story.scope !== "en")) continue;
    s.story.blocks.forEach((v, i) => {
      const key = v.source.k === "p" ? noteAt(story, v.source.para.at) : null;
      const anchor = s.anchors[i];
      if (key !== null && anchor !== undefined) out.set(key, [...(out.get(key) ?? []), anchor]);
    });
  }
  return out;
}

/** Each note of `after`, by its key, with the key of the note of `before` it is; null for a new note. */
export function matchedNotes(before: BoundDoc, after: BoundDoc): Map<string, string | null> {
  const owner = new Map<AnchorId, string>();
  for (const [key, anchors] of noteAnchors(before)) for (const a of anchors) owner.set(a, key);
  const out = new Map<string, string | null>();
  const now = noteAnchors(after);
  for (const [key, anchors] of now) {
    const was = anchors.map((a) => owner.get(a)).find((k) => k !== undefined);
    if (was !== undefined) out.set(key, was);
  }
  const taken = new Set(out.values());
  for (const key of after.view.wdoc.noteNumbers.keys())
    if (!out.has(key))
      out.set(key, before.view.wdoc.noteNumbers.has(key) && !taken.has(key) ? key : null);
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
  const first = noteAnchors(after);
  const names = new Map(
    [...matchedNotes(before, after)].map(([key, was]) => [key, was ?? first.get(key)?.[0] ?? key]),
  );
  const own = new Map([...before.view.wdoc.noteNumbers.keys()].map((k) => [k, k]));
  return [
    noteKeyed(before.view.wdoc.noteNumbers, own),
    noteKeyed(after.view.wdoc.noteNumbers, names),
  ];
}
