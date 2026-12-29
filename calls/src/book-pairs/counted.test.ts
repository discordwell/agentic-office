// The count behind a join of workbooks: it finds a value that is missing, or that came into another row, by the files alone.
import { expect, test } from "vitest";
import { bookIn } from "../book/open.ts";
import { book } from "../testing/book.ts";
import { unanswered } from "./counted.ts";

type Rows = readonly (readonly (string | number)[])[];
const modelOf = (rows: Rows) => {
  const b = bookIn(book([{ name: "Hires", rows }]));
  if (!b.ok) throw new Error(b.refused.said);
  return b.book.model;
};
const HEAD = ["Boat", "Fee", "Note"];
const THEIRS = modelOf([HEAD, ["Gig 1", 24, "dry"], ["Gig 2", 27, "Quill"], ["Gig 3", 30, "new"]]);

test("a join without a word that somebody wrote is refused with the word, unless a clash or a note names it", () => {
  const nothing = { made: { lost: [], strays: [], clashes: [] }, model: THEIRS, did: [], done: [], told: [] };
  expect(unanswered(nothing)).toBeNull();
  const lost = { ...nothing, made: { ...nothing.made, lost: ["tGig 7", "n12"] } };
  expect(unanswered(lost)).toMatchObject({ code: "words_lost", words: ["Gig 7", "12"] });
  expect(unanswered({ ...lost, told: ["B2: 24", "A9: Gig 7"] })).toBeNull();
  expect(unanswered({ ...nothing, made: { ...nothing.made, strays: ["tQuill"] } })).toMatchObject({ code: "words_misplaced", words: ["Quill"] });
  const note = { part: "cells", line: "note:Hires!B2", oldLine: null, was: null, now: "note on B2 by Ann Teal: Ask Reed" } as const;
  expect(unanswered({ ...nothing, did: [note] })).toMatchObject({ code: "words_lost", words: ["Ask", "Reed"] });
  expect(unanswered({ ...nothing, did: [note], done: [note] })).toBeNull();
  // One of `now` that went, though `theirs` did nothing to it.
  expect(unanswered({ ...nothing, done: [{ ...note, was: note.now, now: null }] })).toMatchObject({ code: "words_lost", words: ["Ask", "Reed"] });
});
