// make, a Word file from a template and values (core/places).
import { authored, fillTemplate, plainPackage, savePackage, type FillOutcome } from "@agentic-office/service/core";
import { openedFile } from "../file.ts";
import type { Note, Refused } from "../types.ts";
import type { MadeFilled, WordFilled } from "./types.ts";

type Filled = Extract<FillOutcome, { ok: true }>;

const SIGNS: Readonly<Record<string, string>> = { "w:highlight": "highlight", "w:shd": "shading", "w:color": "colour" };

function notesOf({ merged, signs, formulas, unmet, emptyLists }: Filled): Note[] {
  const looks = signs.map((s) => SIGNS[s] ?? s);
  return [
    ...(merged ? [{ code: "merge_ended", line: null, said: "The template was the main document of a mail merge: the link to its list is not in the new file." }] : []),
    ...(formulas > 0 ? [{ code: "formula_left", line: null, said: `${formulas === 1 ? "A formula" : `${formulas} formulas`} of a table that a list made longer ${formulas === 1 ? "shows" : "show"} what ${formulas === 1 ? "it" : "they"} came to in the template: Word works ${formulas === 1 ? "it" : "them"} out again when its fields are updated.` }] : []),
    ...unmet.map((form) => ({ code: "form_left", line: null, said: `A merge field asks for \\* ${form}, which ao does not write in this document's language: its figures stand there as they are.` })),
    ...emptyLists.map((name) => ({ code: "empty_list", line: null, said: `"${name}" has no rows, and nothing in the template says which row is its own: name a place there "${name}.…", or put a control titled "${name}" round it, and it goes.` })),
    ...(looks.length > 0 ? [{ code: "mark_look_left", line: null, said: `The ${looks.join(" and the ")} that only the places to fill in had went with their marks.` }] : []),
  ];
}

export function wordFilled({ fill, values, author, now = new Date() }: WordFilled): MadeFilled | Refused {
  const opened = openedFile(fill);
  if (!opened.ok) return { ok: false, refused: [opened.refused] };
  const plain = plainPackage(opened.file.doc);
  if (!plain.ok) return { ok: false, refused: [{ edit: null, code: "file_unreadable", said: `The template does not read as a Word file: ${plain.refusal.detail}.` }] };
  // Who wrote it goes in first: a control may show that, and a value given for it stands.
  const done = fillTemplate(authored(plain.doc, author ?? null, now), values);
  if (!done.ok) return { ok: false, refused: done.refused.map(({ value, code, said }) => ({ edit: value, code, said })) };
  const { filled, open, unused } = done;
  return { ok: true, format: "word", file: savePackage(done.doc), filled, open, unused, notes: notesOf(done) };
}
