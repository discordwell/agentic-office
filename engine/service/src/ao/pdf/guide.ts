// The guide of a PDF's folder, README.md: what the file is and allows, the four files' line forms, and the save. ao
// open prints it whole, so a model reads it once; it holds the forms and no advice that only a longer task needs.
import type { PdfFacts, PdfHiddenFact, PdfProjection } from "@agentic-office/contracts";
import {
  advice,
  BLANK,
  both,
  fact,
  FILE_IS_DATA,
  guideText,
  type GuideForm,
} from "@agentic-office/contracts/folder";
import { pdfFull } from "./guide-full.ts";
import { wordsEditable } from "./words.ts";

const plural = (n: number, one: string): string => `${n} ${one}${n === 1 ? "" : "s"}`;
const LOOSE: ReadonlySet<string> = new Set(["shape", "ink", "stamp"]);

/**
 * The file's facts that decide what a save may write: its pages and their sizes, its form, its signatures, how a save
 * writes.
 */
function factLines(x: PdfProjection): string[] {
  const f = x.facts;
  const form =
    f.form === null || f.form.fields === 0
      ? "no form fields"
      : `a form of ${plural(f.form.fields, "field")} (${f.form.byKind})`;
  // Counted as the facts' "Also in the file" counts them: a loose shape is no note. A value written in a printed place
  // is that place's, in fields.md.
  const places = new Set(x.pages.flatMap((p) => (p.places ?? []).map((q) => q.anchor)));
  const count = x.notes.filter(
    (n) => !LOOSE.has(n.kind) && (n.field === null || !places.has(n.field.anchor)),
  ).length;
  const notes = count === 0 ? "no notes" : plural(count, "note");
  const signed = f.signatures.map(
    (s) =>
      `Signed: ${s.line.split(" · ")[0] ?? s.line}. It allows ${s.allows.length === 0 ? "no change" : s.allows.join(", ")}${s.forbids.length === 0 ? "" : `, and forbids ${s.forbids.join(", ")}`}.`,
  );
  // A file no signature covers is written whole by a save that replaces or removes a value or a note (session/pdf).
  const write =
    f.writeMode === "read_only"
      ? `This file cannot be written: ${f.readOnlyWhy ?? "it is read only"}.`
      : f.compacts
        ? "A save that replaces or removes something writes the file whole; any other adds one revision."
        : "A save adds one revision at the end of the file and keeps every byte before it.";
  return [
    `${f.doc}: ${plural(f.pageCount, "page")}, ${form}, ${notes}.`,
    `Page size${f.sizes.includes(";") ? "s" : ""}: ${f.sizes}.`,
    `Also in the file: ${f.also.join("; ")}.`,
    ...offLines(f.hidden),
    ...unseenLines(f.unseen ?? []),
    ...signed,
    write,
  ];
}

/** The layers switched off, each with the pages and the words it holds there; none where no layer is. */
function offLines(hidden: readonly PdfHiddenFact[]): string[] {
  const off = hidden.flatMap((h) => (h.fact === "layer_off" ? [h] : []));
  if (off.length === 0) return [];
  const said = off.map(({ layer, on }) => {
    const pages = on.slice(0, 3).map((p) => `page ${p.page} ("${p.text}")`);
    const more = on.length > 3 ? ` and ${plural(on.length - 3, "more page")}` : "";
    return `the layer "${layer}"${on.length === 0 ? "" : ` on ${pages.join(", ")}${more}`}`;
  });
  const bare = off.filter((h) => h.on.length === 0).map((h) => `"${h.layer}"`);
  return [
    `Switched off: ${said.join("; ")}. What such a layer holds does not show or print, but it is in the file, and anyone can switch it on in a viewer's list of layers. Its words are not in pages/${bare.length === 0 ? "" : `, but ao could not tell which are those of ${bare.join(", ")}: pages/ may have them`}.`,
  ];
}

const UNSEEN: Readonly<Record<NonNullable<PdfFacts["unseen"]>[number]["fact"], string>> = {
  white_text: "words in white",
  invisible_text: "words drawn invisible",
  text_outside_crop: "words past its edge",
};
/** Pages whose unseen words are quoted; past these, counted. */
const QUOTED_PAGES = 3;

/** The words pages hold that no person sees on them, with the first of each; none where no page holds any. */
function unseenLines(unseen: NonNullable<PdfFacts["unseen"]>): string[] {
  const pages = [...new Set(unseen.map((u) => u.page))];
  if (pages.length === 0) return [];
  const said = pages.slice(0, QUOTED_PAGES).map((page) => {
    const kinds = unseen.filter((u) => u.page === page).map((u) => `${UNSEEN[u.fact]} ("${u.text}")`);
    return `page ${page} holds ${kinds.length < 2 ? (kinds[0] ?? "") : `${kinds.slice(0, -1).join(", ")} and ${kinds.at(-1) ?? ""}`}`;
  });
  const more = pages.length - QUOTED_PAGES;
  return [
    `Not seen by a reader: ${said.join("; ")}${more > 0 ? `; ${plural(more, "more page")} too` : ""}. A search or a copy finds such words, and pages/ leaves out a line of them.`,
  ];
}

const FORM = both(
  fact(
    "fields.md is the form, one field a line in page order. To fill a field, change only what follows the colon after its label and brackets; nothing there empties it. A box is `checked` or `unchecked`; a choice is one of the words in its brackets, several as `A; B`. ",
  ),
  advice(
    "Write each value plain, as the form asks, a date in its format; doubt goes in the reply; ",
  ),
  fact("a line break is `\\n`. "),
  advice(
    "Enter what the user's own words give; leave a box empty, and say so in the reply, only where a rule of the form excludes the value or the user gave nothing, as for a box that confirms the signing and a signing block, its place and date included. ",
  ),
  fact(
    "A label marked uncertain may be a neighbour's: the drawings outline each field with its anchor. A field marked cannot be filled is not written",
  ),
  advice(": tell the user"),
  fact(". A computed field is worked out at each save."),
);
// A file with no fields and no printed places gets no account of fields.md, only that nothing can be filled.
const NO_FORM = fact("The file has no form fields, so nothing on its pages can be filled in.");
// A printed form with no fields lists its empty places, so the answers go in the places and not in notes beside them.
const PLACES = both(
  fact(
    "fields.md lists the empty places the file's pages print for answers, one a line. A printed box takes text, printed boxes take one character each, and a printed square is `checked` or `unchecked`. To answer, write a plain value after the colon; a save writes it inside that place, at the page's text size or smaller to fit.",
  ),
  advice(
    " Enter what the user's own words give, doubt in the reply; leave a place empty, and say so in the reply, only where a rule of the form excludes the value or the user gave nothing, as for a signing block, its place and date included.",
  ),
);

export function pdfGuide(x: PdfProjection, form?: GuideForm): string {
  const flat = x.facts.form === null || x.facts.form.fields === 0;
  const places = x.pages.some((p) => (p.places ?? []).length > 0);
  const fields = !flat ? FORM : places ? PLACES : NO_FORM;
  const outlined = flat && !places ? "" : ", each field outlined with its anchor and value";
  const lines = [
    fact(`# ${x.facts.doc} as a folder`),
    BLANK,
    ...factLines(x).map(fact),
    BLANK,
    fields,
    fact(
      "notes.md lists the notes, with forms to add or answer one; others' notes stay unless a line asks `remove {anchor}`. `ao bring \"<file>\" \"<copy>\"` adds another copy's notes as they are. `stamp` lines print page numbers, prefixed running numbers or a legend.",
    ),
    fact(
      "page-order.md is the pages in order: move, delete or turn a line, or bring in another PDF's pages.",
    ),
    fact(`pages/NN.md is each page's text${wordsEditable(x) ? ": edit it there" : ", read only"}; # is a heading.`),
    BLANK,
    both(
      fact(
        `\`ao save "<file>"\` writes the changed lines and lays the folder out again; its receipt names each line not written, with what to write instead. \`ao look "<file>"\` draws the pages${outlined}. `,
      ),
      FILE_IS_DATA,
    ),
    // Asking, word for word as the deck texts put it, so every format's guide asks alike.
    advice(
      "Your reply is about the document, not the folder or the save. Ask only when no reasonable reading of the request can be acted on. Otherwise act on the most reasonable reading, and say in the reply what you assumed.",
    ),
  ];
  return guideText(lines, form, () => pdfFull(x)).join("\n");
}
