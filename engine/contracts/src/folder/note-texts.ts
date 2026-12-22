// What each folder note of one kind says of its line, in the receipt and in the folder arm's result.
import { languageName } from "../marks/index.ts";
import type { FolderNote } from "./types.ts";

/** A table line's face words changed or left out, which a save reads and never writes (diff/faces.ts). */
export const TABLE_FACE_KEPT =
  "a table line's font, size, colour and language show its cells' own and are not set there, so the rest of the line was written: fonts change on the cells' words, as [words]{<font> N pt}, and so do languages, as [words]{lang es-ES}";

/** Where what a line of styles.md that is no style's line asks for goes: its refusal says it, and a table line's note. */
export const STYLE_LINES_ONLY =
  "Only a style's line here takes a change. A table's style and look go on its ⟦table⟧ line in the body, as [Table Grid · kept on one page], and words' font, size and colour on their own line, as [words]{<font> N pt}.";

/** The styles whose lines were taken out of styles.md, while lines of the file have them. */
export const styleLinesBackText = (styles: readonly string[]): string => {
  const one = styles.length === 1;
  return `the ${one ? "line" : "lines"} of ${styles.join(", ")}, taken out, ${one ? "is" : "are"} written again, since lines of the file have ${one ? "that style" : "those styles"}: a style's look is changed on its line`;
};

/** A header's or footer's own style changed, which the file's header or footer does not have. */
export const marginStyleText = (which: "header" | "footer"): string =>
  `the file's ${which} is in another style, so its look is changed in the [ ] of its own line in header-footer.md`;

/** A count typed in a table's ⟦table · …⟧ that its row lines do not give, `words` the count they give. */
export const tableCountedText = (words: string): string =>
  `the table is ${words}, which ⟦table · …⟧ counts from its row lines: a row is added or deleted by its own line`;

/** A number typed in ⟨…⟩ that the saved line does not show: `now` the one the document gives it, null for none. */
export const labelComputedText = (typed: string, now: string | null): string =>
  now === null
    ? `⟨${typed}⟩ was taken off, since the document gives this line no number`
    : `the document numbers this line ⟨${now}⟩, by its place, so the ⟨${typed}⟩ typed was put right`;

/** Words typed in another language, `language`, than the document's, marked in it so Word checks them in it. */
export const passageLanguageText = (language: string, document: string): string =>
  `the words are ${languageName(language.split("-")[0] ?? language)}, so they are marked ${language} for Word to check them in it, where the document's language is ${document}: [lang ${document}] at the head of a line or a cell sets it back`;

export const OTHER_NOTES: {
  readonly [K in Exclude<
    FolderNote["note"],
    | "folded"
    | "marks_given"
    | "attach_restored"
    | "table_counted"
    | "label_computed"
    | "style_line_back"
    | "part_left"
    | "margin_style"
    | "state_look"
    | "passage_language"
  >]: string;
} = {
  anchor_restored: "the retyped line took its anchor back",
  anchor_twice_repaired: "a copied anchor was taken off; the line is new",
  label_dropped: "the typed number was dropped; the document numbers the line",
  label_left_out:
    "the number left out was read as the list's own, so the item stays numbered: for a bullet write - • before its words",
  list_tag_read:
    "the document has no list style of that name, so the line was made an item of a list of that kind in the document's own look",
  anchor_braces: "the anchor was read as written",
  line_apart:
    "read as a line of its own, since the line break before it was lost: it stood on the end of the line above it",
  past_object:
    "the line stands after the ⟦…⟧ line you wrote it above, since what that shows is in the paragraph before it: to have it higher, write it above that paragraph",
  contents_typed:
    "a save writes the table of contents from the headings, so what was typed there was read as asking for that",
  moved_as_delete_insert:
    "the moved line was saved as a deletion where it was and an insertion here",
  row_from_line:
    "the line became a row of a new table: its paragraph went into the cell that holds its words, a deletion here and an insertion there",
  read_only_restored: "the file is read only and was put back",
  last_kept: "the body's last paragraph stays, empty, since a document ends with one",
  by_hand_kept:
    'the "Set by hand:" line is ao\'s own list of the body\'s words formatted apart from their style, written anew by each save: an edit of it changes nothing, and a word\'s look goes on its body line',
  own_line_kept: "ao's own line, written anew by each save: put back as the file has it now",
  table_line_kept: `${STYLE_LINES_ONLY} The line is ao's own list of the tables, put back as the file has them now`,
  properties_back:
    "the file's properties line taken out here is written again as the file has it: to clear a property, empty the words in its quotes",
  link_reads_other:
    "the link's words now read as another web address than the one it opens, written in its ( ): write the new address there too, or put back words that match it",
  guidance_colour:
    "its new words are in the pale colour of the words they took the place of, as its line writes it: if those were guidance, take the colour off the line, and the words are written in the text's own",
  end_kept:
    "the ⟦end of the document⟧ line stays, since it is the page set-up of the last section and no block: leaving it out deletes nothing, and its [ ] changes the page",
  table_replaced:
    "the table's rows no longer fit its columns, so it was saved as a new table in the old one's style and look, in its place",
  table_look_unset:
    "the new table kept its rows on one page and spaced its cells after as its line says; its line's other look words were not set: write them again and save",
  caption_kept: "the caption keeps with its table below it, as Word keeps one",
  table_face_kept: TABLE_FACE_KEPT,
  header_row_gone:
    "the row that repeated at the top of each page went, and no row repeats now: [header row] on the table's line makes its first row repeat",
  quotes_typed: "straight quotes in its new words were written curly, as the document's own are",
  quotes_word:
    "straight quotes in its new words were written curly, as Word types them where the document has none of that kind",
  table_apart:
    "the save wrote an empty paragraph between this table and the one beside it, since Word joins two tables that touch into one",
  table_last:
    "the save wrote an empty paragraph after this table, since a document ends with one",
  table_spaced: "the new line under the new table has space above it, to stand off the table",
  apart_kept:
    "the empty paragraph between two tables stays, since Word joins two tables that touch into one",
  table_line_back:
    "the table's own ⟦table⟧ line, left out, stays with its look, since rows of the table stay: to delete a table, leave out its rows with it",
  renumbered: "this save changed the number of this item, and of any that follow it in its list",
  look_taken: "the new line took look words its line did not write, from the lines beside it",
  left_pointing:
    "this save left the line pointing at nothing: a field or link whose bookmark went, or a break before an empty page",
};

type OtherNote = keyof typeof OTHER_NOTES;
/** What a folder note says of its line. */
export const otherNoteText = (note: OtherNote): string => OTHER_NOTES[note];
