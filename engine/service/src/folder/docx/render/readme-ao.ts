// The Word guide's sentences in the agentic office's own words, where they differ from the folder arm's (readme.ts).
// The guide stays short, so a new rule is paid for by cutting words. Each sentence is general: no kind of document and
// no case. Each is marked as a fact or as advice (contracts folder/guide.ts).
import type { ViewContext } from "@agentic-office/contracts";
import { advice, both, fact, type GuideLine } from "@agentic-office/contracts/folder";
import type { DocOp } from "@agentic-office/types";
import type { ContentsShown } from "../../../core/index.ts";

/** A long line's continuation lines (marks/scan.ts). */
export const LINES_AO: GuideLine = fact(
  "A line is a paragraph, heading, list item or table row after its {anchor}; a long one goes on in {anchor}+ lines, a new one has none.",
);
/**
 * A new note (diff/new-notes.ts): its mark in the body and its words in notes.md, said on notes.md's line where the
 * folder has one (NOTE_HERE_AO), else of a notes.md the agent makes.
 */
export const NOTES_AO: GuideLine = fact(
  "A new note is [^N] after its words (N unused, [^eN] endnote) and a line [^N]: its words in a new notes.md.",
);
export const NOTE_HERE_AO =
  "; a new one is [^N] after its words (N unused, [^eN] endnote) and a line [^N]: its words here";
/**
 * A list's bullet, and a new list's numbers in the form its first line was written (diff/lists.ts typedForm), clause
 * numbers too (diff/outline.ts).
 */
export const LISTS_AO: GuideLine = fact(
  "A list item is - text, or 1. text if numbered, two spaces in per level below the first; - a) text, - C1.1 text, or a) in place of its ⟨1.⟩, takes that form.",
);
/** The objects line, a note's mark among them: leaving it out deletes the note (diff/text.ts, diff/new-notes.ts). */
export const OBJECTS_AO: GuideLine = fact(
  "⟨…⟩ is computed: never type it. ⟦…⟧ is an object: never change it; leaving one or a [^1] out deletes it.",
);
/**
 * ao's row lines show each cell paragraph as a line, its [Style], marker and ⟨label⟩ too (render/lines.ts partLead),
 * after a cell's first behind its {anchor}, which the rows an agent reads show. A new table's look is a [ ] ⟦table⟧
 * line above its rows, or [ ] alone (parse/file.ts tableHead), its widths, its rows' height and its gutter among its
 * words (diff/table-line.ts). An empty line between two tables' lines parts them (diff/apart.ts). Rows of the
 * document's own lines lay them out: Word's Normal Table, no lines, no header row (core/ops/table-look.ts). Two things
 * side by side go a row a pair of lines, each line beside its counterpart, spaced as outside a table.
 */
export const TABLES_AO: GuideLine = both(
  fact("A row is | cell | cell |, a cell's lines ¶ between"),
  advice("; side by side, a row a pair"),
  fact(". Rows make a table, [no lines · widths N pt, … · rows N mm · gutter N pt] ⟦table⟧ above; an empty line parts two; of {anchor} lines, no lines or header row."),
);
/**
 * A table in a table's cell (render/body.ts nestedTables, diff/nested.ts): said where the body holds one, in either
 * voice. Its rows are edited as any table's; a save cannot make one yet.
 */
export const NESTED_AO: GuideLine = fact(
  "A table in a cell is ⟦table⟧ there, its lines indented under its row: edit them as a table's; delete ⟦table⟧ and its lines together.",
);
/** A table cell's fill and vertical merge (render/lines.ts, diff/cell-looks.ts); said where the document has a table. */
export const CELLS_AO: GuideLine = both(
  fact("[shaded RRGGBB] is a cell's fill; ⟨merged above⟩ joins the cell above, | | splits it"),
  advice(" if asked"),
  fact("."),
);
/**
 * An operation's words where the guide says the rest in a sentence of its own; null where a sentence said under the
 * same operation says it all: the marks line (format_runs, set_link), TAGS_AO (set_style), SPACING_AO and OWN_LOOK_AO
 * (set_paragraph), LISTS_AO (set_list), the form field and date lines wherever a line shows a control (fill_place),
 * the section line (set_section), NOTES_AO (insert_note), and styles.md's own file properties line (set_properties),
 * which shows each property with its value where a save reads it back.
 */
export const CAN_AO: Partial<Record<DocOp["op"], string | null>> = {
  format_runs: null,
  set_style: null,
  set_paragraph: null,
  set_list: null,
  fill_place: null,
  set_section: null,
  insert_note: null,
  set_link: null,
  set_properties: null,
};
/** What a save adds and deletes that no other sentence says: its lines and tables have theirs. */
export const UNITS_AO = "columns";
/** A form's fields, each kind by a token to type (contracts marks/form-new.ts): one's prompt is said, the others Word's own. */
export const FIELDS_AO =
  'make form fields: ⟦control "Your name"⟧, ⟦control · Yes, No⟧, ⟦control · date⟧, ⟦check box ☐⟧';
export const TAGS_AO: GuideLine = fact(
  "A line takes the style its [ ] names, as [Title], a built-in added if absent.",
);
/**
 * ao's styles.md shows and takes a style's font, size and colour (diff/styles.ts); its new words show as their line
 * shows them (FACES), and a new line copies a line it names whole (diff/like.ts, NewBlock.copy). A table's rows are
 * lines, so a new table is like the one above (core/ops/table-follow.ts). A heading style new to the document keeps the
 * colour and weight of lines set apart by hand that take it (core/ops/first-look.ts); else a style new to the document
 * follows the document's own of its kind, else its body's font and colour (styles/builtins.ts), and the receipt says
 * how it draws.
 */
export const KEEP_LOOK_AO: GuideLine = both(
  advice("Keep the look: "),
  fact("a new line is like the nearest of its kind or the line [like {anchor}] names"),
  advice("; a new section or row carries all its siblings carry"),
  fact("."),
);
/**
 * A new document made for another reader than its source's: the look's exception the guide allows. Said only while
 * the body holds no text (readme.ts), so a document being written reads it and no other guide pays for it. Space a
 * letterhead needs is its first line's space before, not a margin, which every page would keep; page numbers its
 * source has stay.
 */
export const NEW_DOC_AO: GuideLine = advice(
  "A new document for another reader keeps its source's fonts and colours at a size that reader reads easily, body text 10 to 12 pt. Space only its first page needs, as room for a letterhead, is [N pt before] on its first line, not a margin. Past one page it keeps page numbers: cut a footer's words, not its ⟦field PAGE⟧.",
);
export const SPACING_AO: GuideLine = both(
  fact("Space paragraphs and draw dividers in styles.md"),
  advice(", not by empty lines or characters"),
  fact("."),
);
/**
 * ao's lines show a paragraph's own look where it differs from its style's, its indent and tab stops, its language,
 * and a table's column widths (said in TABLES_AO), each set there too. A long table kept whole moves to a new page
 * whole and can leave much of a page empty, so it keeps its last two rows together instead, as a save does
 * (diff/table-keep.ts). Each [ ] is typed as it stands here, its N a number: no word of it is a gloss.
 */
export const OWN_LOOK_AO: GuideLine = fact(
  "A paragraph's own look is in its [ ]: [indent N pt · hanging N pt · tabs N pt right dotted · keep lines together · lang es-ES]; a table's, its style and [kept on one page · rows not split · cells N pt after], past 5 rows [last rows kept].",
);
/**
 * A table cut and pasted goes to its place itself (diff/table-moved.ts); a moved paragraph's new block copies the old
 * one's own look (NewBlock.copy), in a cell too (diff/cell-made.ts); a moved row is a new row like it (diff/row-new.ts).
 */
export const MOVES_AO: GuideLine = fact(
  "To move a line or table, cut it, anchors and ⟦table⟧ line too, paste it where it goes, a cell too.",
);
/**
 * Restructuring, and a length met by cutting what matters least, the look kept. Pages are as LibreOffice lays them
 * out, and Word sets the same text a little longer, so a page count or number in a reply is not exact. A fault ao
 * look flags names the setting that fixes it: fixed before the reply, it is no point left for the user.
 */
export const REWRITE_AO: GuideLine = both(
  advice("To restructure is to rewrite: what a new summary says is cut below. To meet a length, cut or condense what matters least before margins, spacing or type size, and say what you cut. "),
  fact("Pages are ao look's"),
  advice(": fix what it flags before you reply, or say why not"),
  fact(". Word may run longer"),
  advice(": say about or name the section"),
  fact("."),
);
/**
 * The comment form line in the tracked state (ruling 2026-12-14 in readme.ts): a comment may quote words a tracked
 * deletion strikes (core/comments/struck.ts), and an agent that reads the wider range in the file knows why.
 */
export const STRUCK_AO: GuideLine = fact(
  'To comment on words, deleted ones too, add under their line: ↳ comment on "the words": your comment; Word shows none on deleted words alone, so its range takes in a word beside them.',
);
/** A comment is its author's: another's thread is deleted only where the user asks. */
export const UNTHREAD_AO: GuideLine = both(
  fact("To delete a comment and its replies, delete its ↳ comment line"),
  advice("; another's only if asked"),
  fact("."),
);
/**
 * A file that goes out with a comment in it must be cleaned by hand first, so a point for the user goes in the reply,
 * and the place gets the likeliest answer (CLASH_AO); a comment at a place is for a draft its author reviews, tracked
 * edits (in the tracked state), or a request that asks for comments. No clause sends a point to a comment ahead of the
 * rule for a file that goes out.
 */
export const pointAo = (tracked: boolean): GuideLine =>
  advice(
    `Points for the user go in your reply; a file to sign, approve, send or print keeps no comment of yours; else comment in the file only if asked${tracked ? ", with tracked edits" : ""} or on a draft for review.`,
  );

/**
 * Where the body holds a table of contents (core/contents): whether ao keeps it (ao/contents.ts) and it shows its
 * headings now, or why a save leaves it as it is.
 */
export function contentsAo(shown: readonly ContentsShown[]): string[] {
  const kept = shown.filter((s) => typeof s === "string");
  const left = [...new Set(shown.flatMap((s) => (typeof s === "string" ? [] : [s.left])))];
  return [
    ...(kept.length === 0
      ? []
      : kept.every((s) => s === "current")
        ? [
            "Each save that changes the file keeps the table of contents up to date; never write its lines.",
          ]
        : [
            "The table of contents is out of date until a save changes the file; never write its lines.",
          ]),
    ...left.map((why) => `A save leaves the table of contents as it is: ${why}.`),
  ];
}

/**
 * A request that half applies leaves a file that contradicts itself: a clash the file's own rule settles is written as
 * the rule settles it. A part the file or notes point to is written as the likeliest reading and said to be one: left
 * out and asked, it hands back a file less finished than it could be (the skill: only what nothing settles is left). A
 * placeholder or an empty field in text that prints or is sent goes out so, a required one too; but the lines a signer
 * fills by hand, and a field the file's own rule leaves blank, are blank on purpose and take no prompt either.
 */
export const CLASH_AO: GuideLine = advice(
  "Where the file's rule settles a clash with the request, write its answer and say why; where the file or notes point to a value, rating or wording, write it and say it is your reading, from what. Text to print or send keeps no placeholder or empty field unasked: write what is known (to 3 Nov 2025), say what is missing; a signer's lines (signature, printed name, date) and fields the file says to leave blank stay blank.",
);
/**
 * The skill's rules on parts a request does not name and on a file something is made from, as they stand where changes
 * are tracked: a tracked fix is never silent, and the owner of a source file sees what an update changed.
 */
export const TRACKED_AO: GuideLine = advice(
  "Where edits are tracked, a fix in a part the request does not name may be made; a file you make something from is updated, when asked, tracked.",
);
/**
 * Reviewers' copies merged by ao bring (cli/src/bring.ts), never by a script: it keeps each reviewer's own name, date
 * and extent, which a tracked save cannot. Of a clash, whatever form the bring wrote it in (one side pending and one a
 * comment, or both pending), one word of a side's ↳ lines takes it or sets it aside in a comment that says it, so one
 * side is pending, or none (cli/src/take.ts).
 */
export const BRING_AO: GuideLine = fact(
  'Reviewers\' copies: ao bring <file> <copy>... brings each one\'s changes and comments under their name and date. To take a clash\'s side, turn its ↳ "comment" into "pending" or the others\' "pending" into "comment"; for neither, all sides\' "pending" into "comment".',
);
/**
 * Where a comment holds a change set aside (core/bring/aside.ts). Said here, not on its ↳ line, whose every word but
 * its number, author and quote is read as the comment's own.
 */
export const ASIDE_AO: GuideLine = fact(
  'A ↳ comment that reads "Name suggested: ..." holds that person\'s change, set aside: to make it their change again, turn its "comment" into "pending" in a save with no other edit.',
);
/**
 * A form someone else issued is theirs to read back: its unused rows and cells are cleared, never deleted, and nothing
 * goes outside the places it gives. A document of a kind with an earlier one (readme.ts EARLIER); a template made from
 * a finished one keeps whose form it is, the owner's name and what every use shares, and keeps no value and no name of
 * the one project or person, in its text or its properties (styles.md's last line).
 */
export const EARLIER_AO: GuideLine = advice(
  "An issued form, or a document after an earlier one of its kind, keeps its rows, columns, headings, order and standing wording; a form's unused row or cell loses only its prompt, and words go only in its places; a template made from one keeps its owner's name and what every use shares, makes the one project's values and names, an officer's too, prompts, and clears them from its properties.",
);

/**
 * The agentic office's save, said once in place of the closing: no claim, no turn; each receipt names ao undo and
 * the lines it held back. The skill says the reply names no tool, and that a file something is made from stays as it is.
 */
export const AO_SAVE: readonly GuideLine[] = [
  both(
    fact("A save lays the folder out again"),
    advice(": read only what its receipt names, never ao open"),
    fact("."),
  ),
  fact("A new file in this look: ao new <new.docx> --like <file>."),
];

/** What turned tracking on (FolderSwitches.trackedBy), or the protection that has every edit tracked. */
const BY: Readonly<Record<string, string>> = {
  file: ", as the file's Track Changes setting is",
  asked: ", as --track asked",
  protection: ", as the file's protection asks",
};

/** Outside the tracked state, only the one switch a request for tracked changes needs. */
export const aoModeLine = (view: ViewContext, tracked: boolean, by?: string): string =>
  view.mode === "tracked"
    ? `Tracked changes on${BY[by ?? ""] ?? ""}: ao save --author "Name" signs your edits, else "${view.viewer.author}".`
    : tracked
      ? `Tracked changes off: ao save --track tracks edits, --author "Name" names them.`
      : "Asked for tracked changes or a redline: ao save --track.";
