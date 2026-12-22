// ao check on comments and notes of more than one person: one that still names who wrote it and holds other words than
// theirs, one that stands right on another's, one put in twice at its place, and those brought into a PDF without the date
// they had.
import { afterEach, expect, it } from "vitest";
import { runAo } from "./cli.ts";
import { removeCopies, written } from "./testing/files.ts";
import { pdfBytes, stream } from "./testing/pdf-bytes.ts";
import { para } from "./testing/toc.ts";
import { withComments, wordFile } from "./testing/word.ts";

afterEach(removeCopies);

async function findings(now: string, old: string): Promise<string[]> {
  const { text } = await runAo(["check", now, "--against", old], { PATH: "" });
  return text.split("\n").filter((l) => l.startsWith("- "));
}

const THEIRS = "The gate was hung late, in May. Take this line out next year.";
/** A letter with one comment by `author`. */
function letter(author: string, words: string): string {
  const file = wordFile(
    "Lock gates.docx",
    para("The gate at Fennock Lock was hung in May.") +
      '<w:p><w:r><w:t>It is painted</w:t></w:r><w:commentRangeStart w:id="0"/><w:r><w:t> each spring.</w:t></w:r><w:commentRangeEnd w:id="0"/><w:r><w:commentReference w:id="0"/></w:r></w:p>',
  );
  withComments(file, `<w:comment w:id="0" w:author="${author}" w:initials="X" w:date="2031-05-04T09:00:00Z"><w:p><w:r><w:t>${words}</w:t></w:r></w:p></w:comment>`);
  return file;
}

it("names a comment that says something else than the one whose name it carries wrote", async () => {
  const other = "The gate was hung as planned; the painter is paid from the lock fund. Ask the warden.";
  expect(await findings(letter("Odalys Marrack", other), letter("Odalys Marrack", THEIRS))).toEqual([
    `- the comment "The gate was hung as planned; the paint…": the comment there is signed Odalys Marrack and no longer says what they wrote, "${THEIRS}". Leave their words as they were and put yours in a comment of your own, unless the request asks to reword theirs.`,
  ]);
  // Theirs with a word mended, or with more after it; and a program's own.
  expect(await findings(letter("Odalys Marrack", THEIRS.replace("May", "June")), letter("Odalys Marrack", THEIRS))).toEqual([]);
  expect(await findings(letter("Odalys Marrack", `${THEIRS} Done.`), letter("Odalys Marrack", THEIRS))).toEqual([]);
  expect(await findings(letter("Claude", other), letter("Claude", THEIRS))).toEqual([]);
});

const FONT = "<< /Type /Font /Sub#74ype /Type1 /BaseFont /Helvetica >>";
const note = (author: string, words: string, top: number, date: string): string =>
  `<< /Type /Annot /Sub#74ype /Text /P 3 0 R /Re#63t [540 ${top - 18} 558 ${top}] /T (${author}) /Contents (${words}) /F 4${date === "" ? "" : ` /M (D:${date})`} >>`;
const plan = (...notes: readonly string[]): string =>
  written(
    `Towpath plan, ${["bare", "hers", "both"][notes.length] ?? "more"}.pdf`,
    pdfBytes([
      "<< /Type /Catalog /Pages 2 0 R >>",
      "<< /Type /Pages /Kids [3 0 R] /Count 1 >>",
      `<< /Type /Page /Parent 2 0 R /MediaBox [0 0 612 792] /Contents 4 0 R /Resources << /Font << /F 5 0 R >> >> /Annots [${notes.map((_, k) => `${6 + k} 0 R`).join(" ")}] >>`,
      stream("", "BT /F 11 Tf 72 700 Td (The towpath is closed in March.) Tj ET"),
      FONT,
      ...notes,
    ]),
  );

/** The words marked with a note of their own, level with the sign that `note` draws at 700. */
const marked = (author: string, words: string): string => note(author, words, 702, "20310504090000Z").replace("/Text", "/Highlight").replace(/540 \d+ 558/u, "72 696 240");

it("names a new note that stands on the words and on a sign beside them too", async () => {
  const words = "Which week is that?";
  const both = [marked("Odalys Marrack", words), note("Odalys Marrack", words, 700, "20310504090000Z")];
  expect(await findings(plan(...both), plan())).toEqual([
    `- page 1: the new note "${words}" is there twice, on a highlight and a sign with the same words, so a list of comments shows it twice. Keep the words on one of the two.`,
  ]);
  expect(await findings(plan(marked("Odalys Marrack", "See the note beside it."), note("Odalys Marrack", words, 700, "20310504090000Z")), plan())).toEqual([]);
});

it("names a note set right on another's and one brought over without its date", async () => {
  const hers = note("Odalys Marrack", "Which week?", 700, "20310504090000Z");
  const his = (top: number, date: string): string => note("Piers Torrand", "The ferry runs then too.", top, date);
  expect(await findings(plan(hers, his(700, "")), plan(hers))).toEqual([
    '- page 1: the note "The ferry runs then too." of Piers Torrand stands right on the note "Which week?" of Odalys Marrack, so the page shows one sign for the two. Move it beside the other.',
    '- the file: the note "The ferry runs then too." of Piers Torrand has no date, where the notes it had all have one. Set /M to when each was written: for one out of another file, its date there.',
  ]);
  expect(await findings(plan(hers, his(640, "20310505090000Z")), plan(hers))).toEqual([]);
});
