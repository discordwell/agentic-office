// ao check on comments and notes of more than one person: one that still names who wrote it and holds other words than
// theirs, one that stands right on another's, one put in twice at its place, those brought into a PDF without the date
// they had, new ones under a name that is nobody's, and a person's whose name a program took off.
import { afterEach, expect, it } from "vitest";
import { XSheet } from "@agentic-office/bench/generator/xlsx";
import { runAo } from "./cli.ts";
import { bookFile } from "./testing/books.ts";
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
function letter(author: string, words: string, date = "2031-05-04T09:00:00Z"): string {
  const file = wordFile(
    "Lock gates.docx",
    para("The gate at Fennock Lock was hung in May.") +
      '<w:p><w:r><w:t>It is painted</w:t></w:r><w:commentRangeStart w:id="0"/><w:r><w:t> each spring.</w:t></w:r><w:commentRangeEnd w:id="0"/><w:r><w:commentReference w:id="0"/></w:r></w:p>',
  );
  withComments(file, `<w:comment w:id="0" w:author="${author}" w:initials="X" w:date="${date}"><w:p><w:r><w:t>${words}</w:t></w:r></w:p></w:comment>`);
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
  // One of a later day, in the place of theirs.
  expect(await findings(letter("Odalys Marrack", other, "2031-06-11T14:30:00Z"), letter("Odalys Marrack", THEIRS))).toEqual([]);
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

it("takes each old note for one of the new ones alone, the one most like it", async () => {
  const [date, own] = ["20310504090000Z", "The path floods by the lock in March, so it stays shut until the bank is raised there."];
  const old = plan(note("Odalys Marrack", own, 700, date));
  const reworded = note("Odalys Marrack", "The path floods by the lock in March, but the bank was raised last week: open it.", 700, date);
  const more = note("Odalys Marrack", "The bank by the lock is paid for: we send the money in March.", 600, date);
  const line = `- page 1: the note there is signed Odalys Marrack and no longer says what they wrote, "The path floods by the lock in March, so it stays shut until the bank is raised…". Leave their words as they were and put yours in a note of your own, unless the request asks to reword theirs.`;
  expect(await findings(plan(more, reworded), old)).toEqual([line]);
  // Theirs with a word mended, and another of theirs beside it.
  expect(await findings(plan(more, note("Odalys Marrack", own.replace("raised", "mended"), 700, date)), old)).toEqual([]);
});

it("names a new note that stands on the words and on a sign beside them too", async () => {
  const words = "Which week is that?";
  const both = [marked("Odalys Marrack", words), note("Odalys Marrack", words, 700, "20310504090000Z")];
  expect(await findings(plan(...both), plan())).toEqual([
    `- page 1: the new note "${words}" is there twice, on a highlight and a sign with the same words, so a list of comments shows it twice. Keep the words on one of the two.`,
  ]);
  expect(await findings(plan(marked("Odalys Marrack", "See the note beside it."), note("Odalys Marrack", words, 700, "20310504090000Z")), plan())).toEqual([]);
});

it("counts a new note once that stands on two marks and a sign", async () => {
  const words = "Which week is that?";
  const signed = (...tops: readonly number[]): string[] => tops.map((top) => marked("Odalys Marrack", words).replace("72 696 240", `72 ${top - 6} 240`));
  const now = plan(...signed(702, 690), note("Odalys Marrack", words, 700, "20310504090000Z"));
  expect(await findings(now, plan())).toEqual([
    `- page 1: the new note "${words}" is there 3 times, on a highlight and a sign with the same words, so a list of comments shows it 3 times. Keep the words on one of them.`,
  ]);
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

it("names a new note on the very words another of the same person marks, and none of somebody else's", async () => {
  const first = marked("Odalys Marrack", "Which week is that?");
  const second = marked("Odalys Marrack", "Say who paints it.");
  expect(await findings(plan(first, second), plan())).toEqual([
    '- page 1: the note "Say who paints it." of Odalys Marrack marks the very words that the note "Which week is that?" of Odalys Marrack marks, so a click on them opens one of the two. Put both into one note, or mark for each only the words it is about.',
  ]);
  expect(await findings(plan(first, second.replace("72 696 240", "72 696 140")), plan())).toEqual([]);
  expect(await findings(plan(first, marked("Piers Torrand", "Say who paints it.")), plan(first))).toEqual([]);
  expect(await findings(plan(first, second), plan(first, second))).toEqual([]);
});

it("names new notes that carry no name where a library left it out, but not ao's own, nor one of a program nobody can tell, and not where the file's older ones have none either", async () => {
  const bare = (words: string, top: number, name = "fitz-A0"): string => note("", words, top, "20310504090000Z").replace(" /T ()", ` /NM (${name})`);
  const said = (n: string): string =>
    `- page 1: ${n} so nobody can tell whose it is. Sign it with your own name, or the one the request asks for (PyMuPDF: annot.set_info(title="…"), annot.update()).`;
  expect(await findings(plan(bare("Which week?", 700)), plan())).toEqual([said("1 new note carries no name,")]);
  expect(await findings(plan(bare("Which week?", 700, "ao-note-1"), bare("Which month?", 600, "k-1"), note("Claude", "Which day?", 500, "20310504090000Z")), plan())).toEqual([]);
  expect(await findings(plan(bare("Which week?", 700), bare("Which day?", 500)), plan(bare("Which week?", 700)))).toEqual([]);
  expect(await findings(letter("", THEIRS), wordFile("Lock gates.docx", para("The gate at Fennock Lock was hung in May.") + para("It is painted each spring.")))).toEqual([
    `- the comment "The gate was hung late, in May. Take th…": 1 new comment carries no name, so nobody can tell whose it is. Sign it with your own name, or the one the request asks for (python-docx: comment.author = "…", comment.initials = "…").`,
  ]);
});

/** A workbook of three locks with notes in column B, from row 2 on. */
function locks(...notes: readonly (readonly [author: string, text: string])[]): string {
  const s = new XSheet("Locks");
  s.line(1, 1, [{ v: "Lock" }, { v: "Gates" }]);
  for (const [k, name] of ["Fennock", "Marl", "Upper Dray"].entries()) s.line(k + 2, 1, [{ v: name }, { v: 2 + k }]);
  for (const [k, [author, text]] of notes.entries()) s.notes.push({ ref: `B${k + 2}`, author, text });
  return bookFile("Locks.xlsx", [s]);
}

it("names a workbook's notes whose names a save took off, with who wrote them, and new ones under the name it puts there", async () => {
  const [hers, his, own] = ["Counted from the towpath.", "One was mended in June.", "Not in the list of 2030."];
  const old = locks(["Odalys Marrack", hers], ["Piers Torrand", his]);
  const sign = (name: string): string => `openpyxl: cell.comment.author = "${name}", after the last save by LibreOffice, which takes every note's name off`;
  expect(await findings(locks(["Unknown Author", hers], ["Unknown Author", his], ["Unknown Author", own]), old)).toEqual([
    `- sheet "Locks", B2 and 1 more: 2 notes no longer say who wrote them, Odalys Marrack and Piers Torrand: they are signed "Unknown Author" now. Put each name back (${sign("Odalys Marrack")}), unless the request asks to take names out.`,
    '- sheet "Locks", B4: 1 new note is signed "Unknown Author", a name that a program fills in. Sign it with your own name, or the one the request asks for, in the same way.',
  ]);
  expect(await findings(locks(["Odalys Marrack", hers], ["Piers Torrand", his], ["openpyxl", own]), old)).toEqual([
    `- sheet "Locks", B4: 1 new note is signed "openpyxl", a name that a program fills in. Sign it with your own name, or the one the request asks for (${sign("…")}).`,
  ]);
  // One signed as who wrote it, one of ao's own, which names nobody, and one under the name the older ones have too.
  for (const author of ["Claude", "", "Odalys Marrack"]) expect(await findings(locks(["Odalys Marrack", hers], ["Piers Torrand", his], [author, own]), old), author).toEqual([]);
  expect(await findings(locks(["Unknown Author", hers], ["Unknown Author", own]), locks(["Unknown Author", hers]))).toEqual([]);
});

it("names a kept note that speaks to a person whose own notes were all taken out, and none that speaks of them", async () => {
  const date = "20310504090000Z";
  const to = (words: string): string => note("Odalys Marrack", words, 700, date);
  const theirs = [note("Piers Torrand", "The crop is poor, sorry.", 640, date), note("Piers T \\(Dray Press\\)", "Kerning is off here.", 580, date)];
  const asked = "Piers, can you mend these before Friday?";
  const said = (what: string, seen: string): string =>
    `- ${seen} by Odalys Marrack speaks to Piers Torrand, whose own ${what}s are all out of the file. Take it out as well if whoever gets the file is not to read theirs, or say in your reply that it stays.`;
  const speaks = async (now: string, old: string): Promise<string[]> => (await findings(now, old)).filter((l) => l.includes(" speaks to "));
  for (const words of [asked, "Thanks Piers - in the next round.", "Piers please look at this"]) {
    expect(await speaks(plan(to(words)), plan(to(words), ...theirs)), words).toEqual([said("note", `page 1: the note "${words}"`)]);
  }
  for (const words of ["Piers is away until Friday.", "Ask Piers, the painter.", "Which week?"]) expect(await speaks(plan(to(words)), plan(to(words), ...theirs)), words).toEqual([]);
  // One of theirs is left, one of that first name; the note is new.
  expect(await speaks(plan(to(asked), ...theirs.slice(1)), plan(to(asked), ...theirs))).toEqual([]);
  expect(await speaks(plan(to(asked)), plan(...theirs))).toEqual([]);
  expect(await speaks(locks(["Odalys Marrack", asked]), locks(["Odalys Marrack", asked], ["Piers Torrand", "Counted from the towpath."]))).toEqual([
    said("note", `sheet "Locks", B2: the note "${asked}"`),
  ]);
});

it("names each sheet whose notes lost their names, with its own first cell", async () => {
  const book = (author: string): string => {
    const sheets = ["Upper reach", "Lower reach"].map((name, n) => {
      const s = new XSheet(name);
      s.line(1, 1, [{ v: "Lock" }, { v: "Gates" }]);
      for (let k = 2; k <= 3 - n; k++) {
        s.line(k, 1, [{ v: `Lock ${k}` }, { v: 2 + k }]);
        s.notes.push({ ref: `B${k}`, author, text: `Counted from the towpath, ${name} ${k}.` });
      }
      return s;
    });
    return bookFile("Reaches.xlsx", sheets);
  };
  expect(await findings(book("Unknown Author"), book("Odalys Marrack"))).toEqual([
    expect.stringMatching(/^- sheet "Upper reach", B2 and 1 more; sheet "Lower reach", B2: 3 notes no longer say who wrote them, Odalys Marrack: they are signed "Unknown Author" now\. /u),
  ]);
});

it("names new notes signed each with what it is about, and none signed with people's names or with one label", async () => {
  const signed = (...authors: readonly string[]): string => plan(...authors.map((a, k) => note(a, `Is point ${k + 1} settled?`, 700 - k * 60, "20310504090000Z")));
  expect(await findings(signed("2.1 Paddle gear", "3.4 Handrails", "Schedule B, item 6"), plan())).toEqual([
    '- page 1 and 2 more: 3 new notes are signed "2.1 Paddle gear", "3.4 Handrails" and "Schedule B, item 6", which are no names, so nobody can tell whose they are. Sign them with your own name, or the one the request asks for (PyMuPDF: annot.set_info(title="…"), annot.update()), and leave what each is about to its words.',
  ]);
  expect(await findings(signed("Odalys Marrack", "Reviewer 2", "Reviewer 3"), plan())).toEqual([]);
  expect(await findings(signed("Reviewer 1", "Reviewer 2", "Reviewer 3"), plan())).toEqual([]);
});
