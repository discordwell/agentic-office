// ao check on a Word file a script wrote with Markdown's marks, a program's codes or its word for no value left in the
// words; and nothing for a writer's own stars and brackets, a path, code set as code, a text about such marks, or what
// the old file showed. A mark of ao's own text of the file that stands as words is named too.
import { afterEach, expect, it } from "vitest";
import { runAo } from "./cli.ts";
import { copied, removeCopies } from "./testing/files.ts";
import { para } from "./testing/toc.ts";
import { wordFile } from "./testing/word.ts";

afterEach(removeCopies);

async function findings(now: string, old?: string): Promise<string[]> {
  const { text } = await runAo(["check", now, ...(old === undefined ? [] : ["--against", old])], { PATH: "" });
  return text.split("\n").filter((l) => l.startsWith("- "));
}

const file = (...lines: readonly string[]): string => wordFile("Berths.docx", lines.map((l) => para(l)).join(""));
const cells = (...words: readonly string[]): string =>
  `<w:tbl><w:tblPr><w:tblW w:w="0" w:type="auto"/></w:tblPr><w:tblGrid><w:gridCol w:w="3000"/></w:tblGrid>${words.map((w) => `<w:tr><w:tc><w:tcPr><w:tcW w:w="3000" w:type="dxa"/></w:tcPr>${para(w)}</w:tc></w:tr>`).join("")}</w:tbl>${para("Paid by the month.")}`;

it("names Markdown's marks left in the words, once", async () => {
  const now = file("## Fees", "**Bring a rope** and a lamp.", "|---|---|", "See [the tide table](https://example.org/tides).", "Boats moor by the stern.");
  const said =
    '- the text: Markdown\'s marks stand in the words: "## Fees", "**Bring a rope**", "|---|---|" and 1 more. Give the words the look the marks mean, bold, a heading, a table or a link, and take the marks out.';
  expect(await findings(now)).toEqual([said]);
  expect(await findings(now, file("Boats moor by the stern."))).toEqual([said]);
  expect(await findings(now, copied(now, "was.docx"))).toEqual([]);
});

it("names a program's codes, the values it wrote out for itself, and its word for no value in a cell", async () => {
  expect(await findings(file("Pier A\\nPier B", "Larch &amp;amp; Lowe"))).toEqual([
    '- the text: a program\'s codes stand in the words: "A\\nPier", "&amp;". Write what each stands for, a new line for \\n, "&" for &amp;.',
  ]);
  expect(await findings(file("Moored: ['Tern', 'Skua'] since datetime.date(2026, 5, 4)."))).toEqual([
    `- the text: values as a program writes them stand in the words: "['Tern', 'Skua']", "datetime.date(2026, 5, 4)". Write what a reader would, the items of a list without its brackets and quotes, a day as a date.`,
  ]);
  // Once, and not as a place that nobody filled in too.
  expect(await findings(wordFile("Berths.docx", cells("Dues", "£310", "£nan")))).toEqual([
    '- the text: a cell shows "£nan", a program\'s word for no value. Write the value there, or leave the cell empty.',
  ]);
  expect(await findings(wordFile("Berths.docx", cells("Depth", "2.4 m", "nan", "nan")))).toEqual([
    '- the text: 2 cells show "nan", a program\'s word for no value. Write the value there, or leave the cell empty.',
  ]);
});

it("names days written with the midnight a program gives them, and none in a log that tells other times or goes on with them", async () => {
  const log = file("Moored 2026-05-04 00:00:00", "Cast off 2026-05-06 00:00:00");
  expect(await findings(log)).toEqual([
    '- the text: midnights that a program puts behind days stand in the words: "2026-05-04 00:00:00", "2026-05-06 00:00:00". Write each day as a reader would, without that time.',
  ]);
  expect(await findings(file("Moored 2026-05-04 00:00:00", "Cast off 2026-05-06 17:20:00"))).toEqual([]);
  expect(await findings(file("Moored 2026-05-04 00:00:00", "Cast off 2026-05-06 00:00:00", "Moored 2026-05-09 00:00:00"), log)).toEqual([]);
});

it("names figures as a program holds them, and none that a writer sets so", async () => {
  expect(await findings(file("Berths let rose by 12.700000000000001% to 64.", "The quay took £1200.0, all of it in May."))).toEqual([
    '- the text: figures as a program holds them stand in the words: "12.700000000000001%", "£1200.0". Round each as the figures round it are, a whole amount without its .0.',
  ]);
  expect(await findings(file("The new quay costs $250.0 million, a berth £1200.50, and £12,400.0 in all.", "Pi is 3.14159265358979.", "Part 100.0.2 of the rules, 12.75% and 0.333333 of it."))).toEqual([]);
});

it("says nothing of a writer's own marks, a path, or a text about them", async () => {
  expect(await findings(file("Depth 2.4 m** at low tide", "** Read at noon.", "#1 berth is free", "The file is in D:\\boats\\new\\notes.", "Fees [see part 3] (in euro)", "Its __main__ stays as it is."))).toEqual([]);
  expect(await findings(wordFile("Berths.docx", cells("Allergies", "None")))).toEqual([]);
  expect(await findings(file("In Markdown, **words** are bold.", "## makes a heading."))).toEqual([]);
});

it("names a mark of ao's own that stands as words, and four stars left of bold words", async () => {
  const was = file("The boats moor by the stern.");
  expect(await findings(file("[Title] The orchard in May", "Signed, Ines Ode****", "The boats moor by the stern."), was)).toEqual([
    '- the text: marks of ao\'s for a line\'s style or look stand in the words: "[Title] The orchard in May". Give the line that style or look, and take the mark out.',
    '- the text: marks for bold words that are gone stand in the words: "Ode****". Take them out.',
  ]);
  // A form's own brackets, a house's stars and a word with letters hidden.
  expect(await findings(file("[Title] First name", "[Surname] As in the passport", "We stay at the Hotel Alba****", "Well, d****", "The boats moor by the stern."), was)).toEqual([]);
  expect(await findings(file("[Title] The orchard in June"), file("[Title] The orchard in May"))).toEqual([]);
});
