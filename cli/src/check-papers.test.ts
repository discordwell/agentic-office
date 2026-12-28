// ao check on test papers, recipes, rotas and scales: marks in brackets and what the text says of them all, a key with
// another number of answers, amounts of which one was not reckoned anew, bounds with a gap, and a name twice in a round.
import { afterEach, expect, it } from "vitest";
import { runAo } from "./cli.ts";
import { removeCopies } from "./testing/files.ts";
import { para } from "./testing/toc.ts";
import { wordFile } from "./testing/word.ts";

afterEach(removeCopies);

type Block = string | readonly (readonly string[])[];
const row = (cells: readonly string[]): string => `<w:tr>${cells.map((c) => `<w:tc><w:tcPr><w:tcW w:w="2400" w:type="dxa"/></w:tcPr>${para(c)}</w:tc>`).join("")}</w:tr>`;
const table = (rows: readonly (readonly string[])[]): string =>
  `<w:tbl><w:tblPr><w:tblStyle w:val="TableGrid"/><w:tblW w:w="0" w:type="auto"/></w:tblPr><w:tblGrid>${(rows[0] ?? []).map(() => '<w:gridCol w:w="2400"/>').join("")}</w:tblGrid>${rows.map(row).join("")}</w:tbl>${para("")}`;
const file = (blocks: readonly Block[]): string =>
  wordFile("Quay.docx", blocks.map((b) => (typeof b !== "string" ? table(b) : b.startsWith("# ") ? para(b.slice(2), "Heading1") : para(b))).join(""));
async function said(now: readonly Block[], old: readonly Block[]): Promise<string[]> {
  const { text } = await runAo(["check", file(now), "--against", file(old)], { PATH: "" });
  return text.split("\n").filter((l) => l.startsWith("- "));
}
const AS_GIVEN = "Put right the one that is wrong, or, if these figures were given so, leave them and name this in your reply.";

const HEAD = "Answer all four questions. There are 14 marks in all.";
const [MOON, RISE, PARTS, LONG] = ["What pulls the tide? (2 marks)", "Why does a spring tide rise higher? (5 marks)", "Name three parts of a mooring. (3 marks)", "How long is a tide? (4 marks)"];
const numbered = (...lines: readonly string[]): string[] => lines.map((l, k) => `${k + 1}. ${l}`);

it("names the sum of the marks and the number of questions once a question was taken out", async () => {
  const old = ["# Tides", HEAD, ...numbered(MOON, RISE, PARTS, LONG)];
  expect(await said(["# Tides", HEAD, ...numbered(MOON, RISE, LONG)], old)).toEqual([
    `- the text ("${HEAD}"): "14 marks" was the sum of the marks in brackets, and they make 11 now. ${AS_GIVEN}`,
    `- the text ("${HEAD}"): "four questions" was the number of the lines with marks in brackets, and there are 3 now. ${AS_GIVEN}`,
  ]);
  expect(await said(["# Tides", "Answer all three questions. There are 11 marks in all.", ...numbered(MOON, RISE, LONG)], old)).toEqual([]);
});

it("names a key that answers more questions than there are, in lines or in a table", async () => {
  const asked = numbered("Which boat is widest?", "Which knot holds a ring?", "Which wood lasts?");
  const fewer = numbered("Which boat is widest?", "Which wood lasts?");
  const lines = ["# Answers", ...numbered("The barge", "A bowline", "Oak")];
  expect(await said(["# Quiz", ...fewer, ...lines], ["# Quiz", ...asked, ...lines])).toEqual([
    '- the text ("Answers"): "Answers" has 3 answers for 2 questions, and had as many as there were. Give each question its own answer, by the number it has now.',
  ]);
  const key: Block[] = ["# Key", [["Question", "1", "2", "3"], ["Answer", "b", "a", "a"]]];
  expect(await said(["# Quiz", ...fewer, ...key], ["# Quiz", ...asked, ...key])).toEqual([expect.stringContaining('"Key" has 3 answers for 2 questions')]);
  expect(await said(["# Quiz", ...fewer, "# Answers", ...numbered("The barge", "Oak")], ["# Quiz", ...asked, ...lines])).toEqual([]);
});

it("names the amount that was not reckoned anew for more people, and all of them where none was", async () => {
  const stew = (serves: string, ...amounts: readonly string[]): Block[] => ["# Fish stew", serves, [["What", "Amount"], ...["Cod", "Potatoes", "Cream", "Leeks"].map((w, k) => [w, amounts[k] ?? ""])]];
  const old = stew("Serves 10", "2 kg", "1.5 kg", "500 ml", "5");
  expect(await said(stew("Serves 20", "4 kg", "3 kg", "1 l", "5"), old)).toEqual([
    '- a table\'s row ("Leeks | 5"): "5" stands as it was, and the other 3 amounts are 2 times what they were, as 10 went to 20. Reckon it for 20 too, or, if it is meant to stay, name it in your reply.',
  ]);
  expect(await said(stew("Serves 20", "2 kg", "1.5 kg", "500 ml", "5"), old)).toEqual([
    '- the text ("Serves 20"): it said 10, and the 4 amounts that go with it, "2 kg" and the others, stand as they were. Reckon the amounts for 20, or, if they hold for it too, name it in your reply.',
  ]);
  expect(await said(stew("Serves 20", "4 kg", "3 kg", "1 l", "10"), old)).toEqual([]);
});

it("names bounds that leave numbers out, or have some twice", async () => {
  const grades = (a: string): Block[] => ["# Grades", [["Grade", "Marks"], ["A", a], ["B", "65 to 79"], ["C", "50 to 64"], ["D", "0 to 49"]]];
  expect(await said(grades("85 to 100"), grades("80 to 100"))).toEqual([
    '- a table\'s row ("A | 85 to 100"): each row under "Marks" began where the one before it ended, and "85 to 100" comes after "65 to 79" now: 80 to 84 are in none of them. Make the bounds follow one another again, or, if they were given so, leave them and name this in your reply.',
  ]);
  expect(await said(grades("75 to 100"), grades("80 to 100"))).toEqual([expect.stringContaining("75 to 79 are in two of them")]);
  // A lower and an upper bound, each in a column of its own.
  const dues = (to: string): Block[] => ["# Dues", [["From (m)", "To (m)", "Dues"], ["0", "5", "£40"], ["5", to, "£60"], ["8", "12", "£90"], ["12", "20", "£140"]]];
  expect(await said(dues("7"), dues("8"))).toEqual([expect.stringContaining('each row under "From (m)" began where the one before it ended, and "8 to 12" comes after "5 to 7" now: 7 to 8 are in none of them')]);
});

it("names somebody who stands twice in one round, or at two tables, and not the choices of a survey", async () => {
  const rota = (...wed: readonly string[]): Block[] => ["# Duties", [["Day", "Morning", "Evening"], ["Mon", "Ines", "Tove"], ["Tue", "Per", "Ines"], ["Wed", ...wed], ["Thu", "Marta", "Per"]]];
  expect(await said(rota("Tove", "Tove"), rota("Tove", "Marta"))).toEqual([
    '- a table\'s row ("Wed | Tove | Tove"): "Tove" stands twice at "Day" Wed now, where nobody stood twice in any. Put right the one that is wrong, or, if both are meant, name it in your reply.',
  ]);
  const seats = (second: string): Block[] => ["# Seats", [["Table", "Guests"], ["1", "Ines Ode, Tove Berg, Per Strand"], ["2", second]]];
  expect(await said(seats("Marta Lind, Ann Teal, Per Strand"), seats("Marta Lind, Ann Teal, Karl Wren"))).toEqual([expect.stringContaining('"Per Strand" stands here and in the row "1" now, where each name stood once')]);
  // Two of a family in a list with the first names behind the comma.
  const rowers = (...more: readonly string[]): Block[] => ["# Rowers", [["Name", "Boat"], ...["Alder, Ines", "Berg, Tove", "Curlew, Per", ...more].map((n, k) => [n, `${k + 1}`])]];
  expect(await said(rowers("Teal, Ann", "Alder, Britt"), rowers("Teal, Ann"))).toEqual([]);
  const holds = (...more: readonly (readonly string[])[]): Block[] => ["# Rules", [["Rule", "Holds for"], ["Tar in dry weather", "All"], ["Tie up at both ends", "Tern, Wren, Teal, Heron, Curlew, Gannet"], ["Keep the lamp lit", "All"], ...more]];
  expect(await said(holds(["Land at the slip", "Tern"]), holds())).toEqual([]);
  const survey = (last: string): Block[] => ["# Answers of the crew", [["ID", "First choice", "Second choice"], ["1", "Tern", "Heron"], ["2", "Heron", "Wren"], ["3", "Wren", "Tern"], ["4", "Tern", last]]];
  expect(await said(survey("Tern"), survey("Wren"))).toEqual([]);
});
