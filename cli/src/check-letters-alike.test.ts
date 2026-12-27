// Letters made for a list of people in one Word file: ao check names the one that greets another of them, or asks for a
// sum that its own table has not, where each of the others does as it should.
import { afterEach, expect, it } from "vitest";
import { runAo } from "./cli.ts";
import { cellText, table } from "./testing/clauses.ts";
import { removeCopies } from "./testing/files.ts";
import { PAGE_BREAK, para } from "./testing/toc.ts";
import { wordFile } from "./testing/word.ts";

afterEach(removeCopies);

interface To {
  readonly name: string;
  readonly dues: number;
  readonly greets?: string;
  readonly asks?: string;
}
const TO: readonly To[] = [
  { name: "Tove Berg", dues: 480 },
  { name: "Marta Lind", dues: 510 },
  { name: "Per Strand", dues: 390 },
  { name: "Ines Ode", dues: 1875 },
];
const pounds = (n: number): string => `£${n.toLocaleString("en-GB", { minimumFractionDigits: 2 })}`;
const letter = ({ name, dues, greets = name, asks = pounds(dues) }: To): string =>
  [
    ...[name, "4 Oar Street", `Dear ${greets},`, "Your boat has a place in the oar loft for another year."].map((t) => para(t)),
    table(["For", "Amount"].map(cellText), ["The year", pounds(dues)].map(cellText)),
    ...[`Please pay ${asks} by the end of March. A key costs £15 more.`, "Yours sincerely,", "Odalys Marrack"].map((t) => para(t)),
  ].join("");

async function said(letters: readonly To[]): Promise<string[]> {
  const { text } = await runAo(["check", wordFile("Letters.docx", letters.map(letter).join(PAGE_BREAK))], { PATH: "" });
  return text.split("\n").filter((l) => l.startsWith("- the letter "));
}
const [TOVE, MARTA, PER, INES] = TO as readonly [To, To, To, To];

it("names a letter that greets another of the people written to", async () => {
  expect(await said(TO)).toEqual([]);
  expect(await said([TOVE, { ...MARTA, greets: "Tove Berg" }, PER, INES])).toEqual([
    `- the letter under "Marta Lind": it begins "Dear Tove Berg,", who has a letter of their own, while each of the other 3 greets whom it is addressed to. Greet whom it is to.`,
  ]);
  // By a short name, or by the family's name.
  expect(await said([TOVE, { ...MARTA, greets: "Mattie" }, PER, INES])).toEqual([]);
  expect(await said([TOVE, { ...MARTA, greets: "Ms Lind" }, PER, INES])).toEqual([]);
});

it("names a letter that asks for a sum its table has not", async () => {
  expect(await said([TOVE, MARTA, PER, { ...INES, asks: "£1,785.00" }])).toEqual([
    `- the letter that begins "Dear Ines Ode,": £1,785.00 in "Please pay £1,785.00 by the end of March. A key…" stands nowhere in its table, as the amounts of each of the other 3 letters do in theirs. Put right the one that is wrong.`,
  ]);
  expect(await said([TOVE, { ...MARTA, asks: "£510" }, PER, INES])).toEqual([]);
  // Two that differ are no slip in one.
  expect(await said([TOVE, MARTA, { ...PER, asks: "£195.00" }, { ...INES, asks: "£937.50" }])).toEqual([]);
});

it("does not name a letter whose two amounts together come to one of its table", async () => {
  expect(await said([TOVE, { ...MARTA, asks: "£410, as £100 of it is here already," }, PER, INES])).toEqual([]);
  expect(await said([TOVE, { ...MARTA, asks: "£420, as £100 of it is here already," }, PER, INES])).toHaveLength(1);
});
