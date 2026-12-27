// ao check on what a text gives of its own figures: a table's average, highest, lowest and number of rows, amounts typed
// as lines with a colon or a tab, the average that a sentence tells of a table. One of them changed alone is named with
// what the others make, once; a rule that only looks like the highest of its column is not.
import { afterEach, expect, it } from "vitest";
import { runAo } from "./cli.ts";
import { removeCopies } from "./testing/files.ts";
import { para } from "./testing/toc.ts";
import { wordFile } from "./testing/word.ts";

afterEach(removeCopies);

type Block = string | readonly (readonly string[])[];
const row = (cells: readonly string[]): string => `<w:tr>${cells.map((c) => `<w:tc><w:tcPr><w:tcW w:w="2400" w:type="dxa"/></w:tcPr>${para(c)}</w:tc>`).join("")}</w:tr>`;
const table = (rows: readonly (readonly string[])[]): string =>
  `<w:tbl><w:tblPr><w:tblStyle w:val="TableGrid"/><w:tblW w:w="0" w:type="auto"/></w:tblPr><w:tblGrid>${(rows[0] ?? []).map(() => '<w:gridCol w:w="2400"/>').join("")}</w:tblGrid>${rows.map(row).join("")}</w:tbl>`;
const line = (text: string): string => `<w:p>${text.split("\t").map((t) => `<w:r><w:t xml:space="preserve">${t}</w:t></w:r>`).join("<w:r><w:tab/></w:r>")}</w:p>`;
const file = (blocks: readonly Block[]): string => wordFile("Quay.docx", `${para("The boats", "Heading1")}${blocks.map((b) => (typeof b === "string" ? line(b) : table(b))).join("")}${para("They lie at the long quay.")}`);
async function said(was: readonly Block[], is: readonly Block[]): Promise<string[]> {
  const { text } = await runAo(["check", file(is), "--against", file(was)], { PATH: "" });
  return text.split("\n").filter((l) => l.startsWith("- "));
}
const GIVEN = "Put right the one that is wrong, or, if these figures were given so, leave them and name this in your reply.";

const dues = (punt: string, ...last: readonly (readonly string[])[]): Block => [["Boat", "Dues"], ["Gig", "£400"], ["Punt", punt], ["Barge", "£350"], ["Skiff", "£200"], ...last];
it("names a typed average, highest or lowest that the figures over it no longer make", async () => {
  expect(await said([dues("£250", ["Average", "£300"])], [dues("£290", ["Average", "£300"])])).toEqual([`- a table's row ("Average | £300"): "£300" was the average of the 4 figures over it, and that is £310 now. ${GIVEN}`]);
  expect(await said([dues("£250", ["Average", "£300"])], [dues("£290", ["Average", "£310"])])).toEqual([]);
  const ends = (highest: string): readonly (readonly string[])[] => [["Highest", highest], ["Lowest", "£200"]];
  expect(await said([dues("£250", ...ends("£400"))], [dues("£450", ...ends("£400"))])).toEqual([expect.stringContaining('"£400" was the highest of the 4 figures over it, and that is £450 now.')]);
  expect(await said([dues("£250", ...ends("£400"))], [dues("£450", ...ends("£450"))])).toEqual([]);
});

it("leaves a maximum that is a rule, though a row reaches it", async () => {
  const seats = (gig: string): Block => [["Boat", "Seats taken"], ["Gig", gig], ["Punt", "4"], ["Barge", "6"], ["Maximum", "8"]];
  expect(await said([seats("8")], [seats("7")])).toEqual([]);
});

it("names a number of rows once a row went", async () => {
  const berths = (...rows: readonly (readonly string[])[]): Block => [["Boat", "Berth"], ["Gig", "A1"], ["Punt", "A2"], ...rows];
  expect(await said([berths(["Barge", "B1"], ["Skiff", "B2"], ["Number of boats", "4"])], [berths(["Skiff", "B2"], ["Number of boats", "4"])])).toEqual([expect.stringContaining('"4" was the number of the rows above it, and there are 3 now.')]);
  expect(await said([berths(["Barge", "B1"], ["Skiff", "B2"], ["Number of boats", "4"])], [berths(["Skiff", "B2"], ["Number of boats", "3"])])).toEqual([]);
});

it("adds up amounts typed as lines, with a colon or a tab", async () => {
  const colon = (rope: string, total: string): string[] => ["Tar: £450", `Rope: ${rope}`, "Paint: £1,200", `Total: ${total}`];
  expect(await said(colon("£250", "£1,900"), colon("£300", "£1,900"))).toEqual([expect.stringContaining('the text ("Total: £1,900"): "£1,900" was the sum of the rows above it and no longer is: they add up to £1,950.')]);
  expect(await said(colon("£250", "£1,900"), colon("£300", "£1,950"))).toEqual([]);
  const tab = (rope: string, total: string): string[] => ["Tar\t£450.00", `Rope\t${rope}`, "Paint\t£1,200.00", `Total\t${total}`];
  expect(await said(tab("£250.00", "£1,900.00"), tab("£300.00", "£1,900.00"))).toEqual([expect.stringContaining("they add up to £1,950.00.")]);
  expect(await said(tab("£250.00", "£1,900.00"), tab("£300.00", "£1,950.00"))).toEqual([]);
});

it("names the average that a sentence tells of a table", async () => {
  const words = "On average a boat pays £300.";
  expect(await said([dues("£250"), words], [dues("£290"), words])).toEqual([expect.stringContaining(`the text ("${words}"): "£300" was the average of the rows under "Dues", and that is £310 now.`)]);
  expect(await said([dues("£250"), words], [dues("£290"), "On average a boat pays £310."])).toEqual([]);
});

it("tells what a sentence says of its own figures once", async () => {
  const words = (payment: string): string => `The dues are paid in 12 payments of ${payment}, £600 for the year.`;
  expect(await said([words("£50")], [words("£55")])).toHaveLength(1);
});
