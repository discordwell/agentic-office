// ao check on a new table of a Word file or a slide whose typed total does not come to its rows.
import { afterEach, expect, it } from "vitest";
import { box, type GPiece } from "@agentic-office/bench/generator/pptx";
import { runAo } from "./cli.ts";
import { removeCopies, written } from "./testing/files.ts";
import { smallDeck, titleOf } from "./testing/small-deck.ts";
import { para } from "./testing/toc.ts";
import { wordFile } from "./testing/word.ts";

afterEach(removeCopies);

type Rows = readonly (readonly string[])[];
const tableOf = (rows: Rows): string =>
  `<w:tbl><w:tblPr><w:tblW w:w="0" w:type="auto"/></w:tblPr><w:tblGrid>${(rows[0] ?? []).map(() => '<w:gridCol w:w="2400"/>').join("")}</w:tblGrid>${rows.map((r) => `<w:tr>${r.map((c) => `<w:tc><w:tcPr><w:tcW w:w="2400" w:type="dxa"/></w:tcPr>${para(c)}</w:tc>`).join("")}</w:tr>`).join("")}</w:tbl>`;
const ASKED = para("What the mooring rings will come to.");
const letter = (...rows: Rows): string => wordFile("Rings.docx", `${ASKED}${tableOf(rows)}${ASKED}`);
async function sums(now: string, ...old: string[]): Promise<string[]> {
  const { text } = await runAo(["check", now, ...old.flatMap((o) => ["--against", o])], { PATH: "" });
  return text.split("\n").filter((l) => l.startsWith("- ") && l.includes("sum of"));
}

const HEAD = ["Quay", "Rings", "Cost"];
const ROWS: Rows = [["North", "4", "£120.00"], ["South", "6", "£180.50"], ["Mill", "3", "£90.00"]];
const said = (row: string, says: string, comes: string, more = ""): string =>
  `- a table's row ("${row}"): "${says}" is not the sum of the rows above it, which come to ${comes}${more}. Put right the one that is wrong, or say in your reply what else the total counts or leaves out.`;

it("names a total that its rows do not come to, and the row that is not in it", async () => {
  const [off, short] = [letter(HEAD, ...ROWS, ["Total", "13", "£400.50"]), letter(HEAD, ...ROWS, ["Total", "10", "£390.50"])];
  expect(await sums(off)).toEqual([said("Total | 13 | £400.50", "£400.50", "£390.50")]);
  expect(await sums(off, wordFile("Rings.docx", ASKED))).toEqual([said("Total | 13 | £400.50", "£400.50", "£390.50")]);
  expect(await sums(short)).toEqual([said("Total | 10 | £390.50", "10", "13", ', and to 10 without "Mill"')]);
});

it("says nothing of a total that adds up, rounds, takes a row off or counts what no money or other column bears out", async () => {
  expect(await sums(letter(HEAD, ...ROWS, ["Total", "13", "£390.50"]))).toEqual([]);
  expect(await sums(letter(HEAD, ["North", "4", "£33"], ["South", "6", "£33"], ["Mill", "3", "£33"], ["Total", "13", "£100"]))).toEqual([]);
  expect(await sums(letter(HEAD, ...ROWS, ["Discount", "0", "£20.00"], ["Total", "13", "£370.50"]))).toEqual([]);
  expect(await sums(letter(["Quay", "Cost"], ["North", "£900k"], ["South", "£1.2m"], ["Mill", "£300k"], ["Total", "£2.4m"]))).toEqual([]);
  expect(await sums(letter(["Quay", "Boats"], ["North", "14"], ["South", "9"], ["Mill", "8"], ["Total", "24"]))).toEqual([]);
});

it("says nothing of the last balance of a column, or of the total of all under a part of what a larger table lists", async () => {
  const till = (head: string): string => letter(["Quarter", "Came in", head], ["First", "£120.00", "£300.00"], ["Second", "£180.50", "£410.50"], ["Third", "£90.00", "£380.00"], ["Total", "£390.50", "£380.00"]);
  expect(await sums(till("Balance at its end"))).toEqual([]);
  expect(await sums(till("Went out"))).toEqual([said("Total | £390.50 | £380.00", "£380.00", "£1,090.50")]);
  const all = [...ROWS, ["East", "2", "£20.00"], ["West", "1", "£10.00"]];
  const both = (label: string, total: string): string => wordFile("Rings.docx", [tableOf([HEAD, ...all, ["Total", "16", "£420.50"]]), ASKED, tableOf([["Largest", "Cost"], ...ROWS.map((r) => [r[0] ?? "", r[2] ?? ""]), [label, total]])].join(""));
  expect(await sums(both("Total of all quays", "£420.50"))).toEqual([]);
  expect(await sums(both("Total of all quays", "£425.50"))).toEqual([said("Total of all quays | £425.50", "£425.50", "£390.50")]);
  expect(await sums(both("Total", "£420.50"))).toEqual([said("Total | £420.50", "£420.50", "£390.50")]);
});

it("names one on a slide, and leaves one that stood in the deck so", async () => {
  const table = (...rows: Rows): GPiece => ({ kind: "table", name: "Rings", box: box(1, 2, 8, 2), rows });
  const deck = (...pieces: readonly GPiece[]): string => written("Rings.pptx", smallDeck("Rings", [{ layout: "Title Only", pieces: [titleOf("What the rings come to"), ...pieces] }]));
  const off = (): string => deck(table(HEAD, ...ROWS, ["Total", "13", "£400.50"]));
  expect(await sums(off(), deck())).toEqual([said("Total | 13 | £400.50", "£400.50", "£390.50").replace("a table's row", "slide 1")]);
  expect(await sums(off(), off())).toEqual([]);
});

it("names a total once where the table has other headings than the one it was", async () => {
  const moved = ["Quay", "Rings", "Cost in June"];
  const [now, old] = [letter(moved, ...ROWS, ["Total", "13", "£400.50"]), letter(HEAD, ...ROWS, ["Total", "13", "£390.50"])];
  expect(await sums(now, old)).toEqual([said("Total | 13 | £400.50", "£400.50", "£390.50")]);
});
