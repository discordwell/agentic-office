// ao check on a title that names the months, years or weeks of the table or the chart by it, and on one that counts a
// sheet's list, once the change put one more in or took one out.
import { afterEach, expect, it } from "vitest";
import { XSheet } from "@agentic-office/bench/generator/xlsx";
import { runAo } from "./cli.ts";
import { bookFile } from "./testing/books.ts";
import { removeCopies } from "./testing/files.ts";
import { para } from "./testing/toc.ts";
import { wordFile } from "./testing/word.ts";

afterEach(removeCopies);

async function said(now: string, old: string): Promise<string[]> {
  const { text } = await runAo(["check", now, "--against", old], { PATH: "" });
  return text.split("\n").filter((l) => /by it, |it counts /u.test(l));
}
const MONTHS = ["Jan", "Feb", "Mar", "Apr", "May", "Jun", "Jul"];
const KEEP = "Make the two agree, or, if these words are meant to stay, name it in your reply.";

const table = (rows: readonly (readonly string[])[]): string =>
  `<w:tbl><w:tblPr><w:tblW w:w="0" w:type="auto"/></w:tblPr><w:tblGrid>${(rows[0] ?? []).map(() => `<w:gridCol w:w="1200"/>`).join("")}</w:tblGrid>${rows.map((r) => `<w:tr>${r.map((c) => `<w:tc><w:tcPr><w:tcW w:w="1200" w:type="dxa"/></w:tcPr>${para(c)}</w:tc>`).join("")}</w:tr>`).join("")}</w:tbl>`;
const across = (months: readonly string[]): string[][] => [["Boat", ...months], ["Skiff", ...months.map((_, k) => String(10 + k))]];
const down = (labels: readonly string[]): string[][] => [["Time", "Loads"], ...labels.map((l, k) => [l, String(10 + k)])];
const report = (title: string, rows: readonly (readonly string[])[]): string => wordFile("Dues.docx", `${para("What the quay took in from its boats this year, as the treasurer wrote it down.")}${para(title)}${table(rows)}${para("Tea is on the slipway.")}`);

it.each<[title: string, was: string[][], now: string[][], shown: string, words: string]>([
  ["Dues, January to June 2026", across(MONTHS.slice(0, 6)), across(MONTHS), "January to June", "the months of the table by it, Jan to Jun, which runs from Jan to Jul now"],
  ["Dues, January–June", across(MONTHS.slice(0, 6)), across(MONTHS.slice(1)), "January–June", "the months of the table by it, Jan to Jun, which runs from Feb to Jul now"],
  ["Loads, 2023 to 2025", down(["2023", "2024", "2025"]), down(["2023", "2024", "2025", "2026"]), "2023 to 2025", "the years of the table by it, 2023 to 2025, which runs from 2023 to 2026 now"],
  ["Loads in weeks 1 to 3", down(["Week 1", "Week 2", "Week 3"]), down(["Week 1", "Week 2", "Week 3", "Week 4"]), "weeks 1 to 3", "the weeks of the table by it, Week 1 to Week 3, which runs from Week 1 to Week 4 now"],
])("names a title whose time its table no longer shows: %s", async (title, was, now, shown, words) => {
  expect(await said(report(title, now), report(title, was))).toEqual([`- the text ("${title}"): "${shown}" named ${words}. ${KEEP}`]);
});

it("says nothing of a title that went along, that never named all of the table, or that stands elsewhere", async () => {
  const [six, seven] = [across(MONTHS.slice(0, 6)), across(MONTHS)];
  expect(await said(report("Dues, January to July 2026", seven), report("Dues, January to June 2026", six))).toEqual([]);
  expect(await said(report("Dues, January to March 2026", seven), report("Dues, January to March 2026", six))).toEqual([]);
  const long = "Week by week, January to June, the treasurer wrote down what each of the boats at the quay had paid, in the green book of the club.";
  expect(await said(report(long, seven), report(long, six))).toEqual([]);
});

/** A sheet of boats and their dues with a title over it. */
function boats(title: string, count: number, months: readonly string[] = ["Dues"]): string {
  const s = new XSheet("Dues");
  s.line(1, 1, [{ v: title }]);
  s.line(3, 1, ["Boat", ...months].map((v) => ({ v })));
  for (let k = 0; k < count; k++) s.line(4 + k, 1, [{ v: `Skiff ${String.fromCharCode(65 + k)}` }, ...months.map((_, m) => ({ v: 10 + k + m }))]);
  s.line(4 + count, 1, [{ v: "Total" }, ...months.map(() => ({ v: 400 }))]);
  s.line(6 + count, 1, [{ v: "Paid at the quay." }]);
  return bookFile("Dues.xlsx", [s]);
}

it("names a sheet's title that names other months than its columns, or counts other rows than its list has", async () => {
  expect(await said(boats("Dues, January to June", 4, MONTHS), boats("Dues, January to June", 4, MONTHS.slice(0, 6)))).toEqual([`- Dues!A1 ("Dues, January to June"): "January to June" named the months of the table by it, Jan to Jun, which runs from Jan to Jul now. ${KEEP}`]);
  expect(await said(boats("Dues of our 12 boats", 13), boats("Dues of our 12 boats", 12))).toEqual(['- Dues!A1 ("Dues of our 12 boats"): it counts 12, and there are 13 since this work. Make it agree, unless it counts something else.']);
  expect(await said(boats("Dues for 12 months", 13), boats("Dues for 12 months", 12))).toEqual([]);
});
