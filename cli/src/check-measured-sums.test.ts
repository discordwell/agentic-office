// ao check on totals whose rows give more than a bare figure: lengths of time in hours and minutes, thousands and
// millions, a unit run on to its figure, a noun or a note behind it. The total is named with what its rows make, in its
// own form; one that is right, or right once rounded, is not.
import { afterEach, expect, it } from "vitest";
import { runAo } from "./cli.ts";
import { removeCopies } from "./testing/files.ts";
import { para } from "./testing/toc.ts";
import { wordFile } from "./testing/word.ts";

afterEach(removeCopies);

const NAMES = ["Tar", "Rope", "Paint", "Oars"];
const row = (cells: readonly string[]): string => `<w:tr>${cells.map((c) => `<w:tc><w:tcPr><w:tcW w:w="2400" w:type="dxa"/></w:tcPr>${para(c)}</w:tc>`).join("")}</w:tr>`;
const table = (values: readonly string[], total: string): string =>
  `<w:tbl><w:tblPr><w:tblStyle w:val="TableGrid"/><w:tblW w:w="0" w:type="auto"/></w:tblPr><w:tblGrid><w:gridCol w:w="2400"/><w:gridCol w:w="2400"/></w:tblGrid>${[["Step", "It takes"], ...values.map((v, k) => [NAMES[k] ?? "", v]), ["Total", total]].map(row).join("")}</w:tbl>`;
const lines = (values: readonly string[], total: string): string => [...values.map((v, k) => `${NAMES[k] ?? ""}: ${v}`), `In all: ${total}`].map((l) => para(l)).join("");
/** What the total is said to come to, once the second value is `now` and the total `told`. */
async function makes(values: readonly string[], total: string, now: string, told = total, write = table): Promise<string[]> {
  const file = (vs: readonly string[], t: string): string => wordFile("Quay.docx", `${para("The boats", "Heading1")}${write(vs, t)}${para("They lie at the long quay.")}`);
  const { text } = await runAo(["check", file(values.map((v, k) => (k === 1 ? now : v)), told), "--against", file(values, total)], { PATH: "" });
  return text.split("\n").filter((l) => l.startsWith("- ")).map((l) => /they add up to (.*?)\. Put right/u.exec(l)?.[1] ?? l);
}

it("adds up lengths of time in hours and minutes", async () => {
  expect(await makes(["20 min", "30 min", "40 min", "30 min"], "2 hours", "45 min")).toEqual(["2 hours 15 minutes"]);
  expect(await makes(["1 h 20", "0 h 30", "2 h 10", "1 h 00"], "5 h 00", "0 h 50")).toEqual(["5 h 20"]);
  expect(await makes(["1:20", "0:30", "2:10", "1:00"], "5:00", "0:50")).toEqual(["5:20"]);
  expect(await makes(["1:20", "0:30", "2:10", "1:00"], "5:00", "0:50", "5:20")).toEqual([]);
  expect(await makes(["20 minutes", "15 minutes", "25 minutes"], "1 hour", "30 minutes", "1 hour", lines)).toEqual(["1 hour 15 minutes"]);
  expect(await makes(["20 minutes", "15 minutes", "25 minutes"], "1 hour", "30 minutes", "1 hour 15 minutes", lines)).toEqual([]);
});

it("adds up thousands and millions, and takes a rounded total as right", async () => {
  expect(await makes(["£1.2m", "£0.8m", "£2.4m", "£0.6m"], "£5.0m", "£1.1m")).toEqual(["£5.3m"]);
  expect(await makes(["£120k", "£80k", "£240k", "£60k"], "£0.5m", "£180k")).toEqual(["£0.6m"]);
  expect(await makes(["£120k", "£80k", "£240k", "£60k"], "£0.5m", "£110k")).toEqual([]);
});

it("adds up figures with a unit run on, a noun or a note", async () => {
  expect(await makes(["12.5kg", "8.5kg", "24kg", "6kg"], "51kg", "11.5kg")).toEqual(["54kg"]);
  expect(await makes(["12 pieces", "8 pieces", "24 pieces", "6 pieces"], "50 pieces", "11 pieces")).toEqual(["53 pieces"]);
  expect(await makes(["£120 (paid)", "£80", "£240 (paid)", "£60"], "£500", "£110")).toEqual(["£530"]);
  expect(await makes(["about £120", "about £80", "£240", "£60"], "£500", "about £110")).toEqual(["£530"]);
  expect(await makes(["£120 (paid)", "£80", "£240 (paid)", "£60"], "£500", "£110", "£530")).toEqual([]);
});
