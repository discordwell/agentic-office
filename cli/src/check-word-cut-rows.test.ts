// ao check on a timetable whose rows are each exactly so high, once words were put into a cell that has no room for
// them: Word draws nothing of what runs below, while the file's text has it whole. A save of ao's names it by itself.
import { afterEach, expect, it } from "vitest";
import { runAo } from "./cli.ts";
import { removeCopies } from "./testing/files.ts";
import { boxRun } from "./testing/text-boxes.ts";
import { wordFile } from "./testing/word.ts";

afterEach(removeCopies);

/** A paragraph as a timetable writes it: Arial 7.5 pt, no space before or after. */
const para = (text: string): string => `<w:p><w:pPr><w:spacing w:before="0" w:after="0" w:line="240" w:lineRule="auto"/></w:pPr>${text === "" ? "" : `<w:r><w:rPr><w:rFonts w:ascii="Arial" w:hAnsi="Arial"/><w:sz w:val="15"/></w:rPr><w:t>${text}</w:t></w:r>`}</w:p>`;
const cell = (w: number, lines: readonly string[], merge = ""): string => `<w:tc><w:tcPr><w:tcW w:w="${w}" w:type="dxa"/>${merge}</w:tcPr>${lines.map(para).join("")}</w:tc>`;
/** Three rows of 16.5 pt, the room's cell merged over all of them; `rule`: how their height is meant. */
const room = (lines: readonly string[], rule = "exact"): string => {
  const row = (time: string, own: string): string => `<w:tr><w:trPr><w:trHeight w:val="330" w:hRule="${rule}"/></w:trPr>${cell(900, [time])}${own}</w:tr>`;
  const goesOn = cell(1400, [""], "<w:vMerge/>");
  return wordFile("Rooms.docx", `<w:p><w:r><w:t>Wednesday</w:t></w:r></w:p><w:tbl><w:tblPr><w:tblW w:w="2300" w:type="dxa"/><w:tblLayout w:type="fixed"/></w:tblPr><w:tblGrid><w:gridCol w:w="900"/><w:gridCol w:w="1400"/></w:tblGrid>${row("19:00", cell(1400, lines, '<w:vMerge w:val="restart"/>'))}${row("19:30", goesOn)}${row("20:00", goesOn)}</w:tbl><w:p/>`);
};
const linesOf = async (now: string, old: string): Promise<string[]> => (await runAo(["check", now, "--against", old], { PATH: "" })).text.split("\n").filter((l) => l.startsWith("- "));

const WATCH = ["Hedge watch", "19:00–20:30"];
const LONG = [...WATCH, "first Monday", "of the month", "in the hall", "bring a lamp", "and boots"];

it("names the words that rows of an exact height cut off", async () => {
  expect(await linesOf(room(LONG), room(WATCH))).toEqual([
    '- the table cell "Hedge watch 19:00–20:30 first Monday of the mon…": it needs 60.4 pt for its 7 lines, and its 3 merged rows together are exactly 49.5 pt high: Word cuts off what runs below. Make its words smaller or fewer, or let the rows grow (w:hRule="atLeast" in w:trHeight).',
  ]);
});

it("says nothing where the rows grow, where blank alone runs below, or where they were cut as short before", async () => {
  expect(await linesOf(room(LONG, "atLeast"), room(WATCH, "atLeast"))).toEqual([]);
  expect(await linesOf(room([...WATCH, "", "", "", ""]), room(WATCH))).toEqual([]);
  expect(await linesOf(room(LONG.map((l) => l.replace("lamp", "torch"))), room(LONG))).toEqual([]);
});

it("names the words of a text box of a set size that no longer fit in it, and not those of one that grows with them", async () => {
  // 0.98 in high, less 0.1 in of margins: 63.7 pt.
  const rules = (size: number, fit = ""): string => wordFile("Rules.docx", `<w:p>${boxRun(["Gates are shut at dusk.", "Dogs stay on the lead.", "Fires are lit in the pit alone."].map((t) => para(t).replace(/w:val="15"/u, `w:val="${size}"`)).join("")).replace("<a:spAutoFit/>", fit)}</w:p>`);
  expect(await linesOf(rules(44), rules(24))).toEqual([expect.stringMatching(/^- the text box "Gates are shut at dusk\. Dogs stay on the lead\.…": it needs [\d.]+ pt for its 3 lines, and it is [\d.]+ pt high inside: Word cuts off what runs below\. Make its words smaller or fewer, or make the box higher\.$/u)]);
  expect(await linesOf(rules(44, "<a:spAutoFit/>"), rules(24, "<a:spAutoFit/>"))).toEqual([]);
});

it("does not reckon a merged cell's rows by its column where rows count more columns than the table has", async () => {
  const day = (span: string): string => {
    const row = (time: string, hall: string, own: string): string => `<w:tr><w:trPr><w:trHeight w:val="330" w:hRule="exact"/></w:trPr>${cell(900, [time])}${hall}${own}</w:tr>`;
    const [free, goesOn] = [cell(1400, [""], span), cell(1400, [""], "<w:vMerge/>")];
    return wordFile("Rooms.docx", `<w:tbl><w:tblPr><w:tblW w:w="3700" w:type="dxa"/><w:tblLayout w:type="fixed"/></w:tblPr><w:tblGrid><w:gridCol w:w="900"/><w:gridCol w:w="1400"/><w:gridCol w:w="1400"/></w:tblGrid>${row("19:00", cell(1400, [""]), cell(1400, LONG.slice(0, 3), '<w:vMerge w:val="restart"/>'))}${row("19:30", free, goesOn)}${row("20:00", free, goesOn)}</w:tbl><w:p/>`);
  };
  const lines = await linesOf(day('<w:gridSpan w:val="2"/>'), day(""));
  expect(lines.filter((l) => l.includes("cuts off"))).toEqual([]);
  expect(lines).toEqual([expect.stringContaining("2 of its rows, from \"19:30\" on, count 4 columns where the table has 3")]);
});
