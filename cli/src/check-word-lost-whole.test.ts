// ao check on paragraphs and table cells of a Word file whose whole look went when a script wrote their words anew, as
// python-docx's `paragraph.text = …` and `cell.text = …` leave them.
import { afterEach, expect, it } from "vitest";
import { runAo } from "./cli.ts";
import { removeCopies } from "./testing/files.ts";
import { editStyles, wordFile } from "./testing/word.ts";
import { cell, par, run } from "./testing/word-links.ts";

afterEach(removeCopies);

const [BOLD, ITALIC, RED, SMALL, TEN] = ["<w:b/>", "<w:i/>", '<w:color w:val="C00000"/>', '<w:sz w:val="16"/>', '<w:sz w:val="20"/>'].map((l) => `<w:rPr>${l}</w:rPr>`) as [string, string, string, string, string];

interface Told {
  readonly note?: string;
  readonly warning?: string;
  readonly small?: string;
  readonly total?: string;
}
const NOTE = "The gates are locked at six from October to March.";
const WARNING = "Keep dogs on a lead near the orchard hens at all times.";
const PRINT = "Written by the orchard's keepers in April for all who come.";
/** An orchard's rules with a note, a warning, a line of small print and a table of what is owed. */
const rules = (looks: Told, note = NOTE, warning = WARNING, total = "£400", rest = "Beds are dug in autumn."): string => {
  const rows = [
    ["Beds", "£150", ""],
    ["Gates", "£250", ""],
    ["Total", total, BOLD],
  ] as const;
  const table = `<w:tbl><w:tblPr><w:tblW w:w="8000" w:type="dxa"/></w:tblPr><w:tblGrid><w:gridCol w:w="4000"/><w:gridCol w:w="4000"/></w:tblGrid>${rows
    .map(([what, sum, look]) => `<w:tr>${cell(par(run(what, look)))}${cell(par(run(sum, what === "Total" ? (looks.total ?? look) : look)))}</w:tr>`)
    .join("")}</w:tbl>`;
  return wordFile(
    "Orchard rules.docx",
    par(run(rest)) + par(run(note, looks.note ?? ITALIC)) + par(run(warning, looks.warning ?? RED)) + table + par(run(PRINT, looks.small ?? SMALL)),
  );
};

async function findings(now: string, old: string): Promise<string[]> {
  const { text } = await runAo(["check", now, "--against", old], { PATH: "" });
  return text.split("\n").filter((l) => l.includes("as plain text now"));
}

it("names paragraphs whose whole look went as their words were written anew", async () => {
  const now = rules({ note: "", warning: "" }, NOTE.replace("six", "five"), WARNING.replace("hens", "geese"));
  expect(await findings(now, rules({}))).toEqual([
    '- the text: 2 paragraphs lost the look they had and show as plain text now: "The gates are locked at five from Octob…" (in italics), "Keep dogs on a lead near the orchard ge…" (in colour). Write the words into the run that held the old ones (python-docx: p.runs[0].text, not p.text), or give them that look again.',
  ]);
});

it("names a figure that lost the bold of its row", async () => {
  expect(await findings(rules({ total: "" }, NOTE, WARNING, "£465"), rules({}))).toEqual([
    '- the text: a table cell lost the look it had and shows as plain text now: "£465" (bold). Write the words into the run that held the old ones (python-docx: p.runs[0].text, not cell.text), or give it that look again.',
  ]);
});

it("names a total's row that lost its bold as a whole, and one cell of a heading row, and leaves the whole heading row to its own line", async () => {
  const table = (heads: readonly [string, string][], total: readonly [string, string][]): string => {
    const row = (of: readonly (readonly [string, string])[]): string => `<w:tr>${of.map(([words, look]) => cell(par(run(words, look)))).join("")}</w:tr>`;
    const [beds, gates] = [["Beds", ""], ["Gates", ""]] as const;
    return wordFile("Dues.docx", `${par(run("The dues of the orchard."))}<w:tbl><w:tblPr><w:tblW w:w="8000" w:type="dxa"/></w:tblPr><w:tblGrid><w:gridCol w:w="4000"/><w:gridCol w:w="4000"/></w:tblGrid>${row(heads)}${row([beds, ["£150", ""]])}${row([gates, ["£250", ""]])}${row(total)}</w:tbl>${par(run("They are due in May."))}`);
  };
  const [heads, total] = [[["What", BOLD], ["Due in 2025", BOLD]], [["Total due", BOLD], ["£400", BOLD]]] as [[string, string][], [string, string][]];
  const old = table(heads, total);
  expect(await findings(table(heads, [["Total due", ""], ["£465", ""]]), old)).toEqual([expect.stringContaining('"Total due" (bold)')]);
  expect(await findings(table([["What", BOLD], ["Due in 2026", ""]], total), old)).toEqual([expect.stringContaining('a table cell lost the look it had and shows as plain text now: "Due in 2026" (bold)')]);
  expect(await findings(table([["What", ""], ["Due in 2026", ""]], total), old)).toEqual([]);
});

it("names lines whose words stand but whose looks went together", async () => {
  expect(await findings(rules({ note: "", warning: "", small: "" }, NOTE, WARNING, "£400", "Beds are dug in spring."), rules({}))).toEqual([
    expect.stringContaining('3 paragraphs lost the look they had and show as plain text now: "The gates are locked at six from Octobe…" (in italics)'),
  ]);
});

it("says nothing of one look taken off, a line that says something else, a filled place or a new size", async () => {
  expect(await findings(rules({ note: "" }), rules({}))).toEqual([]);
  expect(await findings(rules({ note: "" }, "Apples are for whoever picks them, pears are not."), rules({}))).toEqual([]);
  expect(await findings(rules({ note: "" }, "The gates are locked at seven from May to March."), rules({}, "The gates are locked at [hour] from [month] to March."))).toEqual([]);
  expect(await findings(rules({ small: TEN }), rules({}))).toEqual([]);
  const large = rules({ small: "" }, NOTE.replace("six", "five"));
  editStyles(large, (xml) => xml.replace(/<w:rPrDefault>.*?<\/w:rPrDefault>/su, '<w:rPrDefault><w:rPr><w:sz w:val="36"/></w:rPr></w:rPrDefault>'));
  expect(await findings(large, rules({}))).toEqual([]);
});

it("says nothing of an answer that has not the look of the prompt it was written over", async () => {
  const form = (prompt: string, rows: readonly (readonly [string, string, string])[]): string =>
    wordFile("Slip form.docx", `${par(run("What the slip will cost."))}<w:tbl><w:tblPr><w:tblW w:w="8000" w:type="dxa"/></w:tblPr><w:tblGrid><w:gridCol w:w="4000"/><w:gridCol w:w="4000"/></w:tblGrid>${rows.map(([what, sum, look]) => `<w:tr>${cell(par(run(what || prompt, RED)))}${cell(par(run(sum || prompt, look)))}</w:tr>`).join("")}</w:tbl>${par(run(PRINT))}`);
  const [then, filled] = [[["", "", RED]], [["Oars", "780", ""]]] as [[string, string, string][], [string, string, string][]];
  expect(await findings(form("", filled), form("Write the answer here.", then))).toEqual([]);
  expect(await findings(form("", filled), form("Oars for the skiff", then))).toEqual([expect.stringContaining('"780" (in colour)')]);
});
