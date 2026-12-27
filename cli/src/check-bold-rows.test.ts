// ao check on a new table row made from a copy of the total's row or the heading's: it shows bold among plain ones.
import { afterEach, expect, it } from "vitest";
import { box, type GRun } from "@agentic-office/bench/generator/pptx";
import { runAo } from "./cli.ts";
import { partsRewritten } from "./testing/decks.ts";
import { removeCopies, written } from "./testing/files.ts";
import { smallDeck, titleOf } from "./testing/small-deck.ts";
import { para } from "./testing/toc.ts";
import { wordFile } from "./testing/word.ts";

afterEach(removeCopies);

type Row = readonly [cells: readonly [string, string, string], look?: "bold"];
const HEAD: Row = [["Boat", "Job", "Cost"], "bold"];
const BOATS: readonly Row[] = [[["Skiff", "Varnish", "£40"]], [["Gig", "Caulk", "£65"]], [["Punt", "Rig", "£30"]]];
const SUM: Row = [["Total", "", "£135"], "bold"];
const CANOE = ["Canoe", "Rig", "£25"] as const;
const MORE: Row = [["Total", "", "£160"], "bold"];

const cell = (words: string, bold: boolean): string => `<w:tc><w:tcPr><w:tcW w:w="3000" w:type="dxa"/></w:tcPr><w:p>${words === "" ? "" : `<w:r>${bold ? "<w:rPr><w:b/></w:rPr>" : ""}<w:t>${words}</w:t></w:r>`}</w:p></w:tc>`;
const paper = (...rows: readonly Row[]): string =>
  wordFile("Refit.docx", `${para("What the refit costs.")}<w:tbl><w:tblPr><w:tblW w:w="9000" w:type="dxa"/></w:tblPr><w:tblGrid>${'<w:gridCol w:w="3000"/>'.repeat(3)}</w:tblGrid>${rows
    .map(([cells, look]) => `<w:tr>${cells.map((c) => cell(c, look === "bold")).join("")}</w:tr>`)
    .join("")}</w:tbl>${para("The slip fee is apart.")}`);
const slide = (...rows: readonly Row[]): string =>
  written("Refit.pptx", partsRewritten(
    smallDeck("Refit", [{ layout: "Title Only", pieces: [titleOf("What the refit costs"), { kind: "table", name: "Boats", box: box(1, 2, 7, 0.4 * rows.length), rows: rows.map(([cells]) => cells) }] }]),
    (d) => d.slides.map((s) => s.part),
    (xml) => {
      let row = 0;
      return xml.replace(/<a:tr [\s\S]*?<\/a:tr>/gu, (tr) => tr.replaceAll('<a:rPr lang="en-US" dirty="0"/>', `<a:rPr lang="en-US" b="${rows[row++]?.[1] === "bold" ? 1 : 0}" dirty="0"/>`));
    },
  ));
async function said(now: string, was: string): Promise<string[]> {
  const { text } = await runAo(["check", now, "--against", was], { PATH: "" });
  return text.split("\n").filter((l) => l.startsWith("- "));
}
const line = (at: string, as = "Total | £160"): string =>
  `- ${at}: a new table row shows bold among plain ones, as "${as}" does: "Canoe | Rig | £25". Make it from a copy of a plain row, or take the bold off its words.`;

it("names a new row of a Word table and of a slide's that is bold as the total is", async () => {
  expect(await said(paper(HEAD, ...BOATS, [CANOE, "bold"], MORE), paper(HEAD, ...BOATS, SUM))).toEqual([line("the text")]);
  expect(await said(slide(HEAD, ...BOATS, [CANOE, "bold"], MORE), slide(HEAD, ...BOATS, SUM))).toEqual([line('slide 1 "What the refit costs"')]);
  expect(await said(paper(HEAD, [CANOE, "bold"], ...BOATS), paper(HEAD, ...BOATS))).toEqual([line("the text", "Boat | Job | Cost")]);
});

it("says nothing of a plain one, of another total, or where rows of that kind were bold before", async () => {
  expect(await said(paper(HEAD, ...BOATS, [CANOE], MORE), paper(HEAD, ...BOATS, SUM))).toEqual([]);
  expect(await said(slide(HEAD, ...BOATS, [CANOE], MORE), slide(HEAD, ...BOATS, SUM))).toEqual([]);
  const paid: Row = [["Paid in May", "", "£20"]];
  expect(await said(paper(HEAD, ...BOATS, SUM, [["Still due", "", "£115"], "bold"], paid), paper(HEAD, ...BOATS, SUM, paid))).toEqual([]);
  // A name written otherwise throughout, in a table whose sums are bold and say no "total".
  const club = (name: string): Row[] => [HEAD, ...BOATS, [[`${name} out`, "", "£135"], "bold"], [["Oars", "Rig", "£12"]]];
  expect(await said(paper(...club("Tern")), paper(...club("Heron")))).toEqual([]);
  const barge: Row = [["Barge", "Varnish", "£95"], "bold"];
  expect(await said(paper(HEAD, ...BOATS, barge, [CANOE, "bold"], [["Total", "", "£255"], "bold"]), paper(HEAD, ...BOATS, barge, [["Total", "", "£230"], "bold"]))).toEqual([]);
});

it("says nothing of a row in bold without the fill of the heading it is like, and names one that has it", async () => {
  const filled = (words: string, bold: boolean, fill: string): string => cell(words, bold).replace("</w:tcPr>", `${fill === "" ? "" : `<w:shd w:val="clear" w:color="auto" w:fill="${fill}"/>`}</w:tcPr>`);
  const list = (...rows: readonly (readonly [Row, string])[]): string =>
    wordFile("Refit.docx", `${para("What the refit costs.")}<w:tbl><w:tblPr><w:tblW w:w="9000" w:type="dxa"/></w:tblPr><w:tblGrid>${'<w:gridCol w:w="3000"/>'.repeat(3)}</w:tblGrid>${rows
      .map(([[cells, look], fill]) => `<w:tr>${cells.map((c) => filled(c, look === "bold", fill)).join("")}</w:tr>`)
      .join("")}</w:tbl>${para("The slip fee is apart.")}`);
  const [head, boats] = [[HEAD, "DDE6F0"] as const, BOATS.map((b) => [b, ""] as const)];
  const canoe = (fill: string): string => list(head, ...boats.slice(0, 2), [[CANOE, "bold"], fill], ...boats.slice(2));
  expect(await said(canoe(""), list(head, ...boats))).toEqual([]);
  expect(await said(canoe("DDE6F0"), list(head, ...boats))).toEqual([line("the text", "Boat | Job | Cost")]);
});
