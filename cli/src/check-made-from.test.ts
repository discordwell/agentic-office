// ao check on a document that a request's work made from others of the folder, with no command naming them: it is held
// against the one it was made from, or against each it was joined from. What any one of these lost in it is said under
// that one's name, and a fault that stood in one of them is not said.
import { spawnSync } from "node:child_process";
import { copyFileSync, mkdirSync, mkdtempSync, realpathSync, rmSync, writeFileSync } from "node:fs";
import { tmpdir } from "node:os";
import { join } from "node:path";
import { afterEach, beforeEach, expect, it } from "vitest";
import { XSheet } from "@agentic-office/bench/generator/xlsx";
import { madeFrom, Reader } from "./check/made-from.ts";
import { runAo } from "./cli.ts";
import { bookFile } from "./testing/books.ts";
import { removeCopies } from "./testing/files.ts";
import { pdfBytes, stream } from "./testing/pdf-bytes.ts";
import { boxOf, smallDeck, titleOf } from "./testing/small-deck.ts";
import { para } from "./testing/toc.ts";
import { withComments, wordFile } from "./testing/word.ts";

let root = "";
const MAYBE_OTHERS = "Some of this may be somebody else's change: leave that as it is.";
const envOf = (): NodeJS.ProcessEnv => ({ PATH: "", HOME: join(root, "home"), TMPDIR: join(root, "t"), AO_DATA: join(root, "data"), CLAUDE_CODE_SESSION_ID: "orchard" });
const at = (name: string): string => join(root, "work", name);
/** A request comes, and the documents that stand in the folder are copied. */
const request = (): void => {
  const input = JSON.stringify({ session_id: "orchard", cwd: join(root, "work"), hook_event_name: "UserPromptSubmit", prompt: "Join them." });
  spawnSync("sh", [join(import.meta.dirname, "../../plugin-check/hooks/start.sh")], { input, env: { ...envOf(), PATH: process.env["PATH"] ?? "" }, cwd: join(root, "work") });
};
const checked = async (name: string): Promise<string[]> => (await runAo(["check", at(name)], envOf())).text.split("\n");

beforeEach(() => {
  root = realpathSync(mkdtempSync(join(tmpdir(), "ao-made-from-")));
  for (const d of ["home", "t", "work"]) mkdirSync(join(root, d));
});
afterEach(() => {
  rmSync(root, { recursive: true, force: true });
  removeCopies();
});

it("holds a new workbook and a new deck against the one each was made from", async () => {
  const plots = (last: string): XSheet => {
    const s = new XSheet("Plots");
    ["Mill", "Porch", "Ditch", "Bridge", "Quay", last].forEach((plot, i) => s.line(i + 1, 1, [{ v: plot }, { v: 90 + 7 * i }]));
    return s;
  };
  const deck = (title: string, ...notes: string[]): Uint8Array =>
    smallDeck("Plots", [{ layout: "Title Only", ...(notes.length === 0 ? {} : { notes }), pieces: [titleOf(title), boxOf("Rules", 2, "The gate is locked at dusk, and the key hangs in the porch of the mill.")] }]);
  copyFileSync(bookFile("Plots.xlsx", [plots("Slip")]), at("Plots.xlsx"));
  writeFileSync(at("Plots.pptx"), deck("Plots to let", "Say who holds the key."));
  request();
  copyFileSync(bookFile("Plots.xlsx", [plots("Weir")]), at("Plots for June.xlsx"));
  writeFileSync(at("Plots for June.pptx"), deck("Plots to let in June"));
  expect(await checked("Plots for June.xlsx")).toEqual(["Plots for June.xlsx against Plots.xlsx: nothing to mend found."]);
  expect((await checked("Plots for June.pptx")).slice(0, 2)).toEqual(["Plots for June.pptx against Plots.pptx, the worst first:", expect.stringContaining('the speaker notes "Say who holds the key." are gone')]);
});

/** A PDF of a page a text, an empty one for "", with a bookmark to each page that `titles` names. */
function pdf(texts: readonly string[], titles: readonly string[]): Uint8Array {
  const page = (i: number): number => 5 + 2 * i;
  const mark = (i: number): number => 5 + 2 * texts.length + i;
  return pdfBytes([
    `<< /Type /Catalog /Pages 2 0 R${titles.length > 0 ? " /Outlines 4 0 R" : ""} >>`,
    `<< /Type /Pages /Count ${texts.length} /Kids [${texts.map((_, i) => `${page(i)} 0 R`).join(" ")}] /MediaBox [0 0 612 792] /Resources << /Font << /F1 3 0 R >> >> >>`,
    "<< /Type /Font /Sub#74ype /Type1 /BaseFont /Helvetica >>",
    titles.length === 0 ? "null" : `<< /Type /Outlines /First ${mark(0)} 0 R /Last ${mark(titles.length - 1)} 0 R /Count ${titles.length} >>`,
    ...texts.flatMap((t, i) => [`<< /Type /Page /Parent 2 0 R /Contents ${page(i) + 1} 0 R >>`, stream("", t === "" ? "" : `BT /F1 11 Tf 72 700 Td (${t}) Tj ET`)]),
    ...titles.map((t, i) => `<< /Title (${t}) /Parent 4 0 R /De#73t [${page(i)} 0 R /Fit]${i > 0 ? ` /Pr#65v ${mark(i - 1)} 0 R` : ""}${i < titles.length - 1 ? ` /Next ${mark(i + 1)} 0 R` : ""} >>`),
  ]);
}

const REPORT = ["The ditches of the north plot were cleared in March and drain well since the rains.", "Two gates want new posts before the autumn, and the porch of the mill wants a lamp."];
const LETTER = ["Dear grower, the rent for the season falls due on the first of June and may be paid in two parts.", ""];

it("names the bookmarks a PDF lost in a pack of several, under its name, but those of a page left out, and no fault that stood in another", async () => {
  writeFileSync(at("Letter.pdf"), pdf(LETTER, []));
  writeFileSync(at("Report.pdf"), pdf(REPORT, ["Ditches", "Gates"]));
  request();
  writeFileSync(at("Pack.pdf"), pdf([...LETTER, ...REPORT], []));
  expect(await checked("Pack.pdf")).toEqual([
    "Pack.pdf against Report.pdf and Letter.pdf, the worst first:",
    '- Report.pdf: 2 bookmarks ("Ditches", "Gates") are gone.',
    MAYBE_OTHERS,
  ]);
  writeFileSync(at("Pack.pdf"), pdf([...LETTER, ...REPORT], ["Ditches", "Gates"]));
  expect(await checked("Pack.pdf")).toEqual(["Pack.pdf against Report.pdf and Letter.pdf: nothing to mend found."]);
  writeFileSync(at("First pages.pdf"), pdf(REPORT.slice(0, 1), ["Ditches"]));
  expect((await checked("First pages.pdf")).at(-1)).toMatch(/nothing to mend found\.$/u);
});

it("holds a new pack against the last one, not against the papers in it", async () => {
  writeFileSync(at("Letter.pdf"), pdf(LETTER, []));
  writeFileSync(at("Report.pdf"), pdf(REPORT, ["Ditches", "Gates"]));
  writeFileSync(at("Pack.pdf"), pdf([...LETTER, ...REPORT], []));
  request();
  writeFileSync(at("Pack for June.pdf"), pdf([...LETTER, ...REPORT, "The next letter follows in June."], []));
  expect(await checked("Pack for June.pdf")).toEqual(["Pack for June.pdf against Pack.pdf: nothing to mend found."]);
});

it("holds a document that another was put into against both", async () => {
  writeFileSync(at("Letter.pdf"), pdf(LETTER, []));
  writeFileSync(at("Report.pdf"), pdf(REPORT, ["Ditches", "Gates"]));
  request();
  writeFileSync(at("Letter.pdf"), pdf([...LETTER, ...REPORT], []));
  expect(await checked("Letter.pdf")).toEqual([
    "Letter.pdf against the file as it was when this request came and Report.pdf, the worst first:",
    '- Report.pdf: 2 bookmarks ("Ditches", "Gates") are gone.',
    MAYBE_OTHERS,
  ]);
});

const RULES = ["The orchard is let by the season to one grower, who keeps the ditches clear and the hedges cut.", "The gate is locked at dusk, and the key hangs in the porch of the mill."].map((t) => para(t)).join("");
const BOATS = ["A boat lies in the rack that bears its number, bottom up, with its oars beneath it.", "Whoever takes one out writes the hour on the slate by the door and wipes it on coming home."].map((t) => para(t)).join("");
const remarked = (body: string, head: string): string => {
  const made = wordFile("Boats.docx", `${body}<w:p><w:r><w:t>Racks are numbered from the river.</w:t></w:r><w:r><w:commentReference w:id="3"/></w:r></w:p>`, para(head));
  withComments(made, `<w:comment w:id="3" w:author="Proofreader" w:date="2026-03-02T09:00:00Z" w:initials="R">${para("Or from the road?")}</w:comment>`);
  return made;
};

it("names a comment one of two Word files lost where they were joined, and neither its header, which the other's took the place of, nor an earlier draft of one", async () => {
  copyFileSync(wordFile("Orchard.docx", RULES, para("Orchard rules")), at("Orchard.docx"));
  copyFileSync(wordFile("Orchard.docx", RULES.replace("at dusk", "at nine"), para("Draft")), at("Orchard, draft.docx"));
  copyFileSync(remarked(BOATS, "Boat rules"), at("Boats.docx"));
  request();
  copyFileSync(wordFile("Rules.docx", `${RULES}${BOATS}${para("Racks are numbered from the river.")}`, para("Orchard rules")), at("Rules.docx"));
  const lines = await checked("Rules.docx");
  expect(lines[0]).toMatch(/^Rules\.docx against (?:Orchard\.docx and Boats\.docx|Boats\.docx and Orchard\.docx), the worst first:$/u);
  expect(lines.slice(1)).toEqual(['- Boats.docx: the comment "Or from the road?" in "Racks are numbered from the river." is gone.', MAYBE_OTHERS]);
});

it("says nothing of a workbook whose sheets were gathered from two, each under a new name", async () => {
  const sheet = (name: string, rows: readonly (readonly [string, number])[]): XSheet => {
    const s = new XSheet(name);
    s.line(1, 1, [{ v: "Plot" }, { v: "Rent" }]);
    rows.forEach(([plot, rent], i) => s.line(i + 2, 1, [{ v: plot }, { v: rent }]));
    return s;
  };
  const north = [["Mill", 240], ["Porch", 310], ["Ditch", 95], ["Bridge", 180]] as const;
  const south = [["Quay", 410], ["Slip", 330], ["Ferry", 275], ["Weir", 160]] as const;
  copyFileSync(bookFile("North.xlsx", [sheet("Sheet1", north)]), at("North.xlsx"));
  copyFileSync(bookFile("South.xlsx", [sheet("Sheet1", south)]), at("South.xlsx"));
  request();
  copyFileSync(bookFile("Rents.xlsx", [sheet("North", north), sheet("South", south)]), at("Rents.xlsx"));
  const lines = await checked("Rents.xlsx");
  expect(lines).toEqual([expect.stringMatching(/^Rents\.xlsx against (?:North\.xlsx and South\.xlsx|South\.xlsx and North\.xlsx): nothing to mend found\.$/u)]);
});

it("reads no more of the folder's documents once the time a turn's end has for it is over", async () => {
  const [rules, made] = [at("Orchard.docx"), at("Orchard to send.docx")];
  copyFileSync(wordFile("Orchard.docx", RULES, para("Orchard rules")), rules);
  copyFileSync(wordFile("Orchard.docx", RULES + BOATS, para("Orchard rules")), made);
  expect(await madeFrom(made, [rules], new Reader(envOf()))).toEqual([rules]);
  expect(await madeFrom(made, [rules], new Reader(envOf(), 0))).toEqual([]);
});
