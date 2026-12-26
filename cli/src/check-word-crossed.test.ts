// ao check on a Word file joined from two by a script that put one's paragraphs behind the other's: the numbers they name
// their links and notes by stand for the other file's there, so the paragraph shows those, and its own are lost.
import { spawnSync } from "node:child_process";
import { copyFileSync, mkdirSync, mkdtempSync, realpathSync, rmSync } from "node:fs";
import { tmpdir } from "node:os";
import { join } from "node:path";
import { afterEach, beforeEach, expect, it } from "vitest";
import { isSure } from "./check/turn-end.ts";
import { runAo } from "./cli.ts";
import { removeCopies } from "./testing/files.ts";
import { para } from "./testing/toc.ts";
import { editStyles, wordFile, wordFileWithNotes } from "./testing/word.ts";

let root = "";
const envOf = (): NodeJS.ProcessEnv => ({ PATH: "", HOME: join(root, "home"), TMPDIR: join(root, "t"), AO_DATA: join(root, "data"), CLAUDE_CODE_SESSION_ID: "orchard" });
const at = (name: string): string => join(root, "work", name);
const request = (): void => {
  const input = JSON.stringify({ session_id: "orchard", cwd: join(root, "work"), hook_event_name: "UserPromptSubmit", prompt: "Join them." });
  spawnSync("sh", [join(import.meta.dirname, "../../plugin/hooks/start.sh")], { input, env: { ...envOf(), PATH: process.env["PATH"] ?? "" }, cwd: join(root, "work") });
};
const crossed = async (name: string): Promise<string[]> => (await runAo(["check", at(name)], envOf())).text.split("\n").filter((l) => l.includes("not in this file"));

beforeEach(() => {
  root = realpathSync(mkdtempSync(join(tmpdir(), "ao-crossed-")));
  for (const d of ["home", "t", "work"]) mkdirSync(join(root, d));
});
afterEach(() => {
  rmSync(root, { recursive: true, force: true });
  removeCopies();
});

const RULES = ["The orchard is let by the season to one grower, who keeps the ditches clear and the hedges cut.", "The gate is locked at dusk, and the key hangs in the porch of the mill."].map((t) => para(t)).join("");
const BOATS = ["A boat lies in the rack that bears its number, bottom up, with its oars beneath it.", "Whoever takes one out writes the hour on the slate by the door and wipes it on coming home."].map((t) => para(t)).join("");
const link = (id: string, words: string): string => `<w:p><w:r><w:t xml:space="preserve">Write to </w:t></w:r><w:hyperlink r:id="${id}"><w:r><w:t>${words}</w:t></w:r></w:hyperlink></w:p>`;
/** A file of this body whose links by these numbers lead to these addresses. */
function linked(body: string, to: Readonly<Record<string, string>>): string {
  const file = wordFile("Linked.docx", body);
  const rels = Object.entries(to).map(([id, address]) => `<Relationship Id="${id}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/hyperlink" Target="${address}" TargetMode="External"/>`);
  editStyles(file, (xml) => xml.replace("</Relationships>", `${rels.join("")}</Relationships>`), "/word/_rels/document.xml.rels");
  return file;
}
const [GROWER, BOATMAN] = ["mailto:grower@example.org", "mailto:boatman@example.org"];
const noted = (words: string, id: number): string => `<w:p><w:r><w:t>${words}</w:t></w:r><w:r><w:footnoteReference w:id="${id}"/></w:r></w:p>`;
const MEND = "Join the files with `ao new <file> --from <files>`, which takes each one's own along, or give what each paragraph names a number of its own in the joined file.";

it("names a link of one that leads where the other's does, and nothing where each has its own", async () => {
  copyFileSync(linked(`${RULES}${link("rId77", "the grower")}`, { rId77: GROWER }), at("Orchard.docx"));
  copyFileSync(linked(`${BOATS}${link("rId77", "the boatman")}`, { rId77: BOATMAN }), at("Boats.docx"));
  request();
  copyFileSync(linked(`${RULES}${link("rId77", "the grower")}${BOATS}${link("rId77", "the boatman")}`, { rId77: GROWER }), at("Both.docx"));
  expect(await crossed("Both.docx")).toEqual([
    `- Boats.docx: its link "the boatman" is not in this file: Orchard.docx's stands in its place, as the numbers its paragraphs name such things by (r:id, w:id) mean others there. ${MEND}`,
  ]);
  copyFileSync(linked(`${RULES}${link("rId77", "the grower")}${BOATS}${link("rId78", "the boatman")}`, { rId77: GROWER, rId78: BOATMAN }), at("Both.docx"));
  expect(await crossed("Both.docx")).toEqual([]);
  // Led to an address of neither: a change that was asked for.
  copyFileSync(linked(`${RULES}${link("rId77", "the grower")}${BOATS}${link("rId78", "the boatman")}`, { rId77: GROWER, rId78: "mailto:office@example.org" }), at("Both.docx"));
  expect(await crossed("Both.docx")).toEqual([]);
});

it("names the footnotes of one that are the other's there", async () => {
  copyFileSync(wordFileWithNotes("Orchard.docx", `${RULES}${noted("The hedges are cut in March.", 1)}`, ["Not in a wet year."]), at("Orchard.docx"));
  copyFileSync(wordFileWithNotes("Boats.docx", `${BOATS}${noted("The slate is new.", 1)}`, ["A gift of the mill."]), at("Boats.docx"));
  request();
  copyFileSync(wordFileWithNotes("Both.docx", `${RULES}${noted("The hedges are cut in March.", 1)}${BOATS}${noted("The slate is new.", 1)}`, ["Not in a wet year."]), at("Both.docx"));
  expect(await crossed("Both.docx")).toEqual([expect.stringMatching(/^- Boats\.docx: its footnote "A gift of the mill\." is not in this file: Orchard\.docx's stands in its place/u)]);
});

const point = (words: string, list = 50): string => `<w:p><w:pPr><w:numPr><w:ilvl w:val="0"/><w:numId w:val="${list}"/></w:numPr></w:pPr><w:r><w:t>${words}</w:t></w:r></w:p>`;
/** A file of this body whose lists by these numbers mark their items so. */
function marked(body: string, by: Readonly<Record<number, readonly [string, string]>>): string {
  const file = wordFile("Marked.docx", body);
  const defs = Object.entries(by);
  editStyles(
    file,
    (xml) =>
      xml
        .replace(/(?=<w:num )|(?=<\/w:numbering>)/u, defs.map(([id, [fmt, text]]) => `<w:abstractNum w:abstractNumId="9${id}"><w:lvl w:ilvl="0"><w:start w:val="1"/><w:numFmt w:val="${fmt}"/><w:lvlText w:val="${text}"/></w:lvl></w:abstractNum>`).join(""))
        .replace("</w:numbering>", `${defs.map(([id]) => `<w:num w:numId="${id}"><w:abstractNumId w:val="9${id}"/></w:num>`).join("")}</w:numbering>`),
    "/word/numbering.xml",
  );
  return file;
}
const [STEPS, THINGS] = [["Lock the gate", "Hang up the key", "Tell the miller"], ["Two oars", "A bailer", "Six yards of rope"]];
const [NUMBERS, BULLETS, LETTERS] = [["decimal", "%1."] as const, ["bullet", "•"] as const, ["lowerLetter", "%1)"] as const];
const points = (words: readonly string[], list = 50): string => words.map((w) => point(w, list)).join("");

it("names a list of one that shows the other's numbers, or no mark, and leaves its count to that", async () => {
  const head = (words: string): string => para(words, "Heading1");
  copyFileSync(marked(`${head("The orchard")}${RULES}${points(STEPS)}`, { 50: NUMBERS }), at("Orchard.docx"));
  copyFileSync(marked(`${head("The boats")}${BOATS}${points(THINGS)}`, { 50: BULLETS }), at("Boats.docx"));
  request();
  const both = (list = 50): string => `${head("The orchard")}${RULES}${points(STEPS)}${head("The boats")}${BOATS}${points(THINGS, list)}`;
  const lists = async (): Promise<string[]> => (await runAo(["check", at("Both.docx")], envOf())).text.split("\n").filter((l) => /its list from|goes on counting/u.test(l));
  copyFileSync(marked(both(), { 50: NUMBERS }), at("Both.docx"));
  expect(await lists()).toEqual([`- Boats.docx: its list from "Two oars" shows "4." here where it had a bullet, as the number its paragraphs name it by (w:numId) means another list there, or none. ${MEND}`]);
  // The other way about, its numbers are bullets there.
  copyFileSync(marked(both(), { 50: BULLETS }), at("Both.docx"));
  expect(await lists()).toEqual([expect.stringContaining('- Orchard.docx: its list from "Lock the gate" shows a bullet here where it had "1.", as')]);
  copyFileSync(marked(both(), {}), at("Both.docx"));
  expect(await lists()).toEqual([expect.stringContaining('shows no mark here where it had "1."'), expect.stringContaining("shows no mark here where it had a bullet")]);
  // With a number of its own, and with marks that are neither file's, which somebody gave it.
  copyFileSync(marked(both(51), { 50: NUMBERS, 51: BULLETS }), at("Both.docx"));
  expect(await lists()).toEqual([]);
  copyFileSync(marked(both(), { 50: LETTERS }), at("Both.docx"));
  expect((await lists()).filter((l) => l.includes("its list from"))).toEqual([]);
});

it("says nothing of a list that a later version of the same file marks so", async () => {
  copyFileSync(marked(`${RULES}${points(STEPS)}`, { 50: BULLETS }), at("Rules 1.docx"));
  copyFileSync(marked(`${RULES}${points(STEPS)}`, { 50: NUMBERS }), at("Rules 2.docx"));
  copyFileSync(marked(`${BOATS}${points(THINGS, 60)}`, { 60: BULLETS }), at("Boats.docx"));
  request();
  copyFileSync(marked(`${RULES}${points(STEPS)}${BOATS}${points(THINGS, 60)}`, { 50: NUMBERS, 60: BULLETS }), at("Both.docx"));
  expect((await runAo(["check", at("Both.docx")], envOf())).text).not.toContain("its list from");
});

it("names the styles of one that the joined file does not hold, where they give a look", async () => {
  const STYLES = '<w:style w:type="paragraph" w:styleId="Rule"><w:name w:val="Rule Title"/><w:basedOn w:val="Normal"/><w:rPr><w:b/><w:sz w:val="30"/></w:rPr></w:style><w:style w:type="paragraph" w:styleId="Bare"><w:name w:val="Bare Text"/><w:basedOn w:val="Normal"/></w:style><w:style w:type="table" w:styleId="Rack"><w:name w:val="Rack Table"/><w:tblPr><w:tblBorders><w:top w:val="single" w:sz="8"/></w:tblBorders></w:tblPr></w:style>';
  const table = `<w:tbl><w:tblPr><w:tblStyle w:val="Rack"/><w:tblW w:w="0" w:type="auto"/></w:tblPr><w:tblGrid><w:gridCol w:w="3000"/></w:tblGrid><w:tr><w:tc><w:tcPr><w:tcW w:w="3000" w:type="dxa"/></w:tcPr>${para("Nine boats", "Rule")}</w:tc></w:tr></w:tbl>`;
  const boats = `${para("Who may row", "Rule")}${BOATS}${para("Nobody rows alone.", "Bare")}${table}`;
  const withStyles = (body: string): string => {
    const file = wordFile("Styled.docx", body);
    editStyles(file, (xml) => xml.replace("</w:styles>", `${STYLES}</w:styles>`));
    return file;
  };
  copyFileSync(wordFile("Orchard.docx", RULES), at("Orchard.docx"));
  copyFileSync(withStyles(boats), at("Boats.docx"));
  request();
  const styles = async (): Promise<string[]> => (await runAo(["check", at("Both.docx")], envOf())).text.split("\n").filter((l) => l.includes("its style"));
  copyFileSync(wordFile("Both.docx", `${RULES}${boats}`), at("Both.docx"));
  expect(await styles()).toEqual([
    '- Boats.docx: its styles "Rule Title" (2 paragraphs) and "Rack Table" (1 table) are not in this file, so those paragraphs show as plain text and such tables show without their lines and shades. Join the files with `ao new <file> --from <files>`, which takes each one\'s own along, or put each style (its w:style in word/styles.xml) into the joined file too.',
  ]);
  copyFileSync(withStyles(`${RULES}${boats}`), at("Both.docx"));
  expect(await styles()).toEqual([]);
});

it("holds every model's turn", () => {
  expect(isSure({ key: "crossed lists Boats.docx", rank: 0 })).toBe(true);
  expect(isSure({ key: "crossed Boats.docx", rank: 0 })).toBe(true);
});
