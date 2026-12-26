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

it("holds every model's turn", () => {
  expect(isSure({ key: "crossed Boats.docx", rank: 0 })).toBe(true);
});
