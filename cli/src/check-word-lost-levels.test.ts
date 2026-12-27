// Points and clauses of a Word file that stood under another one, where the text was written anew: ao check names those
// that stand beside it now, with the style or the level that puts them back, and nothing where they kept their level,
// where the point above them went, or where a list became headings.
import { afterEach, expect, it } from "vitest";
import { runAo } from "./cli.ts";
import { removeCopies } from "./testing/files.ts";
import { wordMadeFile } from "./testing/word-notes.ts";

afterEach(removeCopies);

const level = (k: number, form: string, text: string): string =>
  `<w:lvl w:ilvl="${k}"><w:start w:val="1"/><w:numFmt w:val="${form}"/><w:lvlText w:val="${text}"/><w:lvlJc w:val="left"/><w:pPr><w:ind w:left="${720 * (k + 1)}" w:hanging="360"/></w:pPr></w:lvl>`;
const numbering = {
  abstracts: `<w:abstractNum w:abstractNumId="7"><w:multiLevelType w:val="multilevel"/>${level(0, "decimal", "%1.")}${level(1, "lowerLetter", "(%2)")}</w:abstractNum>`,
  nums: '<w:num w:numId="7"><w:abstractNumId w:val="7"/></w:num>',
};
const para = (words: string, props = ""): string => `<w:p>${props === "" ? "" : `<w:pPr>${props}</w:pPr>`}<w:r><w:t xml:space="preserve">${words}</w:t></w:r></w:p>`;
/** A clause, or one under it where a gap stands before it. */
const clause = (words: string): string => para(words.trim(), `<w:numPr><w:ilvl w:val="${words.startsWith(" ") ? 1 : 0}"/><w:numId w:val="7"/></w:numPr>`);
const lease = (name: string, ...clauses: readonly string[]): string => wordMadeFile(name, [para("The lease of the net loft"), ...clauses.map(clause), para("Signed on the quay.")].join(""), { numbering });
const said = async (now: string, was: string): Promise<string[]> => (await runAo(["check", now, "--against", was], { PATH: "" })).text.split("\n").filter((l) => l.startsWith("- "));

const RENT = ["The tenant pays the rent", " on the first of each month", " in one sum"];
const KEEP = ["The tenant keeps the loft dry", " and mends its roof"];
const was = (): string => lease("Loft.docx", ...RENT, ...KEEP);

it("names the clauses that stood under another one and are numbered beside it now", async () => {
  expect(await said(lease("Loft 2.docx", ...RENT.map((c) => c.trim()), ...KEEP), was())).toEqual([
    '- the text: 2 points stood a level under the one above them and stand beside it now: "on the first of each month" and "in one sum". Put them under it again (w:ilvl 1), or say in your reply that they are points of their own.',
  ]);
});

it("names one written anew that stands beside its clause, where the others stand under theirs", async () => {
  expect(await said(lease("Loft 2.docx", ...RENT, "The tenant insures the loft", "for its full worth"), was())).toEqual([
    '- the text: "for its full worth" took the place of a point a level under the one above it and stands beside that now. Put it under it again (w:ilvl 1), or say in your reply that it is a point of its own.',
  ]);
});

it("says nothing of clauses that kept their level, or whose own clause went", async () => {
  expect(await said(lease("Loft 2.docx", ...RENT, "The tenant insures the loft", " for its full worth"), was())).toEqual([]);
  expect(await said(lease("Loft 2.docx", ...RENT, "and mends its roof"), was())).toEqual([]);
});

it("names a clause that lost its number where it stands, and not one that went into another part's running text", async () => {
  const head = (words: string): string => para(words, '<w:outlineLvl w:val="0"/>');
  const dry = "The tenant keeps the loft dry";
  const loft = (name: string, clauses: string, text: string): string => wordMadeFile(name, [head("What the tenant does"), clauses, head("What the owner does"), text].join(""), { numbering });
  const owner = [para("The owner mends the roof."), para("The owner paints the doors.")];
  const old = loft("Loft.docx", [RENT[0] ?? "", dry, "The tenant locks the gate"].map(clause).join(""), owner.join(""));
  const text = owner.join(para(dry));
  expect((await said(loft("Loft 2.docx", [RENT[0] ?? "", "The tenant locks the gate"].map(clause).join(""), text), old)).join("\n")).not.toContain("plain text now");
  expect(await said(loft("Loft 2.docx", `${clause(RENT[0] ?? "")}${para(dry)}${clause("The tenant locks the gate")}`, owner.join("")), old)).toContainEqual(expect.stringContaining(`a list item is plain text now: "${dry}". Give it its bullet or number, the document's own and not a typed one, unless it was to be plain text.`));
});
