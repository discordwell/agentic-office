// A new list's definition is written directly in a tracked save too, which its receipt says with what rejecting the
// change leaves; a direct save has no change to reject, and says nothing of rejecting or of a tracked form.
import { dirname, join } from "node:path";
import { afterEach, expect, it } from "vitest";
import { runAo } from "./cli.ts";
import { editBody, inserted, removeCopies } from "./testing/files.ts";
import { firstLevel, item, otherTool, para, paragraphOf } from "./testing/lists.ts";

afterEach(removeCopies);

const DOTS = `<w:abstractNum w:abstractNumId="30"><w:multiLevelType w:val="singleLevel"/><w:lvl w:ilvl="0"><w:start w:val="1"/><w:numFmt w:val="bullet"/><w:lvlText w:val="–"/><w:lvlJc w:val="left"/><w:pPr><w:ind w:left="425" w:hanging="425"/></w:pPr></w:lvl></w:abstractNum>`;
const NUM = '<w:num w:numId="30"><w:abstractNumId w:val="30"/></w:num>';

/** The receipt of a save that adds a first bulleted list after the line "Rules.". */
async function listed(file: string, ...flags: string[]): Promise<string> {
  await runAo(["open", file, "--fresh"], {});
  editBody(file, inserted("Rules.", "- Sweep the floor.", "- Shut the hatch."));
  const said = await runAo(["save", file, ...flags], {});
  expect(said.exit, said.text).toBe(0);
  expect(firstLevel(file, paragraphOf(file, "Shut the hatch").numId)).toContain("bullet");
  return said.text;
}

const plain = () => otherTool("cellar.docx", [para("Rules."), para("Ask first.")].join(""), "", "");

it("a tracked save says what rejecting a new list leaves", async () => {
  expect(await listed(plain(), "--track")).toContain("rejecting the change leaves it unused");
});

it("a direct save says nothing of rejecting a new list", async () => {
  const said = await listed(plain());
  expect(said).toContain("made directly");
  expect(said).not.toMatch(/reject|tracked form|definition/u);
});

it("a direct save of a file made like another says whose list the new one is, and no more", async () => {
  const source = otherTool("pantry.docx", [para("Rules."), item("Label the jars.", 30)].join(""), DOTS, NUM);
  const file = join(dirname(source), "cellar.docx");
  await runAo(["new", file, "--like", source], {});
  editBody(file, (lines) => [...lines, "Rules."]);
  await runAo(["save", file], {});
  const said = await listed(file);
  expect(said).toContain("the new list is bulleted as the document's own list\n");
  expect(said).not.toMatch(/reject|tracked form/u);
});
