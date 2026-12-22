// A save's receipt says in words what body.md shows no name or no words of: an empty paragraph taken out, where it read
// deleted "", and the item of a table's cell whose list a line joined, where it gave an anchor no line shows.
import { afterEach, expect, it } from "vitest";
import { runAo } from "./cli.ts";
import { bodyLines, editBody, removeCopies } from "./testing/files.ts";
import { p, r } from "./testing/pond.ts";
import { wordFile } from "./testing/word.ts";

afterEach(removeCopies);

const receipt = async (file: string, edit: (ls: string[]) => string[]): Promise<string> => {
  editBody(file, edit);
  const s = await runAo(["save", file], {});
  expect(s.exit, s.text).toBe(0);
  return s.text;
};

it("names an empty paragraph taken out as one", async () => {
  const file = wordFile("Mill.docx", p(r("Mill rules.")) + p() + p(r("Closed on Monday.")));
  expect((await runAo(["open", file], {})).exit).toBe(0);
  const said = await receipt(file, (ls) => ls.filter((_, k) => k !== 1));
  expect(said).toContain("body.md, was line 2: deleted an empty paragraph");
  expect(said).not.toContain('deleted ""');
});

it("names a cell's item whose list a line joined by its words", async () => {
  const file = wordFile("Mill.docx", p(r("Mill rules.")));
  expect((await runAo(["open", file], {})).exit).toBe(0);
  await receipt(file, (ls) => [ls[0] ?? "", "| Tool | Use |", "| Rope | - Lift the sacks. |", "| Saw | none |", ...ls.slice(1)]);
  const said = await receipt(file, (ls) => ls.map((l) => l.replace("| none |", "| - Cut the boards. |")));
  expect(said).toContain('joined the list of "Lift the sacks."');
  const shown = bodyLines(file).join("\n");
  for (const [, anchor] of said.matchAll(/the list of \{([0-9a-z]{6})\}/gu))
    expect(shown).toContain(`{${anchor}}`);
});
