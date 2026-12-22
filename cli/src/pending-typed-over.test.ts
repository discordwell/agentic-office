// A tracked save's own pending words are changed as any words are: typed over, they stay one change from the
// document's words to the new ones, and the old words typed back leave no change. The receipt of a tracked save says
// so, since its marks look like ones to reject first; a save that tracks nothing does not.
import { afterEach, expect, it } from "vitest";
import { runAo } from "./cli.ts";
import { editBody, removeCopies } from "./testing/files.ts";
import { ins, marks, p, r } from "./testing/pond.ts";
import { mainXml, wordFile } from "./testing/word.ts";

afterEach(removeCopies);

const SAID = "To change your pending words, type over them in their line";

async function saved(file: string, from: string, to: string, ...flags: string[]): Promise<string> {
  editBody(file, (ls) => ls.map((l) => (/^\s*↳/u.test(l) ? l : l.replace(from, to))));
  const said = await runAo(["save", file, ...flags], {});
  expect(said.exit, said.text).toBe(0);
  return said.text;
}
/** The file's marks without their dates. */
const made = (file: string): string[] =>
  marks(mainXml(file)).map((m) => m.replace(/ \d{4}-\d\d-\d\dT[\d:]+Z/u, ""));

it("a tracked save says how its pending words are changed, and typed over they are one change", async () => {
  const file = wordFile("Slipway oars.docx", p(r("The slipway keeps 40 oars.")));
  await runAo(["open", file, "--track"], {});
  expect(await saved(file, " 40", " 44")).toContain(SAID);
  expect(await saved(file, " 44", " 46")).toContain(SAID);
  expect(made(file)).toEqual(['del Agent "40"', 'ins Agent "46"']);
  expect(await saved(file, " 46", " 40")).not.toContain(SAID);
  expect(made(file)).toEqual([]);
});

it("a save that leaves only another person's words pending, or tracks nothing, says no word of it", async () => {
  const theirs = ins(7, 'w:author="Isolde Varnham" w:date="2026-12-04T11:00:00Z"', "spare ");
  const file = wordFile("Slipway oars.docx", p(r("The slipway keeps 40 "), theirs, r("oars here.")));
  await runAo(["open", file], {});
  expect(await saved(file, " 40", " 44")).not.toContain(SAID);
  expect(await saved(file, " here", "", "--track")).not.toContain(SAID);
});
