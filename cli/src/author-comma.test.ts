// A session author whose name holds a comma, as Word's "Last, First": a folder opened with no --author shows that
// author's pending change as theirs, and a save as them shows it as "your pending"; the two lines name one change,
// so a save of another edit leaves them be and says nothing of them.
import { afterEach, expect, it } from "vitest";
import { runAo } from "./cli.ts";
import { bodyLines, editBody, removeCopies } from "./testing/files.ts";
import { del, ins, marks, p, r } from "./testing/pond.ts";
import { mainXml, wordFile } from "./testing/word.ts";

afterEach(removeCopies);

const SENAN = "Carnoweth, Senan";
const BY = `w:author="${SENAN}" w:date="2025-04-17T09:10:00Z"`;

it.each([false, true])("leaves the change of an author named with a comma be (tracked: %s)", async (track) => {
  const fee = p(r("The rent is "), del(11, BY, "300"), ins(12, BY, "320"), r(" a month."));
  const file = wordFile("Rent.docx", fee + p(r("The gate shuts at nine.")));
  expect((await runAo(["open", file], {})).exit).toBe(0);
  expect(bodyLines(file)).toContain(`  ↳ pending deletion by ${SENAN}, 2025-04-17: "300"`);
  editBody(file, (ls) => ls.map((l) => l.replace("shuts at nine", "shuts at ten")));
  const saved = await runAo(["save", file, "--author", SENAN, ...(track ? ["--track"] : [])], {});
  expect(saved.exit, saved.text).toBe(0);
  expect(saved.text).not.toContain("Not written");
  expect(saved.text).not.toContain("a save puts back a ↳ line");
  expect(marks(mainXml(file)).slice(0, 2)).toEqual([
    `del ${SENAN} 2025-04-17T09:10:00Z "300"`,
    `ins ${SENAN} 2025-04-17T09:10:00Z "320"`,
  ]);
  expect(bodyLines(file)).toContain('  ↳ your pending deletion, 2025-04-17: "300"');
});
