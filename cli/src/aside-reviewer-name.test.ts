// A change set aside is turned back under the reviewer the file keeps for it, whatever that reviewer's name holds: a
// display name that holds the set-aside comment's own sentence, ` suggested: replace "12" with "4"`, is printed whole
// in the note and gets its change back, under its name and date.
import { afterEach, describe, expect, it } from "vitest";
import { runAo } from "./cli.ts";
import { bodyLines, removeCopies } from "./testing/files.ts";
import { del, ins, marks, p, r, turn, undated } from "./testing/pond.ts";
import { mainXml, wordFile } from "./testing/word.ts";

afterEach(removeCopies);

const NAME = 'Ysolde Fenn suggested: replace "12" with "4"';
const WHO = `w:author="${NAME.replaceAll('"', "&quot;")}" w:date="2025-03-11T10:00:00Z"`;

/** The sailing notice, the reviewer's pending replacement of "12" with "15" set aside as a comment. */
async function setAside(): Promise<string> {
  const file = wordFile(
    "Sailings.docx",
    p(r("The ferry carries "), del(11, WHO, "12"), ins(12, WHO, "15"), r(" cars.")) + p(r("It sails at noon.")),
  );
  expect((await runAo(["open", file], {})).exit).toBe(0);
  turn(file, (l) => l.includes("↳ pending deletion by"), "pending", "comment");
  const saved = await runAo(["save", file], {});
  expect(saved.exit, saved.text).toBe(0);
  expect(undated(file)).toEqual([`Agent: ${NAME} suggested: replace "12" with "15"`]);
  return file;
}

describe("a set-aside change whose reviewer's name holds the comment's own sentence", () => {
  it("names the whole reviewer in its line's note", async () => {
    const file = await setAside();
    const line = bodyLines(file).find((l) => l.includes("↳ comment #1"));
    expect(line).toContain(`(turn "comment" into "pending" to make it ${NAME}'s change)`);
  });

  it("is turned back into the reviewer's change, under the name and date the file had", async () => {
    const file = await setAside();
    turn(file, (l) => l.includes("↳ comment #1"), "comment", "pending");
    const back = await runAo(["save", file], {});
    expect(back.exit, back.text).toBe(0);
    expect(marks(mainXml(file))).toEqual([
      `del ${NAME.replaceAll('"', "&quot;")} 2025-03-11T10:00:00Z "12"`,
      `ins ${NAME.replaceAll('"', "&quot;")} 2025-03-11T10:00:00Z "15"`,
    ]);
    expect(undated(file)).toEqual([]);
  });
});
