// ao check on a change that ao set aside in a comment, against the file with that comment: taken, it is an answer to a
// reviewer's change, as it is where the change stood in the text, and no change that nobody recorded.
import { copyFileSync } from "node:fs";
import { afterEach, expect, it } from "vitest";
import { runAo } from "./cli.ts";
import { editBody, removeCopies } from "./testing/files.ts";
import { del, ins, p, r, turn } from "./testing/pond.ts";
import { wordFile } from "./testing/word.ts";

afterEach(removeCopies);

const ODHRAN = 'w:author="Odhran Kitto" w:date="2025-08-14T10:00:00Z"';
const SENARA = 'w:author="Senara Jewell" w:date="2025-09-03T15:30:00Z"';
const SUGGESTED = " suggested: ";

async function saved(file: string, edit: () => void): Promise<void> {
  expect((await runAo(["open", file], {})).exit).toBe(0);
  edit();
  const { exit, text } = await runAo(["save", file], {});
  expect(exit, text).toBe(0);
  await runAo(["close", file], {});
}

/** What the check says of the fare's line without a record, where `edit` changed the file with Odhran's change of the fare set aside. */
async function unrecorded(...edits: ((file: string) => void)[]): Promise<string[]> {
  const fare = p(r("The ferry fare is "), del(11, ODHRAN, "12"), ins(12, ODHRAN, "14"), r(" pence for a grown-up."));
  const file = wordFile("Fares.docx", fare + p(r("The last boat leaves at "), del(13, SENARA, "dusk"), ins(14, SENARA, "eight"), r(".")));
  await saved(file, () => turn(file, (l) => /↳ pending \w+ by Odhran Kitto,/u.test(l), "pending", "comment"));
  const old = `${file.slice(0, -"Fares.docx".length)}Fares as given.docx`;
  copyFileSync(file, old);
  for (const edit of edits) await saved(file, () => edit(file));
  const { text } = await runAo(["check", file, "--against", old], { PATH: "" });
  return text.split("\n").filter((l) => l.startsWith("- ") && l.includes("without a record"));
}

it("takes a change set aside in a comment for no change without a record once it is taken, and another of its words for one", async () => {
  const back = (file: string): void => turn(file, (l) => l.includes(SUGGESTED), "comment", "pending");
  const taken = (file: string): void => turn(file, (l) => /↳ pending \w+ by Odhran Kitto,/u.test(l), "pending", "accept");
  expect(await unrecorded(back, taken)).toEqual([]);
  const typed = (fare: string) => (file: string): void => editBody(file, (ls) => ls.filter((l) => !l.includes(SUGGESTED)).map((l) => l.replace("fare is 12", `fare is ${fare}`)));
  expect(await unrecorded(typed("14"))).toEqual([]);
  expect(await unrecorded(typed("15"))).toEqual([
    '- the text: the file holds tracked changes still to be answered, and a paragraph was changed without a record: "The ferry fare is 15 pence for a grown-up.". Make the change as a tracked change, or say in your reply where the file changed.',
  ]);
});
