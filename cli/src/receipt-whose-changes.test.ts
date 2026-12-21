// A Word save's receipt says whose the saved file's tracked changes are beside how many they are: one author by name,
// three at most with each one's count, and how many more, so an agent that reads the receipt last does not report
// another person's pending change as its own.
import { afterEach, expect, it } from "vitest";
import { runAo } from "./cli.ts";
import { editBody, removeCopies } from "./testing/files.ts";
import { wordFile } from "./testing/word.ts";

afterEach(removeCopies);

let id = 0;
/** A paragraph that ends with an author's pending insertion of `words`. */
const inserted = (author: string, words: string): string =>
  `<w:p><w:r><w:t xml:space="preserve">The hive log says </w:t></w:r><w:ins w:id="${++id}" w:author="${author}" w:date="2026-05-04T09:00:00Z"><w:r><w:t>${words}</w:t></w:r></w:ins></w:p>`;
const PLAIN = "<w:p><w:r><w:t>Smoke is used once a week.</w:t></w:r></w:p>";

/** The line that counts the saved file's changes, after "once" is made "twice" in the plain paragraph. */
async function counted(blocks: readonly string[], ...flags: string[]): Promise<string> {
  const file = wordFile("Hive log.docx", [PLAIN, ...blocks].join(""));
  expect((await runAo(["open", file, ...flags], {})).exit).toBe(0);
  editBody(file, (lines) => lines.map((l) => l.replace("used once", "used twice")));
  const saved = await runAo(["save", file, "--close"], {});
  expect(saved.exit, saved.text).toBe(0);
  return /^The saved file holds (.*): a count/mu.exec(saved.text)?.[1] ?? "";
}

it("names the one author of the file's changes, another person's where the save wrote directly", async () => {
  expect(await counted([inserted("Ottiwell Orrell", "all is well")])).toBe(
    "1 tracked change (1 insertion by Ottiwell Orrell)",
  );
});

it("says all are one author's where they are of two kinds", async () => {
  expect(await counted([], "--track", "--author", "Pascoe Ludd")).toBe(
    "2 tracked changes (1 insertion, 1 deletion, all by Pascoe Ludd)",
  );
});

it("names three authors, the most changes first, and counts the others'", async () => {
  const blocks = [
    ...["queens", "drones", "brood"].map((w) => inserted("Tolliver &amp; Marlo", w)),
    inserted("Ottiwell Orrell", "wax"),
    inserted("Oswin Peverell", "honey"),
    inserted("Jessamy Hask", "frames"),
  ];
  expect(await counted(blocks, "--track", "--author", "Pascoe Ludd")).toBe(
    "8 tracked changes (7 insertions, 1 deletion; 3 by Tolliver & Marlo, 2 by Pascoe Ludd, 1 by Ottiwell Orrell, 2 by 2 others)",
  );
});
