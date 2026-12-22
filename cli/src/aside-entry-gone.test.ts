// What ao keeps of a change set aside, its reviewer's name and date in a part of the file no page shows, goes with the
// comment that says it: deleted by its ↳ line, with its paragraph, or with a deletion accepted. Another reviewer's
// stays, and still turns back as that reviewer's change under its own date.
import { afterEach, beforeEach, describe, expect, it } from "vitest";
import { runAo } from "./cli.ts";
import { editBody, removeCopies } from "./testing/files.ts";
import { comments, del, ins, marks, p, r, turn } from "./testing/pond.ts";
import { mainXml, wordFile } from "./testing/word.ts";

afterEach(removeCopies);

const MABYN = 'w:author="Mabyn Lusk" w:date="2025-03-04T09:15:00Z"';
const ISOLDE = 'w:author="Isolde Penwarren" w:date="2025-03-05T16:40:00Z"';

/** The part ao keeps the set-aside changes in. */
const kept = (file: string): string => mainXml(file, "/customXml/item1.xml");

let file = "";
const save = async (...flags: string[]): Promise<void> => {
  const said = await runAo(["save", file, ...flags], {});
  expect(said.exit, said.text).toBe(0);
};

/** A file whose two reviewers' changes, one a paragraph, are both set aside in comments. */
beforeEach(async () => {
  file = wordFile(
    "Oars.docx",
    p(r("The slipway opens at "), del(11, MABYN, "seven"), ins(12, MABYN, "eight"), r(" in winter.")) +
      p(r("Oars are kept "), del(13, ISOLDE, "indoors"), ins(14, ISOLDE, "on the rack"), r(".")) +
      p(r("Ask for the key.")),
  );
  await runAo(["open", file], {});
  turn(file, () => true, "pending", "comment");
  await save();
  expect(comments(file)).toHaveLength(2);
  expect(kept(file)).toContain("Mabyn Lusk");
});

describe("the reviewer and date kept of a change set aside", () => {
  it.each([
    ["its comment's line is deleted", (l: string) => l.includes("↳ comment") && l.includes("Mabyn Lusk suggested")],
    ["its paragraph is deleted", (l: string) => l.includes("The slipway") || l.includes("Mabyn Lusk suggested")],
  ])("are gone from the file once %s, and the other reviewer's stay", async (_, goes) => {
    editBody(file, (lines) => lines.filter((l) => !goes(l)));
    await save();
    expect(comments(file)).toHaveLength(1);
    expect(kept(file)).not.toMatch(/Mabyn|2025-03-04/u);
    turn(file, (l) => l.includes("Isolde Penwarren suggested"), "comment", "pending");
    await save();
    expect(marks(mainXml(file))).toEqual([
      'del Isolde Penwarren 2025-03-05T16:40:00Z "indoors"',
      'ins Isolde Penwarren 2025-03-05T16:40:00Z "on the rack"',
    ]);
    expect(kept(file)).not.toMatch(/Isolde|2025-03-05/u);
  });

  it("are gone once a tracked deletion of its paragraph is accepted", async () => {
    editBody(file, (lines) => lines.filter((l) => !/The slipway|Mabyn Lusk suggested/u.test(l)));
    await save("--track", "--close");
    expect(kept(file)).toContain("Mabyn Lusk");
    await runAo(["open", file], {});
    turn(file, () => true, "your pending", "your accept");
    await save();
    expect(comments(file)).toHaveLength(1);
    expect(kept(file)).not.toMatch(/Mabyn|2025-03-04/u);
    expect(kept(file)).toContain("Isolde Penwarren");
  });
});
