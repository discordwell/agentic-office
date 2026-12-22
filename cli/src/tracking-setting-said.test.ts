// A tracked save leaves a file's own Track Changes setting as it is, and where that is off the save that writes the
// author's first tracked changes says so: what a person types beside them in Word is not tracked.
import { afterEach, describe, expect, it } from "vitest";
import { runAo } from "./cli.ts";
import { editBody, removeCopies } from "./testing/files.ts";
import { mainXml, wordFile } from "./testing/word.ts";

afterEach(removeCopies);

const SAID = "The file's own Track Changes setting is off, as it was";
const kites = (): string =>
  wordFile(
    "Kite notes.docx",
    "<w:p><w:r><w:t>Kites go up at noon.</w:t></w:r></w:p><w:p><w:r><w:t>Bring a spare line.</w:t></w:r></w:p>",
  );
/** The receipt of a save after `from` became `to` in the body. */
async function saved(file: string, from: string, to: string, ...how: string[]): Promise<string> {
  editBody(file, (ls) => ls.map((l) => (l.includes("↳") ? l : l.replace(from, to))));
  const said = await runAo(["save", file, ...how], {});
  expect(said.exit, said.text).toBe(0);
  return said.text;
}

describe("a file whose Track Changes setting is off", () => {
  it("is said to have it off by the first tracked save, once, and keeps it off", async () => {
    const file = kites();
    const settings = mainXml(file, "/word/settings.xml");
    await runAo(["open", file], {});
    expect(await saved(file, "noon", "one", "--track")).toContain(SAID);
    expect(await saved(file, "a spare", "one spare", "--track")).not.toContain(SAID);
    expect(mainXml(file, "/word/settings.xml")).toBe(settings);
  });

  it("is not spoken of by a direct save, nor by a tracked one that writes a comment alone", async () => {
    const file = kites();
    await runAo(["open", file], {});
    expect(await saved(file, "noon", "one")).not.toContain(SAID);
    editBody(file, (ls) =>
      ls.flatMap((l) => (l.includes("spare") ? [l, '  ↳ comment on "spare": How long?'] : [l])),
    );
    const said = await runAo(["save", file, "--track"], {});
    expect(mainXml(file, "/word/comments.xml")).toContain("How long?");
    expect(said.text).not.toContain(SAID);
  });
});
