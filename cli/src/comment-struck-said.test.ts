// A comment on words a tracked save deletes has its range take in a kept word beside them, since Word shows no comment
// on deleted words alone. The comment's line in the folder quotes the deleted words, with a mark that its range takes
// in that kept word so that Word shows it, and stays there if the deletion is accepted: after the save, and on a fresh
// open of a copy of the saved file.
import { afterEach, describe, expect, it } from "vitest";
import { bodyLines, removeCopies, reopenedLines } from "./testing/files.ts";
import { isUnder, savedLicence, STRUCK } from "./testing/struck-licence.ts";

afterEach(removeCopies);

/** Each of the three comments' lines, its number left out. */
const struckLines = (lines: readonly string[]): string[] =>
  STRUCK.map((s) =>
    (lines.find((l) => isUnder(l) && l.endsWith(`: ${s.text}`)) ?? "")
      .trim()
      .replace(/#\d+/u, "#N"),
  );
const WANTED = STRUCK.map(
  (s) =>
    `↳ comment #N by Author on "${s.quote}" (its range takes in "${s.kept}" so that Word shows it; it stays on "${s.kept}" if the deletion is accepted): ${s.text}`,
);

describe("a comment on words a tracked save deletes", () => {
  it("is listed on the deleted words it quotes, marked with the kept word, after the save and on a fresh open", async () => {
    const { file } = await savedLicence();
    expect({
      saved: struckLines(bodyLines(file)),
      reopened: struckLines(await reopenedLines(file)),
    }).toEqual({ saved: WANTED, reopened: WANTED });
  });
});
