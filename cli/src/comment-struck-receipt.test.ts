// A tracked save that writes a comment on words it deletes takes the comment's range in to a kept word beside them,
// since Word shows no comment on deleted words alone, which no line asked for. Its receipt says so for each such
// comment on a line of its own, naming the kept word, why, and that the comment stays there if the deletion is
// accepted, and the count of changes past the first twelve never folds those lines away.
import { afterEach, describe, expect, it } from "vitest";
import { removeCopies } from "./testing/files.ts";
import { savedLicence, STRUCK } from "./testing/struck-licence.ts";

afterEach(removeCopies);

describe("a tracked save of sixteen comments, three on words it deletes", () => {
  it("says on a line of its own, for each of the three, the kept word its range takes in and why", async () => {
    const { receipt } = await savedLicence();
    const notes = receipt.split("\n").filter((l) => l.includes("also takes in the kept word"));
    expect(notes.map((l) => l.replace(/line \d+/u, "line N"))).toEqual(
      STRUCK.map(
        (s) =>
          `- note: body.md line N: the comment on "${s.quote}" also takes in the kept word "${s.kept}", as Word shows no comment on deleted words alone; it stays on "${s.kept}" if the deletion is accepted`,
      ),
    );
  });
});
