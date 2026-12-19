// A set-aside change's ↳ line turned in a save that also edits its paragraph, the reviewer's display name holding
// brackets, a colon or quote marks: held for a save of its own beside an edit of other words, which then makes the
// change under that name; refused beside an edit of the words its change is on, naming the comment and the edit to
// leave, as for any name.
import { afterEach, describe, expect, it } from "vitest";
import { runAo } from "./cli.ts";
import { asideLine, authored, FORMS, saved, setAside, theirs } from "./testing/aside-names.ts";
import { editBody, removeCopies } from "./testing/files.ts";
import { lineOf, turn } from "./testing/pond.ts";

afterEach(removeCopies);

describe("a set-aside line turned in a save that edits its paragraph", () => {
  for (const [form, name] of FORMS)
    it(`is held, and a save with no other edit brings it back under their name (${form})`, async () => {
      const file = await setAside(name);
      turn(file, (l) => l === asideLine(file, name), "comment", "pending");
      editBody(file, (ls) => ls.map((l) => l.replace("for each boat.", "for every boat.")));
      const held = await runAo(["save", file], {});
      expect(held.text).toMatch(/^Saved Dues\.docx: 1 change/u);
      expect(held.text).toContain("body.md line 2: A comment made into its change is saved on its own");
      await saved(file, []);
      expect(authored(file)).toEqual(theirs(name));
      expect(lineOf(file, "The mooring fee")).toMatch(/ The mooring fee is 365 for every boat\.$/u);
    });

  for (const [form, name] of FORMS)
    it(`is refused where the edit changes the words its change is on, naming the edit to leave (${form})`, async () => {
      const file = await setAside(name);
      turn(file, (l) => l === asideLine(file, name), "comment", "pending");
      editBody(file, (ls) => ls.map((l) => l.replace("fee is 340 for", "fee is 350 for")));
      const s = await runAo(["save", file], {});
      expect(s.exit, s.text).toBe(1);
      expect(s.text).toContain(
        `- body.md line 2: comment #1 turned into "pending" makes the change it says of "340", which this save also edits in line 1 ("340" → "350"); made after that edit, it would find no "340". Leave the edit for the next save: write "340" for "350" in line 1 again and save to make this line's change.`,
      );
    });
});
