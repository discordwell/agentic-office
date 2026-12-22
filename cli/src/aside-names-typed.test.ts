// A save that types the words of a change set aside in a comment says whose change it is and how to make it theirs,
// naming the reviewer whole when the name, or the name of the comment's author, holds brackets, a colon or quote
// marks: one under a session name with a colon. A comment in ao's older words under the reviewer's own name, with no
// key, is theirs, as a person writes the same: no advice.
import { afterEach, describe, expect, it } from "vitest";
import { runAo } from "./cli.ts";
import { asideLine, FORMS, olderForm, saved, setAside } from "./testing/aside-names.ts";
import { bodyLines, editBody, removeCopies } from "./testing/files.ts";

afterEach(removeCopies);

const typed365 = (file: string): void =>
  editBody(file, (ls) => ls.map((l) => (/^\s*↳/u.test(l) ? l : l.replace("fee is 340 for", "fee is 365 for"))));

/** The advice, naming the line the comment is on in the folder the save laid out. */
const advice = (file: string, name: string): string =>
  `"365", typed by this save, is what comment #1 (body.md line ${bodyLines(file).indexOf(asideLine(file, name)) + 1}) says ${name} suggested; this save wrote it as yours. To make it ${name}'s change instead, under their name and date, and keep the rest of this save: write "340" again where this save typed "365" and save, then turn that ↳ line's "comment" into "pending" and save.`;

describe("a save that types a set-aside change's words", () => {
  for (const [form, name] of FORMS)
    it(`gives no advice for a comment in the older words under the reviewer's own name (${form})`, async () => {
      const file = olderForm(name);
      expect((await runAo(["open", file], {})).exit).toBe(0);
      typed365(file);
      const said = await saved(file, ["--track"]);
      expect(said).not.toContain("suggested");
      expect(said).not.toContain('"pending"');
    });

  it("names the reviewer whole, the comment under a session name with a colon", async () => {
    const [name, session] = ["Iselt Varrow (Brine) (Hulks)", "Capstan: Pellam Ruan"];
    const file = await setAside(name, ["--author", session]);
    typed365(file);
    const said = await saved(file, ["--track", "--author", session]);
    expect(said).toContain(advice(file, name));
  });
});
