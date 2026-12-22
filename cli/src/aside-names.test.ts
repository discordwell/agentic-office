// A reviewer's display name can hold brackets, a colon or quote marks, and the ↳ comment line of their change set
// aside prints it in the comment's words. Turned into "pending" or "accept",
// that line makes the change again under the reviewer's whole name and own date: a change the folder set aside, one
// under a session name with a colon or with the ` on "` a quote follows, and a clash's side that ao bring set aside. A
// comment under the reviewer's own name in ao's older words is theirs, as a person writes the same: read whole, and
// refused when turned.
import { afterEach, describe, expect, it } from "vitest";
import { runAo } from "./cli.ts";
import {
  asideLine,
  authored,
  by,
  fee,
  FORMS,
  DAY,
  olderForm,
  saved,
  setAside,
  SLIP,
  theirs,
} from "./testing/aside-names.ts";
import { bodyLines, removeCopies } from "./testing/files.ts";
import { comments, del, ins, lineOf, p, r, turn } from "./testing/pond.ts";
import { mainXml, wordFile } from "./testing/word.ts";

afterEach(removeCopies);

describe("a set-aside change of a reviewer whose name holds brackets, a colon or quote marks", () => {
  for (const flags of [[], ["--track"]])
    for (const [form, name] of FORMS)
      it(`comes back under their name and date in one save, its line turned into "pending" (${form}${flags.length > 0 ? ", tracked" : ""})`, async () => {
        const file = await setAside(name, flags);
        const line = asideLine(file, name);
        expect(line).toContain(' on "340"');
        expect(line.endsWith(`: ${name} suggested: replace "340" with "365"`), line).toBe(true);
        turn(file, (l) => l === line, "comment", "pending");
        const s = await runAo(["save", file, ...flags], {});
        expect(s.exit, s.text).toBe(0);
        expect(authored(file)).toEqual(theirs(name));
        expect(bodyLines(file)).toContain(`  ↳ pending deletion by ${name}, ${DAY}: "340"`);
        expect((await runAo(["save", file, ...flags], {})).text).toMatch(/^Nothing to save/u);
      });

  for (const [form, name] of FORMS)
    it(`is written directly, its line turned into "accept" (${form})`, async () => {
      const file = await setAside(name);
      turn(file, (l) => l === asideLine(file, name), "comment", "accept");
      await saved(file, []);
      expect(authored(file)).toEqual([]);
      expect(lineOf(file, "The mooring fee")).toMatch(/ The mooring fee is 365 for each boat\.$/u);
      expect(bodyLines(file).filter((l) => /^\s*↳/u.test(l))).toEqual([]);
    });

  it("comes back when the session's own name, which the comment is under, holds a colon and brackets", async () => {
    const [name, session] = ["Brannoc Udy (Kelpwork)", "Capstan: Pellam Ruan (Slipway)"];
    const file = await setAside(name, ["--author", session]);
    const line = asideLine(file, name);
    expect(line).toMatch(/^ {2}↳ comment #1 by Capstan: Pellam Ruan \(Slipway\) on "340"/u);
    turn(file, (l) => l === line, "comment", "pending");
    await saved(file, ["--author", session]);
    expect(authored(file)).toEqual(theirs(name));
  });

  for (const verb of ["pending", "accept"])
    it(`comes back when the session's own name holds the ' on "' a quote follows, its line turned into "${verb}"`, async () => {
      const [name, session] = ["Brannoc Udy (Kelpwork)", 'Tallyroom on "B"'];
      const file = await setAside(name, ["--author", session]);
      const line = asideLine(file, name);
      expect(line).toMatch(/^ {2}↳ comment #1 by Tallyroom on "B" on "340"/u);
      turn(file, (l) => l === line, "comment", verb);
      await saved(file, ["--author", session]);
      expect(authored(file)).toEqual(verb === "pending" ? theirs(name) : []);
      expect(lineOf(file, "The mooring fee")).toMatch(/ The mooring fee is 365 for each boat\.$/u);
    });
});

describe("a comment in ao's older words, under the reviewer's own name and with no key", () => {
  for (const [form, name] of FORMS)
    it(`is theirs: no note, and its line turned into "pending" is refused, read whole (${form})`, async () => {
      const file = olderForm(name);
      expect((await runAo(["open", file], {})).exit).toBe(0);
      const line = `  ↳ comment #1 by ${name} on "340": Replace "340" with "365"`;
      expect(bodyLines(file).filter((l) => /^\s*↳/u.test(l))).toEqual([line]);
      turn(file, (l) => l === line, "comment", "pending");
      const before = mainXml(file);
      const s = await runAo(["save", file], {});
      expect(s.exit, s.text).toBe(1);
      expect(s.text).toContain('the comment "Replace "340" with "365"" does not say a change ao set aside');
      expect(mainXml(file)).toBe(before);
      expect(authored(file)).toEqual([]);
      expect(comments(file).map((c) => c.replace(/&quot;/gu, '"').replace(/&apos;/gu, "'").replace(/&amp;/gu, "&"))).toEqual([
        `${name} 2025-04-17T06:12:00Z: Replace "340" with "365"`,
      ]);
    });
});

describe("the side of a clash that ao bring set aside, its reviewer's name holding brackets", () => {
  it("comes back under their name and date, the other side rejected", async () => {
    const [kept, aside] = ["Callant: Merrin Tox", "Kenver O'Dowd (Wharfage)"];
    const later = "2025-05-02T15:40:00Z";
    const file = wordFile("Dues.docx", [p(r("The mooring fee is 340 for each boat.")), SLIP].join(""));
    const mine = wordFile("Dues (mine).docx", [fee(kept), SLIP].join(""));
    const other = p(r("The mooring fee is "), del(21, by(aside, later), "340 for"), ins(22, by(aside, later), "365 from"), r(" each boat."));
    const theirsCopy = wordFile("Dues (theirs).docx", [other, SLIP].join(""));
    expect((await runAo(["bring", file, mine, theirsCopy], {})).exit).toBe(0);
    const line = asideLine(file, aside);
    const clash = `This clashes with ${kept}'s change of the same words.`;
    expect(line.endsWith(`: ${aside} suggested: replace "340 for" with "365 from". ${clash}`), line).toBe(true);
    turn(file, (l) => l === line, "comment", "pending");
    await saved(file, []);
    expect(authored(file)).toEqual([`del ${aside} ${later} "340 for"`, `ins ${aside} ${later} "365 from"`]);
  });
});
