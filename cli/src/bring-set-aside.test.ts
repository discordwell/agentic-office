// A change set aside as a comment, by ao bring on a clash or by a save that turns another author's pending change into
// a comment, is written under the session's author ("Agent" unless --author names one) and dated as the save, its
// words naming the reviewer and the change, so that no reader takes the comment for words the reviewer wrote. Turning
// it back into the change gives that change under the reviewer's own name and own date. A comment in ao's older words,
// under the reviewer's own name with no key, is theirs, as a person writes the same, and does not turn.
import { afterEach, describe, expect, it, vi } from "vitest";
import { runAo } from "./cli.ts";
import { bodyLines, removeCopies } from "./testing/files.ts";
import {
  between,
  caspian,
  comments,
  marks,
  p,
  pondRules,
  r,
  turn,
  wenna,
} from "./testing/pond.ts";
import { mainXml, withComments, wordFile } from "./testing/word.ts";

afterEach(() => {
  vi.unstubAllEnvs();
  removeCopies();
});

const SAVED = "2026-01-01T00:00:00Z";
const ours = (author: string) => (l: string) =>
  new RegExp(`↳ comment #\\d+ by ${author} `, "u").test(l);

describe("a change set aside in a comment", () => {
  it("is a comment under Agent from ao bring, dated as the bring, naming the reviewer; turned back, his change under his own date", async () => {
    vi.stubEnv("SOURCE_DATE_EPOCH", "1767225600");
    const file = pondRules("Pond rules.docx");
    const brought = await runAo(["bring", file, wenna(), caspian()], {});
    expect(brought.exit, brought.text).toBe(0);
    expect(comments(file)).toEqual([
      `Agent ${SAVED}: Caspian Threlfall suggested: replace "about 4,000" with "nearly 5,000". This clashes with Wenna Polglaze's change of the same words.`,
    ]);
    expect(bodyLines(file)).toContainEqual(
      expect.stringMatching(
        /^ {2}↳ comment #1 by Agent on "about 4,500".*: Caspian Threlfall suggested: replace "about 4,000" with "nearly 5,000"\. This clashes with Wenna Polglaze's change of the same words\.$/u,
      ),
    );
    turn(file, ours("Agent"), "comment", "pending");
    const back = await runAo(["save", file], {});
    expect(back.exit, back.text).toBe(0);
    expect(marks(between(file, "The pond holds", "litres of water"))).toEqual([
      'del Caspian Threlfall 2026-12-02T10:30:00Z "about 4,000"',
      'ins Caspian Threlfall 2026-12-02T10:30:00Z "nearly 5,000"',
    ]);
    expect(comments(file)).toEqual([]);
  });

  it("is under the author the folder was opened with, or that the bring names", async () => {
    vi.stubEnv("SOURCE_DATE_EPOCH", "1767225600");
    const file = pondRules("Pond rules.docx");
    expect((await runAo(["open", file, "--author", "Pedrek Angove"], {})).exit).toBe(0);
    expect((await runAo(["bring", file, wenna(), caspian()], {})).exit).toBe(0);
    expect(comments(file)).toEqual([
      `Pedrek Angove ${SAVED}: Caspian Threlfall suggested: replace "about 4,000" with "nearly 5,000". This clashes with Wenna Polglaze's change of the same words.`,
    ]);
    const other = pondRules("Pond rules 2.docx");
    const named = await runAo(["bring", other, wenna(), caspian(), "--author", "Loveday Sleeman"], {});
    expect(named.exit, named.text).toBe(0);
    expect(comments(other)).toEqual([
      `Loveday Sleeman ${SAVED}: Caspian Threlfall suggested: replace "about 4,000" with "nearly 5,000". This clashes with Wenna Polglaze's change of the same words.`,
    ]);
  });

  it("is a comment under the save's author from a save that turns her pending changes, and turned back, her changes under her own date", async () => {
    vi.stubEnv("SOURCE_DATE_EPOCH", "1767225600");
    const file = pondRules("Pond rules.docx");
    expect((await runAo(["bring", file, wenna()], {})).exit).toBe(0);
    // Of her replacement, the deletion's line alone: the insertion goes with it.
    turn(
      file,
      (l) => /↳ pending (deletion|insertion) by Wenna Polglaze, [^:]*: "(4,000| only|wedding )"$/u.test(l),
      "pending",
      "comment",
    );
    const saved = await runAo(["save", file, "--author", "Pedrek Angove"], {});
    expect(saved.exit, saved.text).toBe(0);
    expect(comments(file).sort()).toEqual([
      `Pedrek Angove ${SAVED}: Wenna Polglaze suggested: delete " only"`,
      `Pedrek Angove ${SAVED}: Wenna Polglaze suggested: insert "wedding " after "a "`,
      `Pedrek Angove ${SAVED}: Wenna Polglaze suggested: replace "4,000" with "4,500"`,
    ]);
    expect(marks(mainXml(file))).toEqual([]);
    expect(saved.text).toContain(
      'Wenna Polglaze\'s pending replacement is now a comment under Pedrek Angove: Wenna Polglaze suggested: replace "4,000" with "4,500".',
    );
    turn(file, ours("Pedrek Angove"), "comment", "pending");
    const back = await runAo(["save", file], {});
    expect(back.exit, back.text).toBe(0);
    expect(marks(mainXml(file))).toEqual([
      'del Wenna Polglaze 2026-12-01T09:00:00Z "4,000"',
      'ins Wenna Polglaze 2026-12-01T09:00:00Z "4,500"',
      'ins Wenna Polglaze 2026-12-01T09:00:00Z "wedding "',
      'del Wenna Polglaze 2026-12-01T09:00:00Z " only"',
    ]);
    expect(comments(file)).toEqual([]);
  });

  it("in the older words, under the reviewer's own name and date with no key, is theirs and does not turn into a change", async () => {
    const JORY = 'w:author="Jory Tremayne" w:date="2026-11-20T08:00:00Z"';
    const file = wordFile(
      "Slipway.docx",
      p(
        r("The boathouse opens at "),
        '<w:commentRangeStart w:id="5"/>',
        r("nine"),
        '<w:commentRangeEnd w:id="5"/><w:r><w:commentReference w:id="5"/></w:r>',
        r(" each day."),
      ),
    );
    withComments(
      file,
      `<w:comment w:id="5" ${JORY} w:initials="JT"><w:p><w:r><w:t>Replace "nine" with "ten"</w:t></w:r></w:p></w:comment>`,
    );
    expect((await runAo(["open", file], {})).exit).toBe(0);
    turn(file, ours("Jory Tremayne"), "comment", "pending");
    const back = await runAo(["save", file], {});
    expect(back.exit, back.text).toBe(1);
    expect(back.text).toContain("does not say a change ao set aside");
    expect(marks(mainXml(file))).toEqual([]);
    expect(comments(file)).toEqual(['Jory Tremayne 2026-11-20T08:00:00Z: Replace "nine" with "ten"']);
  });
});
