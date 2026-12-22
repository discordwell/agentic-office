// ao bring where two reviewers change the same words: neither change is lost. Words one types inside a sentence the
// other deletes are both tracked, the insertion inside the deletion, so that accepting one and rejecting the other
// gives either reviewer's words, whichever copy is named first; two deletions of overlapping words cannot both be
// tracked, so the second is set aside in a comment under the session's author, on the words both change, naming that
// reviewer and saying what they changed.
import { afterEach, describe, expect, it } from "vitest";
import { runAo } from "./cli.ts";
import { bodyLines, editBody, removeCopies } from "./testing/files.ts";
import {
  between,
  caspian,
  comments,
  elowen,
  lineOf,
  marks,
  pondRules,
  undated,
  wenna,
} from "./testing/pond.ts";

afterEach(removeCopies);

describe("ao bring, where two reviewers change the same words", () => {
  it("writes the second of two overlapping replacements as its reviewer's comment, saying the change", async () => {
    const file = pondRules("Pond rules.docx");
    const said = await runAo(["bring", file, wenna(), caspian()], {});
    expect(said.exit, said.text).toBe(0);
    const pond = between(file, "The pond holds", "litres of water");
    expect(marks(pond)).toEqual([
      'del Wenna Polglaze 2026-12-01T09:00:00Z "4,000"',
      'ins Wenna Polglaze 2026-12-01T09:00:00Z "4,500"',
    ]);
    expect(undated(file)).toEqual([
      'Agent: Caspian Threlfall suggested: replace "about 4,000" with "nearly 5,000". This clashes with Wenna Polglaze\'s change of the same words.',
    ]);
    // The comment sits on the words both change: from "about" through Wenna's insertion.
    expect(pond).toMatch(
      /<w:commentRangeStart w:id="(\d+)"\/>[\s\S]*about [\s\S]*4,500[\s\S]*<w:commentRangeEnd w:id="\1"\/>/u,
    );
    expect(said.text).toContain(
      "Wenna Polglaze's is pending; Caspian Threlfall's is set aside in a comment on those words that names them and says the change, as a word holds one deletion",
    );
    expect(bodyLines(file)).toEqual(
      expect.arrayContaining([
        expect.stringMatching(
          /^\s*↳ comment #\d+ by Agent on "[^"]*".*: Caspian Threlfall suggested: replace "about 4,000" with "nearly 5,000"\. This clashes with Wenna Polglaze's change of the same words\.$/u,
        ),
      ]),
    );
  });

  it("meets the file's own pending change as the same clash when a copy comes in a later bring", async () => {
    const file = pondRules("Pond rules.docx");
    expect((await runAo(["bring", file, wenna()], {})).exit).toBe(0);
    const later = await runAo(["bring", file, caspian()], {});
    expect(later.exit, later.text).toBe(0);
    expect(marks(between(file, "The pond holds", "litres of water"))).toEqual([
      'del Wenna Polglaze 2026-12-01T09:00:00Z "4,000"',
      'ins Wenna Polglaze 2026-12-01T09:00:00Z "4,500"',
    ]);
    const caspians = [
      'Agent: Caspian Threlfall suggested: replace "about 4,000" with "nearly 5,000". This clashes with Wenna Polglaze\'s change of the same words.',
    ];
    expect(undated(file)).toEqual(caspians);
    // The same copy again: the file holds that comment already.
    expect((await runAo(["bring", file, caspian()], {})).exit).toBe(0);
    expect(undated(file)).toEqual(caspians);
  });

  it("writes a deletion of words another replaces as its reviewer's comment", async () => {
    const file = pondRules("Pond rules.docx");
    const said = await runAo(["bring", file, caspian(), elowen()], {});
    expect(said.exit, said.text).toBe(0);
    expect(undated(file)).toEqual(['Agent: Elowen Carnsew suggested: delete "twice". This clashes with Caspian Threlfall\'s change of the same words.']);
    expect(marks(between(file, "Members feed", "a week in summer"))).toEqual([
      'del Caspian Threlfall 2026-12-02T10:30:00Z "twice"',
      'ins Caspian Threlfall 2026-12-02T10:30:00Z "three times"',
    ]);
  });

  it("writes a replacement of words another deleted first beside that deletion", async () => {
    const file = pondRules("Pond rules.docx");
    const said = await runAo(["bring", file, elowen(), caspian()], {});
    expect(said.exit, said.text).toBe(0);
    expect(comments(file)).toEqual([]);
    expect(marks(between(file, "Members feed", "a week in summer"))).toEqual([
      'del Elowen Carnsew 2026-12-03T14:15:00Z "twice"',
      'ins Caspian Threlfall 2026-12-02T10:30:00Z "three times"',
    ]);
    expect(said.text).toContain(
      'Elowen Carnsew deleted "twice" and Caspian Threlfall replaced it with "three times": the deletion is pending under Elowen Carnsew, the insertion beside it.',
    );
  });

  for (const order of ["typist first", "deleter first"] as const)
    it(`tracks words typed inside a sentence another deletes inside that deletion, ${order}`, async () => {
      const file = pondRules("Pond rules.docx");
      const copies = order === "typist first" ? [wenna(), caspian()] : [caspian(), wenna()];
      const said = await runAo(["bring", file, ...copies], {});
      expect(said.exit, said.text).toBe(0);
      const bench = marks(between(file, "The bench by", "Members feed"));
      expect(bench).toContain(
        'del Caspian Threlfall 2026-12-02T10:30:00Z "wedding " in ins Wenna Polglaze',
      );
      expect(bench).toContain('ins Wenna Polglaze 2026-12-01T09:00:00Z "wedding "');
      expect(said.text).toContain("both are pending, the words typed inside the deletion");
    });

  for (const keep of ["Wenna Polglaze", "Caspian Threlfall"] as const)
    it(`gives ${keep}'s bench sentence on accepting theirs and rejecting the other's`, async () => {
      const file = pondRules("Pond rules.docx");
      expect((await runAo(["bring", file, wenna(), caspian()], {})).exit).toBe(0);
      let under = false;
      editBody(file, (ls) =>
        ls.map((l) => {
          if (!/^\s*↳/u.test(l)) under = l.includes("The bench by the gate");
          if (!under || !l.includes("↳ pending ")) return l;
          return l.replace("↳ pending ", l.includes(`by ${keep},`) ? "↳ accept " : "↳ reject ");
        }),
      );
      const saved = await runAo(["save", file], {});
      expect(saved.exit, saved.text).toBe(0);
      expect(lineOf(file, "The bench by the gate")).toMatch(
        keep === "Wenna Polglaze"
          ? /The bench by the gate was carved from one oak\. It may have been a wedding gift\.$/u
          : /The bench by the gate was carved from one oak\.$/u,
      );
      expect(between(file, "The bench by", "Members feed")).not.toMatch(/<w:(ins|del) /u);
    });
});
