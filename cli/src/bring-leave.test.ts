// A clash left for the person to decide: turning another author's pending change's ↳ line from "pending" into
// "comment" rejects the change and sets it aside in a comment under the session's author on the words in question,
// naming them and saying the change as ao bring writes a clash's other side; turning that comment's "comment" back
// into "pending" gives their change again. A deletion and the insertion beside it are one change, either line naming both. More than
// one change goes in one save; beside other edits, the turned line is held. The bring's receipt and the guide say it.
import { readFileSync } from "node:fs";
import { join } from "node:path";
import { afterEach, describe, expect, it } from "vitest";
import { runAo } from "./cli.ts";
import { bodyLines, editBody, removeCopies } from "./testing/files.ts";
import {
  between,
  caspian,
  comments,
  del,
  ins,
  lineOf,
  marks,
  p,
  pondRules,
  r,
  turn,
  undated,
  wenna,
} from "./testing/pond.ts";
import { mainXml, wordFile } from "./testing/word.ts";

afterEach(removeCopies);

const WENNA = "Wenna Polglaze 2026-12-01T09:00:00Z";
const wennas =
  (words: string) =>
  (l: string): boolean =>
    new RegExp(`↳ pending (deletion|insertion) by Wenna Polglaze, [^:]*: "${words}"$`, "u").test(l);
const hers = (l: string): boolean => /↳ comment #\d+ by Agent .*: Wenna Polglaze suggested: /u.test(l);

describe("another author's pending change turned into a comment", () => {
  it("is rejected and set aside in a comment saying it; turned back, their change again", async () => {
    const file = pondRules("Pond rules.docx");
    const brought = await runAo(["bring", file, wenna(), caspian()], {});
    expect(brought.exit, brought.text).toBe(0);
    // One line of a replacement is the whole replacement.
    turn(file, wennas("4,000"), "pending", "comment");
    const saved = await runAo(["save", file], {});
    expect(saved.exit, saved.text).toBe(0);
    expect(marks(between(file, "The pond holds", "litres of water"))).toEqual([]);
    expect(undated(file)).toContain('Agent: Wenna Polglaze suggested: replace "4,000" with "4,500"');
    expect(undated(file)).toContain(
      'Agent: Caspian Threlfall suggested: replace "about 4,000" with "nearly 5,000". This clashes with Wenna Polglaze\'s change of the same words.',
    );
    expect(lineOf(file, "The pond holds")).toMatch(
      /The pond holds about 4,000 litres of water\.$/u,
    );
    // Her other changes stay pending.
    expect(marks(mainXml(file))).toContain(`del ${WENNA} " only"`);
    turn(file, hers, "comment", "pending");
    const back = await runAo(["save", file], {});
    expect(back.exit, back.text).toBe(0);
    expect(marks(between(file, "The pond holds", "litres of water"))).toEqual([
      `del ${WENNA} "4,000"`,
      `ins ${WENNA} "4,500"`,
    ]);
    expect(undated(file)).not.toContain(
      'Agent: Wenna Polglaze suggested: replace "4,000" with "4,500"',
    );
  });

  it("takes more than one change in a save: a deletion alone and an insertion alone, said as Delete and Insert after", async () => {
    const file = pondRules("Pond rules.docx");
    expect((await runAo(["bring", file, wenna()], {})).exit).toBe(0);
    turn(file, (l) => wennas(" only")(l) || wennas("wedding ")(l), "pending", "comment");
    const saved = await runAo(["save", file], {});
    expect(saved.exit, saved.text).toBe(0);
    expect(undated(file)).toEqual(
      expect.arrayContaining([
        'Agent: Wenna Polglaze suggested: delete " only"',
        'Agent: Wenna Polglaze suggested: insert "wedding " after "a "',
      ]),
    );
    expect(marks(mainXml(file))).toEqual([`del ${WENNA} "4,000"`, `ins ${WENNA} "4,500"`]);
    turn(file, hers, "comment", "pending");
    expect((await runAo(["save", file], {})).exit).toBe(0);
    expect(marks(between(file, "The bench by the gate", "gift."))).toEqual([
      `ins ${WENNA} "wedding "`,
    ]);
    expect(marks(between(file, "The sluice", "warden."))).toEqual([`del ${WENNA} " only"`]);
  });

  it("in a table cell is set aside in a comment on the cell's words, and turned back, their change again", async () => {
    const ROSE = 'w:author="Rosenwyn Angwin" w:date="2026-12-04T11:00:00Z"';
    const cell = (para: string): string =>
      `<w:tc><w:tcPr><w:tcW w:w="3000" w:type="dxa"/></w:tcPr>${para}</w:tc>`;
    const row = (a: string, b: string): string => `<w:tr>${cell(p(r(a)))}${cell(b)}</w:tr>`;
    const table =
      '<w:tbl><w:tblPr><w:tblW w:w="6000" w:type="dxa"/></w:tblPr><w:tblGrid><w:gridCol w:w="3000"/><w:gridCol w:w="3000"/></w:tblGrid>' +
      row("Item", p(r("Price"))) +
      row("Fender", p(r("Each costs "), del(61, ROSE, "30"), ins(62, ROSE, "35"), r(" pounds"))) +
      row("Boat hook", p(r("Sold"), del(63, ROSE, " only"), r(" at the hut"))) +
      row("Bilge pump", p(r("Ask the "), ins(64, ROSE, "duty "), r("bosun"))) +
      "</w:tbl>";
    const file = wordFile("Chandlery.docx", `${p(r("Chandlery prices."))}${table}`);
    const ROSENWYN = "Rosenwyn Angwin 2026-12-04T11:00:00Z";
    const roses = (l: string): boolean =>
      /↳ pending (deletion|insertion) by Rosenwyn Angwin, [^:]*: "(30|duty | only)"$/u.test(l);
    expect((await runAo(["open", file], {})).exit).toBe(0);
    turn(file, roses, "pending", "comment");
    const saved = await runAo(["save", file], {});
    expect(saved.exit, saved.text).toBe(0);
    expect({ marks: marks(mainXml(file)), comments: undated(file).sort() }).toEqual({
      marks: [],
      comments: [
        'Agent: Rosenwyn Angwin suggested: delete " only"',
        'Agent: Rosenwyn Angwin suggested: insert "duty " after "the "',
        'Agent: Rosenwyn Angwin suggested: replace "30" with "35"',
      ],
    });
    expect(lineOf(file, "Fender")).toMatch(/\| Fender \| Each costs 30 pounds \|$/u);
    expect(bodyLines(file)).toContainEqual(
      expect.stringMatching(
        /^ {2}↳ comment #1 by Agent on "30".*: Rosenwyn Angwin suggested: replace "30" with "35"$/u,
      ),
    );
    turn(file, (l) => /↳ comment #\d+ by Agent /u.test(l), "comment", "pending");
    const back = await runAo(["save", file], {});
    expect(back.exit, back.text).toBe(0);
    expect({ marks: marks(mainXml(file)), comments: comments(file) }).toEqual({
      marks: [
        `del ${ROSENWYN} "30"`,
        `ins ${ROSENWYN} "35"`,
        `del ${ROSENWYN} " only"`,
        `ins ${ROSENWYN} "duty "`,
      ],
      comments: [],
    });
  });

  it("beside another edit is held, and the other edit saved", async () => {
    const file = pondRules("Pond rules.docx");
    expect((await runAo(["bring", file, wenna()], {})).exit).toBe(0);
    turn(file, wennas(" only"), "pending", "comment");
    editBody(file, (ls) =>
      ls.map((l) => l.replace("on the last Saturday", "on the first Saturday")),
    );
    const saved = await runAo(["save", file], {});
    expect(saved.text).toContain(
      "A pending change set aside in a comment is saved on its own",
    );
    expect(lineOf(file, "Volunteers meet")).toMatch(/on the first Saturday\.$/u);
    expect(marks(between(file, "The sluice", "warden."))).toEqual([`del ${WENNA} " only"`]);
  });
});

describe("a clash's receipt and the guide", () => {
  it("say how to leave neither side pending, as well as how to take the comment's side", async () => {
    const file = pondRules("Pond rules.docx");
    const brought = await runAo(["bring", file, wenna(), caspian()], {});
    expect(brought.text).toContain(
      'To leave neither pending, turn Wenna Polglaze\'s ↳ line\'s "pending" into "comment" and save.',
    );
    const guide = readFileSync(join(`${file}.ao`, "README.md"), "utf8");
    expect(guide).toMatch(
      /To take a clash's side, turn its ↳ "comment" into "pending" or the others' "pending" into "comment"; for neither, all sides' "pending" into "comment"\./u,
    );
  });
});
