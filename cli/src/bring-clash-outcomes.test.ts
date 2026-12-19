// ao bring where reviewers' changes clash, in each form it writes one in: the receipt's line for the clash names one
// edit that takes one side and one that leaves neither pending, and following each gives the file it says. Setting a
// side aside leaves the others as they read, a replacement beside it whole under its own reviewer's name; taking a
// set-aside side later deletes the other set-aside sides of the same words, and the guide's line says both edits.
import { readFileSync } from "node:fs";
import { join } from "node:path";
import { afterEach, describe, expect, it } from "vitest";
import { runAo } from "./cli.ts";
import { bodyLines, editBody, removeCopies } from "./testing/files.ts";
import { del, ins, lineOf, marks, p, r, undated } from "./testing/pond.ts";
import { mainXml, wordFile } from "./testing/word.ts";

afterEach(removeCopies);

const MERRIN = 'w:author="Merrin Tolvane" w:date="2026-11-03T09:00:00Z"';
const HEDDA = 'w:author="Hedda Wrenfold" w:date="2026-11-04T10:00:00Z"';
const BRANNOC = 'w:author="Brannoc Lisk" w:date="2026-11-05T11:00:00Z"';

const LINES = {
  price: "Each lesson costs nine pence.",
  times: "Practice is held every second week.",
  ropes: "The ropes are kept in the tower.",
  leave: "Ringers leave by the side door after practice.",
  lock: "The hall is locked at ten.",
} as const;
type At = Partial<Record<keyof typeof LINES, string>>;
const rota = (name: string, at: At = {}): string =>
  wordFile(
    name,
    (Object.keys(LINES) as (keyof typeof LINES)[]).map((k) => at[k] ?? p(r(LINES[k]))).join(""),
  );

/** Copies in the order brought: Brannoc Lisk's first, then Merrin Tolvane's, then Hedda Wrenfold's. */
const copies = (): string[] => [
  rota("Belfry (Brannoc).docx", {
    times: p(r("Practice is held every "), del(11, BRANNOC, "second"), r(" week.")),
    ropes: p(r("The ropes are kept in the "), ins(12, BRANNOC, "west "), r("tower.")),
    leave: p(r("Ringers leave by the "), ins(13, BRANNOC, "narrow "), r("side door after practice.")),
    lock: p(r("The hall is locked at "), del(14, BRANNOC, "ten"), ins(15, BRANNOC, "half past ten"), r(".")),
  }),
  rota("Belfry (Merrin).docx", {
    price: p(r("Each lesson costs "), del(21, MERRIN, "nine"), ins(22, MERRIN, "eleven"), r(" pence.")),
    ropes: p(r("The ropes are kept in the "), ins(23, MERRIN, "old "), r("tower.")),
    leave: p(r("Ringers leave"), del(24, MERRIN, " by the side door"), r(" after practice.")),
  }),
  rota("Belfry (Hedda).docx", {
    price: p(r("Each lesson costs "), del(31, HEDDA, "nine"), ins(32, HEDDA, "twelve"), r(" pence.")),
    times: p(r("Practice is held every "), del(33, HEDDA, "second"), ins(34, HEDDA, "third"), r(" week.")),
    lock: p(r("The hall is locked "), del(35, HEDDA, "at ten"), ins(36, HEDDA, "by eleven"), r(".")),
  }),
];

/** The file, brought from the three copies, and the bring's receipt. */
async function brought(): Promise<{ file: string; said: string }> {
  const file = rota("Belfry.docx");
  const b = await runAo(["bring", file, ...copies()], {});
  expect(b.exit, b.text).toBe(0);
  return { file, said: b.text };
}

/** The ↳ lines under the paragraph that starts with `words` that `pick` takes, turned from `from` to `to`. */
function turnUnder(
  file: string,
  words: string,
  pick: (l: string) => boolean,
  from: string,
  to: string,
): void {
  let under = false;
  editBody(file, (ls) =>
    ls.flatMap((l) => {
      if (!/^\s*↳/u.test(l)) under = l.includes(words);
      if (!under || !/^\s*↳/u.test(l) || !pick(l)) return [l];
      return to === "" ? [] : [l.replace(`↳ ${from} `, `↳ ${to} `)];
    }),
  );
}
const all = (): boolean => true;
const by = (who: string) => (l: string) => l.includes(`by ${who},`) || l.includes(`${who} suggested`);
const inserted = (who: string) => (l: string) => l.includes(`insertion by ${who},`);

/** The paragraph's own markup in the main part. */
const para = (file: string, words: string): string => {
  const xml = mainXml(file);
  const at = xml.indexOf(words.slice(0, 12));
  return xml.slice(xml.lastIndexOf("<w:p>", at), xml.indexOf("</w:p>", at));
};

const NEITHER =
  'To leave neither pending, turn their ↳ lines\' "pending" into "comment" and save: each is then set aside in a comment that says it.';

async function saved(file: string): Promise<string> {
  const s = await runAo(["save", file], {});
  expect(s.exit, s.text).toBe(0);
  return s.text;
}

describe("a clash's receipt line names the edit for each outcome, and each does what it says", () => {
  it("two replacements side by side: neither pending, each in a comment that says it", async () => {
    const { file, said } = await brought();
    expect(said).toContain(
      `both insertions are pending side by side, the deletion under Merrin Tolvane. To take one, reject the other's insertion. ${NEITHER}`,
    );
    turnUnder(file, "Each lesson", all, "pending", "comment");
    expect(await saved(file)).toMatch(
      /^Saved Belfry\.docx: 2 pending changes set aside, each in a comment that says it:$/mu,
    );
    expect(lineOf(file, "Each lesson")).toMatch(/Each lesson costs nine pence\.$/u);
    expect(marks(para(file, LINES.price))).toEqual([]);
    expect(undated(file)).toEqual(
      expect.arrayContaining([
        'Agent: Merrin Tolvane suggested: replace "nine" with "eleven"',
        'Agent: Hedda Wrenfold suggested: replace "nine" with "twelve"',
      ]),
    );
  });

  it("two replacements side by side: one set aside leaves the other's whole, under its own name", async () => {
    const { file } = await brought();
    turnUnder(file, "Each lesson", by("Merrin Tolvane"), "pending", "comment");
    await saved(file);
    expect(lineOf(file, "Each lesson")).toMatch(/Each lesson costs twelve pence\.$/u);
    expect(marks(para(file, LINES.price))).toEqual([
      'del Hedda Wrenfold 2026-11-04T10:00:00Z "nine"',
      'ins Hedda Wrenfold 2026-11-04T10:00:00Z "twelve"',
    ]);
    expect(undated(file)).toContain('Agent: Merrin Tolvane suggested: replace "nine" with "eleven"');
  });

  it("two replacements side by side: the other's insertion rejected takes one", async () => {
    const { file } = await brought();
    turnUnder(file, "Each lesson", inserted("Hedda Wrenfold"), "pending", "reject");
    await saved(file);
    expect(lineOf(file, "Each lesson")).toMatch(/Each lesson costs eleven pence\.$/u);
    expect(marks(para(file, LINES.price))).toEqual([
      'del Merrin Tolvane 2026-11-03T09:00:00Z "nine"',
      'ins Merrin Tolvane 2026-11-03T09:00:00Z "eleven"',
    ]);
  });

  it("a deletion and another's replacement of the same words: each edit it names", async () => {
    const { file, said } = await brought();
    expect(said).toContain(
      `the deletion is pending under Brannoc Lisk, the insertion beside it. To take Brannoc Lisk's, reject Hedda Wrenfold's insertion; the two together are Hedda Wrenfold's replacement. ${NEITHER}`,
    );
    turnUnder(file, "Practice is", all, "pending", "comment");
    await saved(file);
    expect(lineOf(file, "Practice is")).toMatch(/Practice is held every second week\.$/u);
    expect(marks(para(file, LINES.times))).toEqual([]);
    expect(undated(file)).toEqual(
      expect.arrayContaining([
        'Agent: Brannoc Lisk suggested: delete "second"',
        'Agent: Hedda Wrenfold suggested: replace "second" with "third"',
      ]),
    );
  });

  it("two insertions at one place: neither pending, each in a comment that says it", async () => {
    const { file, said } = await brought();
    expect(said).toContain(
      `typed "west " and Merrin Tolvane typed "old " at one place: both are pending side by side. To take one, reject the other. ${NEITHER}`,
    );
    turnUnder(file, "The ropes", all, "pending", "comment");
    await saved(file);
    expect(lineOf(file, "The ropes")).toMatch(/The ropes are kept in the tower\.$/u);
    expect(marks(para(file, LINES.ropes))).toEqual([]);
    expect(undated(file)).toEqual(
      expect.arrayContaining([
        'Agent: Brannoc Lisk suggested: insert "west " after "the "',
        'Agent: Merrin Tolvane suggested: insert "old " after "the "',
      ]),
    );
  });

  it("words typed inside another's deletion: neither pending, each in a comment that says it", async () => {
    const { file, said } = await brought();
    expect(said).toContain(
      `both are pending, the words typed inside the deletion. To take one, reject the other's ↳ lines. ${NEITHER}`,
    );
    turnUnder(file, "Ringers leave", all, "pending", "comment");
    await saved(file);
    expect(lineOf(file, "Ringers leave")).toMatch(/Ringers leave by the side door after practice\.$/u);
    expect(marks(para(file, LINES.leave))).toEqual([]);
    expect(undated(file)).toEqual(
      expect.arrayContaining([
        'Agent: Merrin Tolvane suggested: delete " by the side door"',
        'Agent: Brannoc Lisk suggested: insert "narrow " after "the "',
      ]),
    );
  });

  it("one side pending and one a comment: the comment line deleted takes the pending side alone", async () => {
    const { file, said } = await brought();
    expect(said).toContain(
      "To take Brannoc Lisk's alone, delete that ↳ comment line. To leave neither pending, turn Brannoc Lisk's ↳ line's \"pending\" into \"comment\" and save.",
    );
    turnUnder(file, "The hall is", (l) => l.includes("Hedda Wrenfold suggested"), "comment", "");
    await saved(file);
    expect(undated(file).filter((c) => c.includes("Hedda Wrenfold"))).toEqual([]);
    expect(marks(para(file, LINES.lock))).toEqual([
      'del Brannoc Lisk 2026-11-05T11:00:00Z "ten"',
      'ins Brannoc Lisk 2026-11-05T11:00:00Z "half past ten"',
    ]);
  });
});

describe("a set-aside side taken later", () => {
  it("deletes the other sides set aside on the same words, and says so", async () => {
    const { file } = await brought();
    turnUnder(file, "Each lesson", all, "pending", "comment");
    await saved(file);
    turnUnder(file, "Each lesson", by("Hedda Wrenfold"), "comment", "pending");
    const took = await saved(file);
    expect(took).toContain(
      'Deleted, as it says a change of the same words: the comment that reads Merrin Tolvane suggested: replace "nine" with "eleven".',
    );
    expect(lineOf(file, "Each lesson")).toMatch(/Each lesson costs twelve pence\.$/u);
    expect(marks(para(file, LINES.price))).toEqual([
      'del Hedda Wrenfold 2026-11-04T10:00:00Z "nine"',
      'ins Hedda Wrenfold 2026-11-04T10:00:00Z "twelve"',
    ]);
    expect(undated(file).filter((c) => c.includes("nine"))).toEqual([]);
  });

  it("is refused with another side of the same words in one save, the line named", async () => {
    const { file } = await brought();
    turnUnder(file, "Each lesson", all, "pending", "comment");
    await saved(file);
    turnUnder(file, "Each lesson", all, "comment", "pending");
    const both = await runAo(["save", file], {});
    expect(both.exit).not.toBe(0);
    expect(both.text).toMatch(
      /Not saved: body\.md line \d+: the comment "Hedda Wrenfold suggested: .+" says a change of the same words as Merrin Tolvane's, which this save takes: turn only one of them into "pending"/u,
    );
  });
});

it("the guide's line says the edit that takes a clash's side and the one that leaves neither", async () => {
  const { file } = await brought();
  const guide = readFileSync(join(`${file}.ao`, "README.md"), "utf8");
  expect(guide).toContain(
    'To take a clash\'s side, turn its ↳ "comment" into "pending" or the others\' "pending" into "comment"; for neither, all sides\' "pending" into "comment".',
  );
  // The ↳ lines it names are the folder's: a side set aside in a comment, and the others' pending lines.
  const under = bodyLines(file).filter((l) => /^\s*↳/u.test(l));
  expect(under.filter((l) => / suggested: /u.test(l) && l.includes('↳ comment #'))).not.toEqual([]);
  expect(under.filter((l) => /↳ pending (deletion|insertion) by /u.test(l))).not.toEqual([]);
});
