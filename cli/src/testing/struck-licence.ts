// A licence saved with changes tracked: sixteen comments in one save, three of them on words the save deletes. Their
// ranges take in a kept word beside the deleted words, since Word shows no comment on deleted words alone.
import { expect } from "vitest";
import { runAo } from "../cli.ts";
import { editBody } from "./files.ts";
import { wordFile } from "./word.ts";

const p = (t: string): string => `<w:p><w:r><w:t xml:space="preserve">${t}</w:t></w:r></w:p>`;
const LICENCE = [
  "Saltby kiosk licence",
  "1. The Pier Board lets the kiosk on the east quay to the Licensee.",
  "2. The licence runs for three years from 1 March.",
  "3. The Licensee opens the kiosk from eight until six each day.",
  "4. The fee is 900 pounds a quarter, paid in advance.",
  "5. The Pier Board repairs the roof and the outside walls.",
  "6. The Licensee keeps the inside clean and tidy.",
  "7. Signs need the written consent of the Pier Board.",
  "8. No hot food is cooked on the quay. The barbecue permit of the cafe is not affected by this clause.",
  "Late fees run at four percent a year. Either party may end this licence on three months' notice.",
  "9. The Pier Board may enter the kiosk with a day's notice.",
].map(p);

/** Twelve comments on kept words, two on each of the first six clauses, and one after the deletions. */
const KEPT: readonly (readonly [string, string, string])[] = [
  ["1. The Pier Board", "east quay", "Name the berth."],
  ["1. The Pier Board", "the Licensee", "Defined below."],
  ["2. The licence", "three years", "Five were asked for."],
  ["2. The licence", "1 March", "Or the season's start?"],
  ["3. The Licensee", "from eight until six", "Winter hours shorter."],
  ["3. The Licensee", "each day", "Closed on two holidays."],
  ["4. The fee", "900 pounds", "Up from 850."],
  ["4. The fee", "paid in advance", "Monthly was offered."],
  ["5. The Pier Board", "the roof", "Gutters too?"],
  ["5. The Pier Board", "the outside walls", "Paint included."],
  ["6. The Licensee", "clean and tidy", "A standard to name."],
  ["6. The Licensee", "the inside", "Store room too."],
  ["9. The Pier Board", "a day's notice", "Two days asked."],
];

export interface Struck {
  /** The line's words, the words the save deletes, the quote, the comment, and the kept word Word draws it by. */
  readonly owner: string;
  readonly cut: string;
  readonly quote: string;
  readonly text: string;
  readonly kept: string;
}
export const STRUCK: readonly Struck[] = [
  {
    owner: "7. Signs",
    cut: "written ",
    quote: "written",
    text: "Consent by email is enough.",
    kept: "the",
  },
  {
    owner: "8. No hot food",
    cut: " The barbecue permit of the cafe is not affected by this clause.",
    quote: "The barbecue permit of the cafe is not affected by this clause.",
    text: "The cafe permit is now under clause 8 itself.",
    kept: "quay.",
  },
  {
    owner: "Late fees run",
    cut: "Late fees run at four percent a year. ",
    quote: "Late fees run at four percent a year.",
    text: "No late fees now.",
    kept: "Either",
  },
];

export const isUnder = (l: string): boolean => /^\s*↳ /u.test(l);

/** The licence after one tracked save that deletes the three passages and writes all sixteen comments. */
export async function savedLicence(): Promise<{ readonly file: string; readonly receipt: string }> {
  const file = wordFile("Saltby kiosk licence.docx", LICENCE.join(""));
  expect((await runAo(["open", file, "--track"], {})).exit).toBe(0);
  editBody(file, (ls) =>
    ls.flatMap((l) => {
      if (isUnder(l)) return [l];
      const kept = KEPT.filter(([owner]) => l.includes(owner)).map(
        ([, quote, text]) => `  ↳ comment on "${quote}": ${text}`,
      );
      const struck = STRUCK.filter((s) => l.includes(s.owner));
      const now = struck.reduce((x, s) => x.replace(s.cut, ""), l);
      return [now, ...kept, ...struck.map((s) => `  ↳ comment on "${s.quote}": ${s.text}`)];
    }),
  );
  const out = await runAo(["save", file, "--track"], {});
  expect(out.exit, out.text).toBe(0);
  return { file, receipt: out.text };
}
