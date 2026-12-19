// Reviewers whose display names hold brackets, a colon, quote marks or an apostrophe, and a mooring fee one of them
// changed, for the tests of a change set aside in a comment whose ↳ line prints such a name.
import { expect } from "vitest";
import { runAo } from "../cli.ts";
import { bodyLines } from "./files.ts";
import { del, ins, marks, p, r, turn } from "./pond.ts";
import { mainXml, withComments, wordFile } from "./word.ts";

export const FORMS: readonly (readonly [string, string])[] = [
  ["brackets", "Brannoc Udy (Kelpwork)"],
  ["nested brackets", "Iselt Varrow (Brine (Hulks))"],
  ["two brackets", "Iselt Varrow (Brine) (Hulks)"],
  ["a colon", "Callant: Merrin Tox"],
  ["straight quotes", 'Dorcas "Dot" Prideaux'],
  ["curly quotes", "Dorcas \u201cDot\u201d Prideaux"],
  ["an apostrophe", "Kenver O'Dowd (Wharfage)"],
];
export const DATE = "2025-04-17T06:12:00Z";
export const DAY = "2025-04-17";
export const SLIP: string = p(r("The slipway closes at dusk."));

const attr = (s: string): string => s.replace(/&/gu, "&amp;").replace(/"/gu, "&quot;");
export const by = (name: string, date: string = DATE): string => `w:author="${attr(name)}" w:date="${date}"`;
export const fee = (name: string): string =>
  p(r("The mooring fee is "), del(11, by(name), "340"), ins(12, by(name), "365"), r(" for each boat."));

/** Each tracked change of the file: kind, author, date and words, the author read as the file holds it. */
export const authored = (file: string): string[] =>
  marks(mainXml(file)).map((m) => m.replace(/&quot;/gu, '"').replace(/&apos;/gu, "'").replace(/&amp;/gu, "&"));
/** `name`'s replacement of "340" by "365", under their name and `date`. */
export const theirs = (name: string, date: string = DATE): string[] => [
  `del ${name} ${date} "340"`,
  `ins ${name} ${date} "365"`,
];

export async function saved(file: string, flags: readonly string[]): Promise<string> {
  const s = await runAo(["save", file, ...flags], {});
  expect(s.exit, s.text).toBe(0);
  return s.text;
}

/** The file with `name`'s replacement in the fee's line set aside in a comment, by the deletion's line turned. */
export async function setAside(name: string, flags: readonly string[] = []): Promise<string> {
  const file = wordFile("Dues.docx", [fee(name), SLIP].join(""));
  expect((await runAo(["open", file, ...flags], {})).exit).toBe(0);
  turn(file, (l) => l.includes(`↳ pending deletion by ${name}, `), "pending", "comment");
  await saved(file, flags);
  return file;
}

/** The file with `name`'s own comment on "340" in the older form of a set-aside change: `Replace "340" with "365"`. */
export function olderForm(name: string): string {
  const range = ['<w:commentRangeStart w:id="0"/>', r("340"), '<w:commentRangeEnd w:id="0"/>'];
  const ref = '<w:r><w:commentReference w:id="0"/></w:r>';
  const fee = p(r("The mooring fee is "), ...range, ref, r(" for each boat."));
  const file = wordFile("Dues.docx", [fee, SLIP].join(""));
  withComments(
    file,
    `<w:comment w:id="0" ${by(name)} w:initials="KU"><w:p><w:r><w:t xml:space="preserve">Replace "340" with "365"</w:t></w:r></w:p></w:comment>`,
  );
  return file;
}

/** The ↳ comment line that says `name`'s change. */
export const asideLine = (file: string, name: string): string =>
  bodyLines(file).find((l) => /^\s*↳ comment #/u.test(l) && l.includes(`${name}'s change)`)) ?? "";

/** The note after a set-aside change's quote, naming whose it is. */
export const NOTE = (name: string): string => `(turn "comment" into "pending" to make it ${name}'s change)`;
