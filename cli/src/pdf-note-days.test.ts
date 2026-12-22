// A comment's line in notes.md says the day the file holds for it, as far as the file holds one: no zeros where a program
// wrote no date, no month or day where it wrote none, and the day it wrote after the person's name as the note's day.
import { appendFileSync } from "node:fs";
import { join } from "node:path";
import { afterEach, expect, it } from "vitest";
import { runAo } from "./cli.ts";
import { besides, folderLines, removeFolders, textPdf } from "./testing/page-files.ts";

afterEach(removeFolders);

/** The page's comments, each by its /T, /M and words; the first is object 6. */
const commented = (notes: readonly (readonly [string, string | null, string])[]): Uint8Array =>
  textPdf(
    [{ lines: ["Supply of roof slates"], keys: ` /Annots [${notes.map((_, i) => `${6 + i} 0 R`).join(" ")}]` }],
    "",
    notes.map(
      ([by, at, words], i) =>
        `<< /Type /Annot /Subtype /Text /Rect [500 ${600 - 40 * i} 520 ${620 - 40 * i}] /T (${by}) /Contents (${words})${at === null ? "" : ` /M (${at})`} >>`,
    ),
  );

async function opened(notes: Parameters<typeof commented>[0]): Promise<{ readonly file: string; readonly signed: string[] }> {
  const file = besides({ "slates.pdf": commented(notes) })["slates.pdf"] ?? "";
  expect((await runAo(["open", file], {})).exit).toBe(0);
  const lines = folderLines(file, "notes.md").filter((l) => l.startsWith("{"));
  return { file, signed: lines.map((l) => /, (by .*) \(read only\): /u.exec(l)?.[1] ?? l) };
}

it.each([
  ["a day after the name and a date of zeros", "Wilmot Ashe, 09/10/26, ", "D:00000000000000", "by Wilmot Ashe, 09/10/26"],
  ["a date of zeros", "Wilmot Ashe", "D:00000000000000", "by Wilmot Ashe"],
  ["an empty date", "Wilmot Ashe", "", "by Wilmot Ashe"],
  ["a month", "Wilmot Ashe", "D:202609", "by Wilmot Ashe, 2026-09"],
  ["a day typed with a comma after it", "Wilmot Ashe", "9/10/26, ", "by Wilmot Ashe, 9/10/26"],
  ["a date with its signs", "Wilmot Ashe", "2026-09-10T09:30:00Z", "by Wilmot Ashe, 2026-09-10"],
  ["a whole date", "Wilmot Ashe", "D:20260910093000Z", "by Wilmot Ashe, 2026-09-10"],
  ["none", "Wilmot Ashe", null, "by Wilmot Ashe"],
])("says no more than the file: %s", async (_, by, at, line) => {
  expect((await opened([[by, at, "Which three?"]])).signed).toEqual([line]);
});

it("takes out all of a person's comments, the day after their name or not", async () => {
  const { file } = await opened([
    ["Wilmot Ashe, 09/10/26, ", "D:00000000000000", "Which three?"],
    ["Wilmot Ashe", "D:20260910093000Z", "Two are enough."],
  ]);
  appendFileSync(join(`${file}.ao`, "notes.md"), '\nremove notes by "Wilmot Ashe"\n');
  expect((await runAo(["save", file], {})).exit).toBe(0);
  expect(folderLines(file, "notes.md").filter((l) => l.startsWith("{"))).toEqual([]);
});
