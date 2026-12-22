// A PDF past what ao opens, 150 MB or 3,000 pages: one made of other files' pages is what was asked for, so it is written
// and the receipt says ao has not seen it; a page list that would make the file one is not saved; and a file that does
// not open says why in plain words and leaves no folder.
import { appendFileSync, existsSync, readFileSync, truncateSync, writeFileSync } from "node:fs";
import { dirname, join } from "node:path";
import { afterEach, expect, it } from "vitest";
import { runAo } from "./cli.ts";
import { besides, removeFolders, textPdf } from "./testing/page-files.ts";

afterEach(removeFolders);

/** 1,600 pages of one line each, so two such files are past 3,000. */
const plots = (field: string): Uint8Array =>
  textPdf(Array.from({ length: 1600 }, (_, k) => ({ lines: [`${field} plot ${k + 1}`] })));

it("writes a joined PDF past what it opens, and says it has neither drawn it nor read it back", async () => {
  const f = besides({ "north.pdf": plots("North"), "south.pdf": plots("South") });
  const [north = "", south = ""] = Object.values(f);
  const made = join(dirname(north), "survey.pdf");
  const said = await runAo(["new", made, "--from", north, south], {});
  expect(said.exit).toBe(0);
  expect(said.text).toContain("survey.pdf: 3200 pages.");
  expect(said.text).toContain(
    "survey.pdf is written whole, but ao cannot open it: it has 3200 pages, and ao opens a PDF of up to 3000 pages. It has no folder, and ao has not drawn it or read it back",
  );
  expect(existsSync(`${made}.ao`)).toBe(false);
  expect(readFileSync(made, "latin1")).toMatch(/\/Count 3200\b/u);

  await runAo(["open", north], {});
  const was = readFileSync(north);
  appendFileSync(join(`${north}.ao`, "page-order.md"), 'all of "south.pdf"\n');
  const saved = await runAo(["save", north], {});
  expect(saved.exit).toBe(1);
  expect(saved.text).toContain("Not saved: the file with these pages would be too large: it has 3200 pages, and ao opens a PDF of up to 3000 pages");
  expect(readFileSync(north).equals(was)).toBe(true);
}, 60_000);

it("says in plain words why a file does not open, and leaves no folder of it", async () => {
  const f = besides({ "survey.pdf": textPdf([{ lines: ["North plot"] }]), "letter.pdf": new Uint8Array() });
  const [survey = "", letter = ""] = Object.values(f);
  truncateSync(survey, 150_000_001);
  writeFileSync(letter, "Dear neighbour,\n");
  const why = [
    [survey, "survey.pdf cannot be opened: the file is too large: it is 150.1 MB, and ao opens a PDF of up to 150 MB"],
    [letter, "letter.pdf cannot be opened: the file does not open as a PDF: no %PDF- header in the first 1,024 bytes"],
  ] as const;
  for (const [file, words] of why) {
    const said = await runAo(["open", file], {});
    expect([said.exit, said.text.trim()]).toEqual([2, `ao: ${words}`]);
    expect(existsSync(`${file}.ao`)).toBe(false);
  }
});
