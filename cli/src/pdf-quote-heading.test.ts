// A quote copied from pages/NN.md with the "# " that starts a heading there is found without it, as the mark is not the
// page's words; a quote in a running head and in the page's own heading is refused with which place is which.
import { readFileSync } from "node:fs";
import { join } from "node:path";
import { afterEach, expect, it } from "vitest";
import { runAo } from "./cli.ts";
import { removeCopies, written } from "./testing/files.ts";
import { addNotes } from "./testing/pdf-written.ts";
import { pages } from "./testing/stamp-pages.ts";

afterEach(removeCopies);

const HEAD = "Reedbed Tally 2031";

/** Four pages, each with a running head; page 2 prints the head's words again as its heading. */
const withybed = (): string =>
  written(
    "Withybed.pdf",
    pages(
      [1, 2, 3, 4].map((n) =>
        [
          `0 g BT /F1 9 Tf 72 750 Td (${HEAD}) Tj ET`,
          ...(n === 2 ? [`0 g BT /F1 20 Tf 72 680 Td (${HEAD}) Tj ET`] : []),
          `0 g BT /F1 11 Tf 72 640 Td (Cut stools on page ${n} sprouted well this year.) Tj ET`,
          `0 g BT /F1 11 Tf 72 620 Td (Two rows need new stakes before the frost.) Tj ET`,
        ].join("\n"),
      ),
    ),
  );

it("finds a quote copied with the heading mark of the page's file", async () => {
  const file = withybed();
  expect((await runAo(["open", file], {})).exit).toBe(0);
  const page = readFileSync(join(`${file}.ao`, "pages", "02.md"), "utf8");
  expect(page).toContain(`# ${HEAD}`);
  addNotes(file, [`on page 2 "# ${HEAD}" #2: Say who kept the tally.`]);
  const r = await runAo(["save", file], {});
  expect(r.text).not.toContain("is not on page 2");
  expect(r.exit, r.text).toBe(0);
  expect(readFileSync(join(`${file}.ao`, "notes.md"), "utf8")).toMatch(
    new RegExp(`page 2, highlight on "${HEAD}".*: Say who kept the tally\\.`, "u"),
  );
});

it("says which of two places is the running head and which the page's heading", async () => {
  const file = withybed();
  expect((await runAo(["open", file], {})).exit).toBe(0);
  addNotes(file, [`on page 2 "${HEAD}": Say who kept the tally.`]);
  const r = await runAo(["save", file], {});
  expect(r.text).toContain(`is in 2 places`);
  expect(r.text).toMatch(/#1 page 2, the running head: "Reedbed Tally 2031"/u);
  expect(r.text).toMatch(/#2 page 2, a heading: "Reedbed Tally 2031"/u);
});

it.each([
  ["is there twice", `on page 2 "# ${HEAD}": Say who kept the tally.`, "is in 2 places"],
  ["is not there", 'on page 2 "# Withies sold": Say to whom.', "is not on page 2"],
])("writes the other notes where one quote with a heading mark %s", async (_, asked, why) => {
  const file = withybed();
  expect((await runAo(["open", file], {})).exit).toBe(0);
  addNotes(file, [
    'on page 1 "Two rows need new stakes": Which two?',
    asked,
    'on page 3 "before the frost": Name the week.',
  ]);
  const said = (await runAo(["save", file], {})).text;
  const refused = said.split("\n").filter((l) => /^\s*notes\.md line \d+ \(/u.test(l));
  expect(refused, said).toHaveLength(1);
  expect(refused[0]).toContain(why);
  const notes = readFileSync(join(`${file}.ao`, "notes.md"), "utf8");
  expect(notes).toMatch(/page 1, highlight on "Two rows need new stakes".*: Which two\?/u);
  expect(notes).toMatch(/page 3, highlight on "before the frost".*: Name the week\./u);
});

it("refuses the line whose own page has the words twice, not another page's line on the same words", async () => {
  const file = withybed();
  expect((await runAo(["open", file], {})).exit).toBe(0);
  addNotes(file, [
    `on page 1 "${HEAD}": Is this the year?`,
    `on page 2 "${HEAD}": Say who kept the tally.`,
    `on page 2 "${HEAD}" #2: Too large.`,
    `on page 3 "${HEAD}": Same here.`,
  ]);
  const said = (await runAo(["save", file], {})).text;
  const refused = said.split("\n").filter((l) => /^\s*notes\.md line \d+ \(/u.test(l));
  expect(refused, said).toHaveLength(1);
  expect(refused[0]).toContain(`(\`on page 2 "${HEAD}": Say who`);
  const notes = readFileSync(join(`${file}.ao`, "notes.md"), "utf8");
  expect(notes).toMatch(/page 1, highlight on .*: Is this the year\?/u);
  expect(notes).toMatch(/page 2, highlight on .*: Too large\./u);
  expect(notes).toMatch(/page 3, highlight on .*: Same here\./u);
});
