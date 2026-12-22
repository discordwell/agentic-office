// Pages that hold only the borders of rows to come: LibreOffice prints them down to the first run of 84 rows that look
// the same, or as far as a print area goes, and the look's note says which it leaves out of its drawing.
import { afterEach, expect, it } from "vitest";
import { runAo } from "./cli.ts";
import { removeCopies } from "./testing/files.ts";
import { ruled } from "./testing/ruled-book.ts";
import { drawing } from "./testing/toc.ts";

afterEach(removeCopies);

/** The note of a look at the file on the pages Sheet1 prints; `drawn` pages come out of the stand-in LibreOffice. */
async function note(file: string, drawn: number): Promise<string> {
  const look = await runAo(["look", file], drawing(Array.from({ length: drawn }, () => ["Dinghy Winch"])));
  expect(look.exit).toBe(0);
  return look.text.split("\n").find((l) => /^sheet "Sheet1" prints \d+ pages/u.test(l)) ?? "";
}

it("names the pages of a long run of ruled rows as not drawn", async () => {
  expect(await note(await ruled(300), 1)).toMatch(
    /prints 7 pages; pages 2 to 7 hold no value, .*, none of them drawn here, as LibreOffice leaves out a page/u,
  );
});

it("names none where the ruled rows are few enough to be drawn", async () => {
  const text = await note(await ruled(60), 2);
  expect(text).toMatch(/prints 2 pages; page 2 holds no value/u);
  expect(text).not.toContain("drawn here");
});

it("names none where a print area takes them in", async () => {
  const text = await note(await ruled(300, 300), 7);
  expect(text).toMatch(/pages 2 to 7 hold no value/u);
  expect(text).not.toContain("drawn here");
});

it("names them where the print area ends far below what shows", async () => {
  expect(await note(await ruled(1000, 1000), 1)).toContain("none of them drawn here");
});
