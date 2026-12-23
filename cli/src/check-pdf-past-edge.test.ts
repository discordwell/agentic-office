// Words that lie past the edges of a PDF's page, which its reader does not see: ao check names those the old file
// showed, which stay in the file when a page is only cut down, and those a change set there. A printer's marks round a
// page, and words that another page shows, are not named.
import { afterEach, expect, it } from "vitest";
import { runAo } from "./cli.ts";
import { drawnPdf, words } from "./testing/drawn-pdf.ts";
import { removeCopies, written } from "./testing/files.ts";

afterEach(removeCopies);

const LEFT = [words(40, 60, "Hours of the ferry"), words(40, 80, "The morning boat leaves at seven.")];
const RIGHT = [words(346, 60, "Who is ill this month"), words(346, 80, "Wendrell Uppark and Jocasta Pym")];
const WIDE = [612, 792] as const;
const HALF = [306, 792] as const;

async function said(now: Uint8Array, was: Uint8Array): Promise<string[]> {
  const [file, old] = [written("Ferry news.pdf", now), written("Ferry sheet.pdf", was)];
  const { text } = await runAo(["check", file, "--against", old], {});
  return text.split("\n").filter((l) => l.includes("page's edge,"));
}

it("names the words of the half that was cut off, which are still in the file", async () => {
  expect(await said(drawnPdf([[...LEFT, ...RIGHT]], HALF), drawnPdf([[...LEFT, ...RIGHT]], WIDE))).toEqual([
    `- page 1: "Who is ill this month" and "Wendrell Uppark and Jocasta Pym" lie past the page's edge, where anybody who gets the file can still read them. Take the words themselves out of the page if nobody is to read them, as a smaller page only hides them; if they are to be read, give the page its size back.`,
  ]);
});

it("says nothing of the other half where a page of its own shows it", async () => {
  const right = [words(40, 60, "Who is ill this month"), words(40, 80, "Wendrell Uppark and Jocasta Pym")];
  expect(await said(drawnPdf([[...LEFT, ...RIGHT], right], HALF), drawnPdf([[...LEFT, ...RIGHT]], WIDE))).toEqual([]);
});

it("names a line that a change set under the foot of its page, but no printer's marks round a larger one", async () => {
  const line = words(40, 830, "The evening boat is full.");
  expect(await said(drawnPdf([[...LEFT, line]], WIDE), drawnPdf([LEFT], WIDE))).toEqual([
    `- page 1: "The evening boat is full." lies past the page's edge, where nobody sees it. Move it onto the page.`,
  ]);
  expect(await said(drawnPdf([[...LEFT, line]], [620, 800]), drawnPdf([LEFT], WIDE))).toEqual([]);
});
