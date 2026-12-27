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

const READ = "pdftotext and pymupdf pass over what the page clips, pypdf's `extract_text` gives it";
const TAKE = "Take the words themselves out if nobody is to read them (pymupdf: `add_redact_annot` over what is not to show and `apply_redactions` on the old page, before it is cut or placed), as a smaller page only hides them; if they are to be read, give the page its size back";

async function said(now: Uint8Array, was: Uint8Array): Promise<string[]> {
  const [file, old] = [written("Ferry news.pdf", now), written("Ferry sheet.pdf", was)];
  const { text } = await runAo(["check", file, "--against", old], {});
  return text.split("\n").filter((l) => /past (?:the page's edge|the edges),/u.test(l));
}

it("names the words of the half that was cut off, which are still in the file", async () => {
  expect(await said(drawnPdf([[...LEFT, ...RIGHT]], HALF), drawnPdf([[...LEFT, ...RIGHT]], WIDE))).toEqual([
    `- page 1: "Who is ill this month" and "Wendrell Uppark and Jocasta Pym" lie past the page's edge, where anybody who gets the file can still read them; ${READ}. ${TAKE}.`,
  ]);
});

it("names in one line the words that lie past the edges of several pages", async () => {
  const next = [[words(40, 60, "Tolls")], [words(346, 60, "Births and deaths in the parish")]].flat();
  const file = [[...LEFT, ...RIGHT], next];
  expect(await said(drawnPdf(file, HALF), drawnPdf(file, WIDE))).toEqual([
    `- pages 1 and 2: words lie past the edges, on page 1 "Who is ill this month" and "Wendrell Uppark and Jocasta Pym"; on page 2 "Births and deaths in the parish", where anybody who gets the file can still read them; ${READ}. ${TAKE}.`,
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

it("names no words that lay past the edge before, once a mark drawn across the page stands beside them", async () => {
  const half = [...LEFT, ...RIGHT];
  expect(await said(drawnPdf([[...half, words(500, 80, "DRAFT")]], HALF), drawnPdf([half], HALF))).toEqual([]);
  expect(await said(drawnPdf([[...half, words(500, 80, "Not agreed yet")]], HALF), drawnPdf([half], HALF))).toEqual([
    `- page 1: "Not agreed yet" lies past the page's edge, where nobody sees it. Move it onto the page.`,
  ]);
});

it("names a line that runs off its page as cut off, and none that ends near the edge where another lies under the foot", async () => {
  const cutOff = async (...lines: readonly string[]): Promise<string[]> => {
    const { text } = await runAo(["check", written("Ferry news.pdf", drawnPdf([[...LEFT, ...lines]], WIDE)), "--against", written("Ferry sheet.pdf", drawnPdf([LEFT], WIDE))], {});
    return text.split("\n").filter((l) => l.includes("is cut off"));
  };
  expect(await cutOff(words(560, 200, "The evening boat is full."))).toEqual([expect.stringMatching(/^- page 1: "The evening.*" is cut off at the page's right edge\. Set it narrower, smaller or on two lines\.$/u)]);
  expect(await cutOff(words(530, 200, "The morning boat"), words(40, 830, "The evening boat is full."))).toEqual([]);
});
