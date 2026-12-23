// A page of a PDF that stands in another place now, a few of its words changed, is the page it was: what it lost on the
// way is named. One of a run of bills, each much like the next, is not taken for the one that was taken out.
import { afterEach, expect, it } from "vitest";
import { runAo } from "./cli.ts";
import { words } from "./testing/drawn-pdf.ts";
import { removeCopies, written } from "./testing/files.ts";
import { pdfBytes, stream } from "./testing/pdf-bytes.ts";

afterEach(removeCopies);

/** A page's lines, and whether its last one is a link. */
type Page = readonly [lines: readonly string[], linked: boolean];

/** A PDF of these pages: each has its page object, its content and its link, in that order, from object 4 on. */
function linkedPdf(pages: readonly Page[]): Uint8Array {
  return pdfBytes([
    "<< /Type /Catalog /Pages 2 0 R >>",
    `<< /Type /Pages /Kids [${pages.map((_, k) => `${4 + 3 * k} 0 R`).join(" ")}] /Count ${pages.length} >>`,
    "<< /Type /Font /Sub#74ype /Type1 /BaseFont /Helvetica /Encoding /WinAnsiEncoding >>",
    ...pages.flatMap(([lines, linked], k) => [
      `<< /Type /Page /Parent 2 0 R /MediaBox [0 0 612 792] /Contents ${5 + 3 * k} 0 R /Resources << /Font << /F 3 0 R >> >> /Annots [${linked ? `${6 + 3 * k} 0 R` : ""}] >>`,
      stream("", lines.map((l, i) => words(72, 100 + 20 * i, l)).join("\n")),
      `<< /Sub#74ype /Link /Re#63t [70 ${692 - 20 * (lines.length - 1) - 4} 400 ${692 - 20 * (lines.length - 1) + 10}] /Border [0 0 0] /A << /S /URI /URI (https://berths.example) >> >>`,
    ]),
  ]);
}

const DUES = ["Winter dues", "A boat on the hard pays by the week from the first of November.", "Nobody pays twice for one week."];
const TOOLS = ["Tools in the shed", "The long ladder hangs behind the door and goes back there.", "Whoever breaks a tool tells the office."];
const berth = (head: string): string[] => [head, "The outer berths dry out at low water and take no keel boats.", "Moor with two lines at each end and mind the fenders.", "Book a berth online"];
const bill = (n: number, sum: number): string[] => [`Bill ${n}`, "For one berth at the outer quay, water and light with it.", `To pay by the end of the month: ${sum} pounds`, "Book a berth online"];

async function said(now: readonly Page[], old: readonly Page[]): Promise<string[]> {
  const { text } = await runAo(["check", written("Slip.pdf", linkedPdf(now)), "--against", written("Slip, as it was.pdf", linkedPdf(old))], { PATH: "" });
  return text.split("\n").filter((l) => l.startsWith("- "));
}

it("names the link that a page lost which stands first now, under another heading", async () => {
  const old: Page[] = [[DUES, false], [TOOLS, false], [berth("Map of the slip"), true]];
  expect(await said([[berth("Plan of the slip"), false], [DUES, false], [TOOLS, false]], old)).toEqual([expect.stringMatching(/^- page 3: the link "https:\/\/berths\.example" is gone\./u)]);
  expect(await said([[berth("Plan of the slip"), true], [DUES, false], [TOOLS, false]], old)).toEqual([]);
});

it("says nothing of the link of a bill taken out where a new bill, much like it, was put in elsewhere", async () => {
  const old: Page[] = [[bill(1, 40), true], [bill(2, 55), true], [bill(3, 70), true], [DUES, false]];
  expect(await said([[bill(4, 80), false], [bill(1, 40), true], [bill(3, 70), true], [DUES, false]], old)).toEqual([]);
});
