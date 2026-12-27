// ao check on a figure taken out of another page: the words that stood round it come along, cut away by a clip or by the
// box of the form that draws them, and are not told as printed over the page's own or as past its edge.
import { afterEach, expect, it } from "vitest";
import { runAo } from "./cli.ts";
import { words } from "./testing/drawn-pdf.ts";
import { removeCopies, written } from "./testing/files.ts";
import { pdfBytes, stream } from "./testing/pdf-bytes.ts";

afterEach(removeCopies);

const PAGE = [words(72, 100, "The boats lie at the long quay."), words(72, 114, "The gate is shut at dusk.")];
/** The page, and what `/Figure Do` draws there: `form`, bounded by `box`. */
const page = (drawn: readonly string[], form: readonly string[] = [], box = "0 0 612 792"): Uint8Array =>
  pdfBytes([
    "<< /Type /Catalog /Pages 2 0 R >>",
    "<< /Type /Pages /Kids [3 0 R] /Count 1 >>",
    "<< /Type /Page /Parent 2 0 R /MediaBox [0 0 612 792] /Contents 4 0 R /Resources << /Font << /F 5 0 R >> /XObject << /Figure 6 0 R >> >> >>",
    stream("", [...PAGE, ...drawn].join("\n")),
    "<< /Type /Font /Sub#74ype /Type1 /BaseFont /Helvetica /Encoding /WinAnsiEncoding >>",
    stream(`/Type /XObject /Sub#74ype /Form /BBox [${box}] /Resources << /Font << /F 5 0 R >> >>`, form.join("\n")),
  ]);
async function findings(now: Uint8Array): Promise<string[]> {
  const args = ["check", written("Quay.pdf", now), "--against", written("Quay, as it was.pdf", page([]))];
  return (await runAo(args, { PATH: "" })).text.split("\n").filter((l) => l.startsWith("- "));
}

/** The other page: a line that would stand on the letter's own, the figure's words, and lines under the page's foot. */
const OTHER = [words(74, 103, "Berths let at the old pier in May"), words(72, 300, "Fig. 2 Berths by month"), ...[810, 824, 838].map((down) => words(72, down, "Dues are paid at the office by noon"))];
/** Round the figure alone: from 480 to 510 up the page. */
const FIGURE = "60 480 300 30";

it("says nothing of the words that a clip or a form's box cuts away with a figure", async () => {
  expect(await findings(page([`q ${FIGURE} re W n`, ...OTHER, "Q"]))).toEqual([]);
  expect(await findings(page(["q /Figure Do Q"], OTHER, "60 480 360 510"))).toEqual([]);
});

it("names them where nothing cuts them away, or where the clip leaves them on the page's own words", async () => {
  const over = expect.stringContaining('other words are printed over "The boats lie at the long quay."');
  const past = expect.stringContaining("past the page's edge");
  expect(await findings(page(OTHER))).toEqual([past, over]);
  expect(await findings(page(["q /Figure Do Q"], OTHER))).toEqual([over]);
  expect(await findings(page(["q 60 480 300 230 re W n", ...OTHER, "Q"]))).toEqual([over]);
});
