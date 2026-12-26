// ao check on black boxes drawn over a picture, as over a scanned page, that still holds what stands under them.
import { afterEach, expect, it } from "vitest";
import { runAo } from "./cli.ts";
import { words } from "./testing/drawn-pdf.ts";
import { removeCopies, written } from "./testing/files.ts";
import { textPdf } from "./testing/page-files.ts";
import { stream } from "./testing/pdf-bytes.ts";

afterEach(removeCopies);

const SIDE = 40;
const isInk = (x: number, y: number): boolean => (y === 5 || y === 25) && x % 2 === 0 && x > 4 && x < 24;
/** A scanned page of two rows of letters, the second one blanked where `blank`. */
const scan = (blank = false): string =>
  stream(
    `/Type /XObject /Sub#74ype /Image /Width ${SIDE} /Height ${SIDE} /ColorSpace /DeviceGray /BitsPerComponent 8`,
    Array.from({ length: SIDE * SIDE }, (_, i) => String.fromCharCode(isInk(i % SIDE, Math.floor(i / SIDE)) && !(blank && i > 20 * SIDE) ? 20 : 236)).join(""),
  );
/** A black box from the page's left side, its top `down` points under the page's. */
const box = (down: number, wide = 320): string => `q 0 g 60 ${792 - down - 24} ${wide} 24 re f Q`;
/** The box over the scan's second row, which stands 495 to 515 points down. */
const SECOND = box(493);
const REST = ["At ten the boat left the quay with two on board.", "The tide was falling and no other boat was near.", "The lamp was lit at dusk, and the rope held."];

interface Log {
  /** The name under the first page's box. */
  readonly name?: boolean;
  /** What the scanned page draws over its picture. */
  readonly over?: string;
  readonly blank?: boolean;
}
/** A page of words with a box at its foot, then a scanned one. */
const log = ({ name = false, over = SECOND, blank = false }: Log): Uint8Array =>
  textPdf([{ lines: REST, draw: `${name ? words(72, 310, "Nela Toskin", "F1 12") : ""}\n${box(296)}` }, { lines: [], draw: `q 612 0 0 792 0 0 cm /Scan Do Q\n${over}`, resources: " /XObject << /Scan 8 0 R >>" }], "", [scan(blank)]);

async function findings(was: Uint8Array, now: Uint8Array): Promise<string[]> {
  const { text } = await runAo(["check", written("Log.pdf", now), "--against", written("Was.pdf", was)], { PATH: "" });
  return text.split("\n").filter((l) => l.startsWith("- "));
}

it("names a scanned page whose picture still holds what stands under its box, where the words under the others were taken out", async () => {
  expect(await findings(log({ name: true }), log({}))).toEqual([
    "- page 2: the picture there still holds what stands under the black box, which is only drawn over it: anybody can take it out of the file and see that. Take it out of the picture itself (PyMuPDF: `page.add_redact_annot(rect, fill=(0, 0, 0))` for each box, then `page.apply_redactions(images=pymupdf.PDF_REDACT_IMAGE_PIXELS)`), then take the picture out and look at it.",
  ]);
  expect(await findings(log({ name: true }), log({ blank: true }))).toEqual([]);
});

it("says nothing of a box over a part of the picture that holds nothing", async () => {
  expect(await findings(log({ name: true, over: box(300) }), log({ over: box(300) }))).toEqual([]);
});

it("names a new box on a scanned page, and none that was there while no words were taken out", async () => {
  expect(await findings(log({ over: "" }), log({}))).toEqual([expect.stringMatching(/^- page 2: the picture there still holds what stands under the black box,/u)]);
  expect(await findings(log({}), log({ over: `${SECOND}\n${words(72, 700, "Seen at the quay", "F1 12")}` }))).toEqual([]);
});
