// Words taken out of a PDF's pages that stay in the file, in a page's old drawing that no page uses: ao check names
// them, with the way to save that leaves them out, and says nothing where others took their place or they are gone.
import { afterEach, expect, it } from "vitest";
import { runAo } from "./cli.ts";
import { drawnPdf, pageObject, words } from "./testing/drawn-pdf.ts";
import { removeCopies, written } from "./testing/files.ts";

afterEach(removeCopies);

const LOG = [words(40, 60, "Harbour log, week 14"), words(40, 80, "The crane was greased on Tuesday.")];
const COMPLAINT = [words(40, 60, "Raised by Wendrell Uppark"), words(40, 80, "14 Quay Row, second floor")];
const box = (x0: number, top: number, x1: number, bottom: number): string => `q 0 g ${x0} ${792 - bottom} ${x1 - x0} ${bottom - top} re f Q`;

/** The file with those of its pages alone in its page list, the others' objects left where they stand. */
function listed(pdf: Uint8Array, pages: readonly number[]): Uint8Array {
  const text = Buffer.from(pdf).toString("latin1");
  const now = text.replace(/\/Kids \[[^\]]*\] \/Count \d+/u, (all) => `/Kids [${pages.map((p) => `${pageObject(p)} 0 R`).join(" ")}] /Count ${pages.length}`.padEnd(all.length));
  return new Uint8Array(Buffer.from(now, "latin1"));
}
async function said(now: Uint8Array, was: Uint8Array): Promise<string[]> {
  const [file, old] = [written("Harbour log.pdf", now), written("Harbour log before.pdf", was)];
  const { text } = await runAo(["check", file, "--against", old], {});
  return text.split("\n").filter((l) => l.includes("still in the file"));
}
const SEEN = "are on no page now, and still in the file: no viewer shows them, but anybody who gets the file can read them with a simple program.";
const SAVE = "Save it without what its pages no longer use (PyMuPDF: `doc.save(name, garbage=3)` under another name than it was opened by, never `saveIncr`; pypdf: `w = PdfWriter(clone_from=name)`, `w.compress_identical_objects()`, `w.write(name)`; or `qpdf old.pdf new.pdf`).";

it("names the words of a page that was taken out of the list and left in the file", async () => {
  const was = drawnPdf([LOG, COMPLAINT]);
  expect(await said(listed(was, [1]), was)).toEqual([`- the file: "Raised by Wendrell Uppark" and "14 Quay Row, second floor" ${SEEN} ${SAVE}`]);
  expect(await said(drawnPdf([LOG]), was)).toEqual([]);
});

it("asks for the page's drawing to be emptied where the tags still lead to it, which such a save would keep", async () => {
  const was = drawnPdf([LOG, COMPLAINT], [612, 792], `<< /Type /StructTreeRoot /K [<< /S /P /Pg ${pageObject(2)} 0 R >>] >>`);
  expect(await said(listed(was, [1]), was)).toEqual([
    `- the file: "Raised by Wendrell Uppark" and "14 Quay Row, second floor" ${SEEN} Its form, its bookmarks or its tags still lead there, so every save keeps them: empty what drew them first (PyMuPDF: \`doc.update_stream(${pageObject(2) + 2}, b"")\`, then \`doc.save(name, garbage=3)\` under another name than it was opened by).`,
  ]);
});

it("names words blacked out on a page drawn anew, those alone, and not words that others took the place of", async () => {
  const line = (text: string): string[] => [...LOG, words(40, 100, text)];
  const both = async (was: string[], now: string[]): Promise<string[]> => {
    const pdf = drawnPdf([was, now]);
    return said(listed(pdf, [2]), listed(pdf, [1]));
  };
  const one = (text: string): string => expect.stringContaining(`- the file: "${text}" is on no page now, and still in the file: no viewer shows it, `) as string;
  expect(await both(line("Raised by Wendrell Uppark"), line("Raised by [REDACTED]"))).toEqual([one("Wendrell Uppark")]);
  expect(await both(line("Raised by Wendrell of Quay Row"), [...LOG, words(40, 100, "Raised by"), box(84, 91, 126, 103), words(130, 100, "of Quay Row")])).toEqual([one("Wendrell")]);
  expect(await both(line("Next sailing on 3 March"), line("Next sailing on 9 April"))).toEqual([]);
  // A box that reaches over the first letters of the next word, and one over less than a name.
  expect(await both(line("Raised by Wendrell of Quay Row"), [...LOG, words(40, 100, "Raised by"), words(130, 100, "of Quay Row"), box(84, 91, 133, 103)])).toEqual([one("Wendrell")]);
  expect(await both(line("The key code is 4471 at the crane"), [...LOG, words(40, 100, "The key code is"), box(108, 91, 126, 103), words(129, 100, "at the crane")])).toEqual([one("4471")]);
  expect(await both(line("Page 14"), line("Page"))).toEqual([]);
});
