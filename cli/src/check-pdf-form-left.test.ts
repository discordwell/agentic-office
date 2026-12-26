// What a change of a PDF's pages leaves half there of its form: a field without a box, which still holds its answer
// where nobody sees it, and boxes without a form, which nobody can fill in.
import { afterEach, expect, it } from "vitest";
import { runAo } from "./cli.ts";
import { removeCopies, written } from "./testing/files.ts";
import { formOf } from "./testing/pdf-form.ts";

afterEach(removeCopies);

const FORM = formOf([["Boat", "Petrel"], ["Owes", "940 pounds since May"], ["Nights", "3"]].map(([name = "", value = ""]) => ({ name, value, drawn: value })));

/** The form with each of these words written over by those beside them, which are no longer. */
function edited(...changes: readonly (readonly [from: string, to: string])[]): Uint8Array {
  const text = changes.reduce((t, [from, to]) => t.replace(from, to.padEnd(from.length)), Buffer.from(FORM).toString("latin1"));
  return new Uint8Array(Buffer.from(text, "latin1"));
}
const BOX_OFF = ["/Annots [6 0 R 8 0 R 10 0 R]", "/Annots [6 0 R 10 0 R]"] as const;
async function said(now: Uint8Array): Promise<string[]> {
  const { text } = await runAo(["check", written("Berth.pdf", now), "--against", written("Berth, as it was.pdf", FORM)], { PATH: "" });
  return text.split("\n").filter((l) => l.startsWith("- "));
}

it("names the answer of a field whose box was taken off its page, with what empties it", async () => {
  expect(await said(edited(BOX_OFF))).toEqual([
    '- the file: "940 pounds since May" is on no page now, and still in the file: no viewer shows it, but anybody who gets the file can read it with a simple program. Its form, its bookmarks or its tags still lead there, so every save keeps it: empty what holds it first (PyMuPDF: `[doc.xref_set_key(8, k, "null") for k in ("V", "RV", "AP", "P")]`, then `doc.save(name, garbage=3)` under another name than it was opened by).',
  ]);
  expect(await said(edited(BOX_OFF, ["/V (940 pounds since May)", ""]))).toEqual([]);
});

it("names a form whose boxes stand on the page where the file lists no form, with the calls that keep it", async () => {
  expect(await said(edited(["/AcroForm", "/NoForm"]))).toEqual([
    expect.stringMatching(/^- the form: 3 form fields \("Boat", "Owes" and "Nights"\) are gone from it: the pages still have their boxes, but the file lists no form any more .*`doc\.delete_page\(n\)`.*not `doc\.select`/u),
  ]);
});
