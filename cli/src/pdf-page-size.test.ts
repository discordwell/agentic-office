// A PDF's folder names each of its page sizes once in its head lines, by name, as A4 portrait, or in points where it is
// no named size; and ao new --like refuses a PDF with what to write instead: the new Word file's last body line takes a
// page size and margins, which its save sets.
import { readFileSync } from "node:fs";
import { join } from "node:path";
import { afterEach, describe, expect, it } from "vitest";
import { runAo } from "./cli.ts";
import { editBody, removeCopies, written } from "./testing/files.ts";
import { pdfBytes, stream } from "./testing/pdf-bytes.ts";
import { HELVETICA } from "./testing/stamp-pages.ts";
import { mainXml } from "./testing/word.ts";

afterEach(removeCopies);

/** A PDF of pages of these sizes in points, each with one line of words. */
function sized(sizes: readonly (readonly [number, number])[]): Uint8Array {
  const kids = sizes.map((_, k) => `${4 + 2 * k} 0 R`).join(" ");
  return pdfBytes([
    "<< /Type /Catalog /Pages 2 0 R >>",
    `<< /Type /Pages /Kids [${kids}] /Count ${sizes.length} >>`,
    HELVETICA,
    ...sizes.flatMap(([w, h], k) => [
      `<< /Type /Page /Parent 2 0 R /MediaBox [0 0 ${w} ${h}] /Contents ${5 + 2 * k} 0 R /Resources << /Font << /F1 3 0 R >> >> >>`,
      stream("", `BT /F1 12 Tf 72 ${h - 72} Td (Plover count ${k + 1}) Tj ET`),
    ]),
  ]);
}

const A4: readonly [number, number] = [595.28, 841.89];
const count = (text: string, part: string): number => text.split(part).length - 1;

describe("a PDF's page size", () => {
  it("is named once for its pages of each size in its folder's head lines, in points where it has no name", async () => {
    const file = written("Plover count.pdf", sized([A4, A4, [500, 700]]));
    expect((await runAo(["open", file], {})).exit).toBe(0);
    const guide = readFileSync(join(`${file}.ao`, "README.md"), "utf8");
    expect(count(guide, "A4 portrait")).toBe(1);
    expect(count(guide, "500 × 700 pt")).toBe(1);
    expect(guide).toMatch(/page 3 500 × 700 pt/u);
  });

  it("is not taken by ao new --like, which says to set the new file's last body line, as a save then does", async () => {
    const pdf = written("Plover count.pdf", sized([A4]));
    const file = join(pdf, "..", "Plover notes.docx");
    const like = await runAo(["new", file, "--like", pdf], {});
    expect(like.exit).toBe(2);
    expect(like.text).toMatch(/\[A4 portrait · margins \d+ pt\] ⟦end of the document⟧/u);
    expect((await runAo(["new", file], {})).exit).toBe(0);
    const end = "[A4 portrait · margins 72 pt] ⟦end of the document⟧";
    editBody(file, (ls) => ls.map((l) => (l.endsWith("⟦end of the document⟧") ? end : l)));
    const out = await runAo(["save", file], {});
    expect(out.exit, out.text).toBe(0);
    expect(mainXml(file)).toMatch(/<w:pgSz w:w="11906" w:h="16838"\/>/u);
  });
});
