// A page count field whose stored number was wrong before the save: the save stores the right one, and its receipt
// says the old one was not the page count before the save either, so that a new number is not told as a new length.
// A stand-in soffice draws the saved file first, then the file as the save found it.
import { afterEach, describe, expect, it } from "vitest";
import { runAo } from "./cli.ts";
import { cannedSoffice, removeCanned } from "./testing/canned-soffice.ts";
import { editBody, removeCopies } from "./testing/files.ts";
import { begin, fld, para, run, textPdf } from "./testing/toc.ts";
import { wordFileWithParts } from "./testing/word.ts";

afterEach(() => {
  removeCopies();
  removeCanned();
});

const WORDS = ["The hedge ladder is painted.", "Trugs hang in the loft.", "Bracken is raked in autumn."];
const SECTION =
  '<w:sectPr><w:footerReference w:type="default" r:id="rIdFoot1"/><w:pgSz w:w="11906" w:h="16838"/><w:pgMar w:top="1440" w:right="1440" w:bottom="1440" w:left="1440" w:header="720" w:footer="720" w:gutter="0"/></w:sectPr>';

/** What the receipt says of the count, for a file whose footer stores `stored`, drawn as so many pages before and after. */
async function said(stored: number, pages: { was: number; now: number }): Promise<string> {
  const file = wordFileWithParts("Hedgerow jobs.docx", `${WORDS.map((w) => para(w)).join("")}${SECTION}`, [
    {
      id: "rIdFoot1",
      file: "footer1.xml",
      kind: "footer",
      blocks: `<w:p>${run("Of ")}${begin(" NUMPAGES ")}${run(String(stored))}${fld("end")}</w:p>`,
    },
  ]);
  await runAo(["open", file], {});
  editBody(file, (lines) => lines.map((l) => l.replace("painted", "mended")));
  const drawn = (n: number): Uint8Array =>
    textPdf(Array.from({ length: n }, (_, i) => [`${WORDS[i % 3] ?? ""} ${"again ".repeat(i)}`]));
  const saved = await runAo(["save", file], cannedSoffice([drawn(pages.now), drawn(pages.was)]).env);
  expect(saved.exit, saved.text).toBe(0);
  return saved.text.split("\n").find((l) => l.startsWith("⟦field NUMPAGES⟧")) ?? "";
}

describe("the receipt of a save that stores a new page count", () => {
  it("says the old count was wrong before the save and the length is the same", async () => {
    const line = await said(5, { was: 4, now: 4 });
    expect(line).toContain("⟦field NUMPAGES⟧ holds 4");
    expect(line).toContain("The 5 stored before this save was not its page count either");
    expect(line).toContain("had 4 pages then too, so this save did not change its length");
  });

  it("gives the page count before the save where the save changed the length too", async () => {
    const line = await said(6, { was: 2, now: 3 });
    expect(line).toContain("The 6 stored before this save was not its page count either");
    expect(line).toMatch(/had 2 pages then\.$/u);
  });

  it("says nothing of an old count that was right", async () => {
    const line = await said(2, { was: 2, now: 3 });
    expect(line).toContain("⟦field NUMPAGES⟧ holds 3");
    expect(line).not.toContain("stored before this save");
  });
});
