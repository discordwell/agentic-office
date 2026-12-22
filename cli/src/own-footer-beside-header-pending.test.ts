// own footer on the line of a section that shows a header too, while the tracked section break before it waits for
// Accept. The break holds the references the section named, and Word tracks no reference: with only the footer's taken
// back, Reject of the break would leave the section without its header, so the save's own check refused the save. The
// section names the header again beside the break, in the order the file had them, so Reject leaves the file's own.
import { chmodSync, readFileSync, writeFileSync } from "node:fs";
import { join } from "node:path";
import { afterEach, describe, expect, it } from "vitest";
import { runAo } from "./cli.ts";
import { editBody, inserted, removeCopies } from "./testing/files.ts";
import { mainXml, wordFileWithParts } from "./testing/word.ts";

afterEach(removeCopies);

const para = (text: string): string =>
  `<w:p><w:r><w:t xml:space="preserve">${text}</w:t></w:r></w:p>`;
const SETUP =
  '<w:pgSz w:w="11906" w:h="16838"/><w:pgMar w:top="1440" w:right="1440" w:bottom="1440" w:left="1440" w:header="720" w:footer="720" w:gutter="0"/>';
const HEADER = '<w:headerReference w:type="default" r:id="rIdHead"/>';
const FOOTER = '<w:footerReference w:type="default" r:id="rIdFoot"/>';
const last = (references: string): string => `<w:sectPr>${references}${SETUP}</w:sectPr>`;

/** A file of one section with a header and a footer, a section break added in it in a tracked save. */
async function broken(references: string): Promise<string> {
  const file = wordFileWithParts(
    "Skiffs.docx",
    `${para("Skiffs lie two abreast.")}${para("Each has a hook of its own.")}${last(references)}`,
    [
      { id: "rIdHead", file: "header1.xml", kind: "header", blocks: para("Slipway notes") },
      { id: "rIdFoot", file: "footer1.xml", kind: "footer", blocks: para("Kept by the gate") },
    ],
  );
  await runAo(["open", file], {});
  editBody(file, inserted("Skiffs lie two abreast.", "⟦section break · next page⟧"));
  const saved = await runAo(["save", file, "--track"], {});
  expect(saved.exit, saved.text).toBe(0);
  return file;
}

const footerFile = (file: string): string => join(`${file}.ao`, "header-footer.md");
/** The last section's line asks `own` in place of what it shows, `lines` typed in header-footer.md, and the save. */
async function owned(file: string, own: string, lines = "") {
  editBody(file, (ls) =>
    ls.map((l) =>
      l.endsWith("⟦end of the document⟧")
        ? l.replace("header and footer as the section before", own)
        : l,
    ),
  );
  if (lines !== "") {
    chmodSync(footerFile(file), 0o644);
    writeFileSync(footerFile(file), `${readFileSync(footerFile(file), "utf8").trimEnd()}\n${lines}`);
  }
  return runAo(["save", file], {});
}
const shownLines = (file: string): string[] =>
  readFileSync(footerFile(file), "utf8")
    .split("\n")
    .flatMap((l) => /^\{[0-9a-z]{6}\} (.*)$/u.exec(l)?.[1] ?? []);
const lastSection = (file: string): string | undefined =>
  mainXml(file)
    .match(/<w:sectPr\b[\s\S]*?<\/w:sectPr>/gu)
    ?.at(-1);

describe("a section behind a pending break, given its own footer", () => {
  it("keeps the header it shows, which Reject of the break leaves it too", async () => {
    const file = await broken(HEADER + FOOTER);
    const saved = await owned(file, "header as the section before · own footer");
    expect(saved.exit, saved.text).toBe(0);
    expect(shownLines(file)).toEqual([
      "[sections 1, 2 · header] Slipway notes",
      "[section 1 · footer] Kept by the gate",
      "[section 2 · footer] Kept by the gate",
    ]);
    expect(lastSection(file)).toBe(last(HEADER + FOOTER));
  });

  it("takes its words in the same save", async () => {
    const file = await broken(HEADER + FOOTER);
    const saved = await owned(
      file,
      "header as the section before · own footer",
      "[section 2 · footer] Kept by the hook\n",
    );
    expect(saved.exit, saved.text).toBe(0);
    expect(shownLines(file)).toEqual([
      "[sections 1, 2 · header] Slipway notes",
      "[section 1 · footer] Kept by the gate",
      "[section 2 · footer] Kept by the hook",
    ]);
    expect(lastSection(file)).toBe(last(HEADER + FOOTER));
  });

  it("and its own header names both in the order the file had them", async () => {
    const file = await broken(FOOTER + HEADER);
    const saved = await owned(file, "own header and footer");
    expect(saved.exit, saved.text).toBe(0);
    expect(shownLines(file)).toEqual([
      "[section 1 · header] Slipway notes",
      "[section 2 · header] Slipway notes",
      "[section 1 · footer] Kept by the gate",
      "[section 2 · footer] Kept by the gate",
    ]);
    expect(lastSection(file)).toBe(last(FOOTER + HEADER));
  });
});
