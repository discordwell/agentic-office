// own footer on a section's line in body.md and that footer's words in header-footer.md, in one save, where a section
// break the save before wrote under tracking still waits for Accept. The section takes back the footer the file has,
// the break its copy, so the words written are tracked in the file's own footer: Reject leaves it as it was. Such a
// save was refused by its own check, as the footer made new for the words left the file's own on no page.
import { chmodSync, readFileSync, writeFileSync } from "node:fs";
import { join } from "node:path";
import { afterEach, expect, it } from "vitest";
import { runAo } from "./cli.ts";
import { editBody, inserted, removeCopies } from "./testing/files.ts";
import { mainXml, wordFileWithParts } from "./testing/word.ts";

afterEach(removeCopies);

const para = (text: string): string =>
  `<w:p><w:r><w:t xml:space="preserve">${text}</w:t></w:r></w:p>`;
const SETUP =
  '<w:pgSz w:w="11906" w:h="16838"/><w:pgMar w:top="1440" w:right="1440" w:bottom="1440" w:left="1440" w:header="720" w:footer="720" w:gutter="0"/>';
const LAST = `<w:sectPr><w:footerReference w:type="default" r:id="rIdFoot"/>${SETUP}</w:sectPr>`;

/** A file of one section, a section break added before its last line in a tracked save. */
async function broken(footer: string): Promise<string> {
  const file = wordFileWithParts(
    "Skiffs.docx",
    `${para("Skiffs lie two abreast.")}${para("Ask before you cast off.")}${LAST}`,
    [{ id: "rIdFoot", file: "footer1.xml", kind: "footer", blocks: footer }],
  );
  await runAo(["open", file], {});
  editBody(file, inserted("Skiffs lie two abreast.", "⟦section break · next page⟧"));
  const saved = await runAo(["save", file, "--track"], {});
  expect(saved.exit, saved.text).toBe(0);
  return file;
}

const footerFile = (file: string): string => join(`${file}.ao`, "header-footer.md");
/** own footer for the last section, header-footer.md's lines as `edit` leaves them, and the save. */
async function ownWords(file: string, edit: (text: string) => string) {
  editBody(file, (ls) =>
    ls.map((l) =>
      l.endsWith("⟦end of the document⟧")
        ? l.replace("footer as the section before", "own footer")
        : l,
    ),
  );
  chmodSync(footerFile(file), 0o644);
  writeFileSync(footerFile(file), edit(readFileSync(footerFile(file), "utf8").trimEnd()));
  return runAo(["save", file], {});
}

const sections = (file: string): string[] =>
  mainXml(file).match(/<w:sectPr\b[\s\S]*?<\/w:sectPr>/gu) ?? [];
/** The part of the footer section `k` (from 0) names as its own. */
function footerOf(file: string, k: number): string {
  const id = /<w:footerReference w:type="default" r:id="([^"]+)"/u.exec(sections(file)[k] ?? "");
  const rels = mainXml(file, "/word/_rels/document.xml.rels");
  const target = new RegExp(`Id="${id?.[1] ?? "-"}"[^>]*Target="([^"]+)"`, "u").exec(rels)?.[1];
  return target === undefined ? "" : mainXml(file, `/word/${target}`);
}
const words = (xml: string, tag: string): string[] =>
  xml
    .split("</w:p>")
    .slice(0, -1)
    .map((p) =>
      [...p.matchAll(new RegExp(`<w:${tag}(?: [^>]*)?>([^<]*)</w:${tag}>`, "gu"))]
        .map((m) => m[1] ?? "")
        .join(""),
    );
const shownLines = (file: string): string[] =>
  readFileSync(footerFile(file), "utf8")
    .split("\n")
    .flatMap((l) => /^\{[0-9a-z]{6}\} (.*)$/u.exec(l)?.[1] ?? []);

it("saves a section's own footer with its words while the break before it is pending", async () => {
  const file = await broken(para("Slipway notes"));
  const saved = await ownWords(file, (t) => `${t}\n[section 2 · footer] Skiff notes\n`);
  expect(saved.exit, saved.text).toBe(0);
  expect(shownLines(file)).toEqual([
    "[section 1 · footer] Slipway notes",
    "[section 2 · footer] Skiff notes",
  ]);
  // The break's copy has the words the page showed, with no change in it.
  expect(words(footerOf(file, 0), "t")).toEqual(["Slipway notes"]);
  expect(footerOf(file, 0)).not.toMatch(/<w:(?:ins|del) /u);
  // The section names the file's own footer, its old words there as a deletion, so Reject leaves the file as it was.
  expect(sections(file).at(-1)).toBe(LAST);
  expect(words(mainXml(file, "/word/footer1.xml"), "delText").join("")).not.toBe("");
  expect(mainXml(file, "/word/footer1.xml")).toMatch(/<w:ins /u);
});

it("gives the section one line more than the footer it showed, and one less", async () => {
  const more = await broken(para("Slipway notes"));
  const two = "[section 2 · footer] Slipway notes\n[section 2 · footer] Ask the skipper\n";
  const longer = await ownWords(more, (t) => `${t}\n${two}`);
  expect(longer.exit, longer.text).toBe(0);
  expect(shownLines(more)).toEqual([
    "[section 1 · footer] Slipway notes",
    "[section 2 · footer] Slipway notes",
    "[section 2 · footer] Ask the skipper",
  ]);
  const less = await broken(`${para("Slipway notes")}${para("Ask the skipper")}`);
  const shorter = await ownWords(less, (t) => `${t}\n[section 2 · footer] Slipway notes\n`);
  expect(shorter.exit, shorter.text).toBe(0);
  expect(words(footerOf(less, 0), "t")).toEqual(["Slipway notes", "Ask the skipper"]);
  expect(words(mainXml(less, "/word/footer1.xml"), "t").join("|")).toMatch(/^Slipway notes\|*$/u);
  expect(sections(less).at(-1)).toBe(LAST);
});
