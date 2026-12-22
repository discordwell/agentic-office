// A change of the document's language takes the words of its text boxes too, in both forms a file holds a box in, and
// the receipt counts a box's words once: they stayed in the old language, unsaid, as Word went on checking them in it.
import { chmodSync, readFileSync, writeFileSync } from "node:fs";
import { join } from "node:path";
import { afterEach, describe, expect, it } from "vitest";
import { runAo } from "./cli.ts";
import { removeCopies } from "./testing/files.ts";
import { boxRun, groupRun, twoFormBoxRun, vmlBoxRun } from "./testing/text-boxes.ts";
import { editStyles, mainXml, wordFile, wordFileWithParts } from "./testing/word.ts";

afterEach(removeCopies);

const run = (text: string, lang: string): string =>
  `<w:r><w:rPr><w:lang w:val="${lang}"/></w:rPr><w:t xml:space="preserve">${text}</w:t></w:r>`;
/** A sailing notice in German, one line of it and one line of its text box marked French. */
function notice(): string {
  const inner = `<w:p>${run("Wind from the west.", "de-DE")}</w:p><w:p>${run("Bon vent.", "fr-FR")}</w:p>`;
  const file = wordFile(
    "Sailing notice.docx",
    `<w:p>${run("The boats leave at ten.", "de-DE")}${twoFormBoxRun(inner, inner)}</w:p><w:p>${run("Bienvenue.", "fr-FR")}</w:p>`,
  );
  editStyles(file, (xml) => xml.replace('<w:lang w:val="en-US"', '<w:lang w:val="de-DE"'));
  return file;
}
/** A save after the languages line of styles.md is written anew. */
async function relabelled(file: string, edit: (text: string) => string, ...how: string[]) {
  await runAo(["open", file], {});
  const path = join(`${file}.ao`, "styles.md");
  chmodSync(path, 0o644);
  writeFileSync(path, edit(readFileSync(path, "utf8")));
  const saved = await runAo(["save", file, ...how], {});
  expect(saved.exit, saved.text).toBe(0);
  return saved.text;
}
const langs = (file: string, tag: string): number =>
  mainXml(file).split(`<w:lang w:val="${tag}"/>`).length - 1;

describe("a change of language", () => {
  it.each([[[]], [["--track"]]])("takes a text box's words with the body's (%j)", async (how) => {
    const file = notice();
    const said = await relabelled(file, (t) => t.replace(/language "[^"]*"/u, 'language "en-GB"'), ...how);
    expect(said).toContain("2 runs that named de-DE now name en-GB");
    expect(said).toContain("fr-FR stays on 2 runs");
    // The body's run, and the box's in each of its two forms.
    expect(langs(file, "en-GB")).toBe(3);
  });

  it("takes the other language off a text box's words where the line no longer names it", async () => {
    const file = notice();
    const said = await relabelled(file, (t) => t.replace(/ · also marked "[^"]*"/u, ""));
    expect(said).toContain("fr-FR taken off 2 runs");
    expect(langs(file, "fr-FR")).toBe(0);
  });

  it.each([[[]], [["--track"]]])("takes the words of a box alone in its paragraph (%j)", async (how) => {
    const inner = `<w:p>${run("The slipway is steep.", "de-DE")}</w:p><w:p>${run("日本語の文です。", "ja-JP")}</w:p>`;
    const file = wordFile(
      "Slipway.docx",
      `<w:p>${run("Mind your step.", "de-DE")}</w:p><w:p>${boxRun(inner)}</w:p><w:p>${vmlBoxRun(inner)}</w:p>`,
    );
    editStyles(file, (xml) => xml.replace('<w:lang w:val="en-US"', '<w:lang w:val="de-DE"'));
    const said = await relabelled(file, (t) => t.replace(/language "de-DE/u, 'language "en-GB'), ...how);
    expect(said).toContain("3 runs that named de-DE now name en-GB");
    expect(langs(file, "en-GB")).toBe(3);
    expect(langs(file, "ja-JP")).toBe(2);
  });

  it.each([[[]], [["--track"]]])(
    "takes a box in a header and a cell, a drawing's run and a section break's mark (%j)",
    async (how) => {
      const boxed = `<w:p>${boxRun(`<w:p>${run("Hold the rope.", "de-DE")}</w:p>`)}</w:p>`;
      const lang = '<w:lang w:val="de-DE"/>';
      const drawn = groupRun([]).replace("<w:r>", `<w:r><w:rPr><w:noProof/>${lang}</w:rPr>`);
      const table = `<w:tbl><w:tblPr/><w:tblGrid><w:gridCol w:w="4000"/></w:tblGrid><w:tr><w:tc><w:tcPr><w:tcW w:w="4000" w:type="dxa"/></w:tcPr>${boxed}</w:tc></w:tr></w:tbl>`;
      const title = "<w:p><w:r><w:t>Slipway rules</w:t></w:r></w:p>";
      const page = '<w:pgSz w:w="11906" w:h="16838"/>';
      const file = wordFileWithParts(
        "Rope.docx",
        `${table}<w:p>${drawn}</w:p><w:p><w:pPr><w:rPr>${lang}</w:rPr><w:sectPr>${page}</w:sectPr></w:pPr></w:p><w:p>${run("Mind the step.", "en-GB")}</w:p><w:sectPr><w:headerReference w:type="default" r:id="rIdTop"/>${page}</w:sectPr>`,
        [{ id: "rIdTop", file: "header9.xml", kind: "header", blocks: `${title}${boxed}` }],
      );
      editStyles(file, (xml) => xml.replace('<w:lang w:val="en-US"', '<w:lang w:val="de-DE"'));
      const said = await relabelled(file, (t) => t.replace(/language "de-DE/u, 'language "en-GB'), ...how);
      expect(said).toContain("3 runs and 1 paragraph mark that named de-DE now name en-GB");
      expect(langs(file, "en-GB")).toBe(4);
      expect(mainXml(file, "/word/header9.xml")).toContain('<w:lang w:val="en-GB"/>');
    },
  );
});
