// The document's language, as Word's Set Proofing Language for the whole document sets it: styles.md's last line
// shows it beside the file's properties, and new words between its quotes change the default, each style and each run
// that carried the old one; a run marked in another language keeps its own. Tracked, the runs' change is recorded.
import { chmodSync, readFileSync, writeFileSync } from "node:fs";
import { join } from "node:path";
import { afterEach, describe, expect, it } from "vitest";
import { runAo } from "./cli.ts";
import { copied, removeCopies } from "./testing/files.ts";
import { editStyles, mainXml, wordFile } from "./testing/word.ts";

afterEach(removeCopies);

const run = (text: string, lang?: string): string =>
  `<w:r>${lang === undefined ? "" : `<w:rPr><w:lang w:val="${lang}"/></w:rPr>`}<w:t xml:space="preserve">${text}</w:t></w:r>`;
const BODY = [
  `<w:p>${run("The colour of the beer.")}</w:p>`,
  `<w:p>${run("Marked as the default: ", "en-GB")}${run("the flavour wheel.", "en-GB")}</w:p>`,
  `<w:p>${run("Un mot en français.", "fr-FR")}</w:p>`,
].join("");

/** A file in British English: its default and its Normal style say en-GB, two runs carry a copy, one is French. */
function british(): string {
  const file = wordFile("Guide.docx", BODY);
  editStyles(file, (xml) =>
    xml
      .replace('<w:lang w:val="en-US"', '<w:lang w:val="en-GB"')
      .replace(
        '<w:name w:val="Normal"/><w:qFormat/>',
        '<w:name w:val="Normal"/><w:qFormat/><w:rPr><w:lang w:val="en-GB"/></w:rPr>',
      ),
  );
  return file;
}

const stylesPath = (file: string): string => join(`${file}.ao`, "styles.md");
const propsLine = (file: string): string =>
  readFileSync(stylesPath(file), "utf8")
    .split("\n")
    .find((l) => l.startsWith("File properties: ")) ?? "";

/** styles.md's properties line with its language written `to`. */
function writeLanguage(file: string, to: string): void {
  const path = stylesPath(file);
  chmodSync(path, 0o644);
  const text = readFileSync(path, "utf8");
  writeFileSync(path, text.replace(/language "[^"]*"/u, `language "${to}"`));
}

const langs = (xml: string): string[] =>
  [...xml.matchAll(/<w:lang w:val="([^"]*)"/gu)].map((m) => m[1] ?? "");

describe("the document's language", () => {
  it("shows the language and a save sets it on the default, the styles and the runs that carried it", async () => {
    const file = british();
    expect((await runAo(["open", file], {})).exit).toBe(0);
    expect(propsLine(file)).toContain('language "en-GB"');
    writeLanguage(file, "en-US");
    const saved = await runAo(["save", file], {});
    expect(saved.text).not.toMatch(/Not written|Not saved|cannot/u);
    expect(saved.exit).toBe(0);
    const styles = mainXml(file, "/word/styles.xml");
    expect(styles).toContain('<w:lang w:val="en-US" w:eastAsia="en-US" w:bidi="ar-SA"/>');
    expect(langs(styles)).not.toContain("en-GB");
    const main = mainXml(file);
    expect(langs(main).sort()).toEqual(["en-US", "en-US", "fr-FR"]);
    expect(main).not.toContain("w:rPrChange");
    const copy = copied(file, "copy.docx");
    await runAo(["open", copy], {});
    expect(propsLine(copy)).toContain('language "en-US"');
  });

  it("records the runs' change as Word tracks a format change, the default untracked", async () => {
    const file = british();
    await runAo(["open", file, "--track", "--author", "Mara Holtby"], {});
    writeLanguage(file, "en-US");
    const saved = await runAo(["save", file, "--track", "--author", "Mara Holtby"], {});
    expect(saved.exit).toBe(0);
    const main = mainXml(file);
    const changes = main.match(/<w:rPrChange [^>]*w:author="Mara Holtby"[^>]*>/gu) ?? [];
    expect(changes).toHaveLength(2);
    expect(main).toMatch(
      /<w:rPrChange [^>]*><w:rPr><w:lang w:val="en-GB"\/><\/w:rPr><\/w:rPrChange>/u,
    );
    expect(langs(mainXml(file, "/word/styles.xml"))).not.toContain("en-GB");
  });

  it("refuses a language that is not a tag, and names the form", async () => {
    const file = british();
    await runAo(["open", file], {});
    const bytes = readFileSync(file);
    writeLanguage(file, "American English");
    const saved = await runAo(["save", file], {});
    expect(saved.exit).toBe(1);
    expect(saved.text).toContain('"en-US"');
    expect(readFileSync(file).equals(bytes)).toBe(true);
  });

  it("shows the East Asian and the complex-script languages where the text holds such script", async () => {
    const file = wordFile(
      "Note.docx",
      [run("English words."), run("日本語の文です。"), run("שלום עולם")]
        .map((r) => `<w:p>${r}</w:p>`)
        .join(""),
    );
    editStyles(file, (xml) => xml.replace('w:eastAsia="en-US"', 'w:eastAsia="ja-JP"'));
    await runAo(["open", file], {});
    expect(propsLine(file)).toContain('language "en-US, ja-JP, ar-SA"');
  });

  it("puts each language in the slot of its kind and leaves the Latin text's", async () => {
    const file = wordFile(
      "Note.docx",
      [run("English words."), run("日本語の文です。"), run("שלום עולם")]
        .map((r) => `<w:p>${r}</w:p>`)
        .join(""),
    );
    await runAo(["open", file], {});
    writeLanguage(file, "ja-JP, he-IL");
    const saved = await runAo(["save", file], {});
    expect(saved.text).not.toMatch(/Not written|Not saved|cannot/u);
    expect(mainXml(file, "/word/styles.xml")).toContain(
      '<w:lang w:val="en-US" w:eastAsia="ja-JP" w:bidi="he-IL"/>',
    );
    const copy = copied(file, "copy.docx");
    await runAo(["open", copy], {});
    expect(propsLine(copy)).toContain('language "en-US, ja-JP, he-IL"');
  });

  it("gives a file whose default names no language the one written", async () => {
    const file = wordFile("Plain.docx", `<w:p>${run("Words.")}</w:p>`);
    editStyles(file, (xml) => xml.replace(/<w:lang [^>]*\/>/u, ""));
    await runAo(["open", file], {});
    expect(propsLine(file)).toContain('language ""');
    writeLanguage(file, "de-DE");
    expect((await runAo(["save", file], {})).exit).toBe(0);
    expect(mainXml(file, "/word/styles.xml")).toMatch(
      /<w:rPrDefault><w:rPr>.*<w:lang w:val="de-DE"\/><\/w:rPr><\/w:rPrDefault>/u,
    );
  });
});
