// A style's own language on its line in styles.md: a style marked in another language than the document's shows it
// among its look words as lang nl-NL, the word a line of body.md takes; written there it sets the style's own
// language, in the w:lang slot of its kind, and taken off it takes the style's own off, so its text follows the
// document's. The properties line's "also marked" item counts what is left.
import { chmodSync, readFileSync, writeFileSync } from "node:fs";
import { join } from "node:path";
import { afterEach, describe, expect, it } from "vitest";
import { runAo } from "./cli.ts";
import { removeCopies } from "./testing/files.ts";
import { editStyles, mainXml, wordFile } from "./testing/word.ts";

afterEach(removeCopies);

const run = (text: string, lang?: string): string =>
  `<w:r>${lang === undefined ? "" : `<w:rPr><w:lang ${lang}/></w:rPr>`}<w:t xml:space="preserve">${text}</w:t></w:r>`;
const para = (style: string | null, ...runs: string[]): string =>
  `<w:p>${style === null ? "" : `<w:pPr><w:pStyle w:val="${style}"/></w:pPr>`}${runs.join("")}</w:p>`;

/** A short notice whose Normal and first heading style are marked `lang` (attributes), and one run it-IT. */
function marked(lang: string): string {
  const file = wordFile(
    "Store.docx",
    [
      para("Heading1", run("Cycle store")),
      para(null, run("Chain each frame to the rail.")),
      para(null, run("Lamps off before you go."), run(" Grazie a tutti.", 'w:val="it-IT"')),
    ].join(""),
  );
  editStyles(file, (xml) =>
    xml
      .replace(
        '<w:name w:val="Normal"/><w:qFormat/>',
        `<w:name w:val="Normal"/><w:qFormat/><w:rPr><w:lang ${lang}/></w:rPr>`,
      )
      .replace('<w:szCs w:val="32"/></w:rPr>', `<w:szCs w:val="32"/><w:lang ${lang}/></w:rPr>`),
  );
  return file;
}

const stylesText = (file: string): string =>
  readFileSync(join(`${file}.ao`, "styles.md"), "utf8");
const lineOf = (file: string, start: RegExp): string =>
  stylesText(file)
    .split("\n")
    .find((l) => start.test(l)) ?? "";
const NORMAL = /^no marker +Normal /u;
const HEADING = /^# +Heading 1 /u;
const PROPS = /^File properties: /u;

/** styles.md with each line `edit` gives. */
function editLines(file: string, edit: (line: string) => string): void {
  const path = join(`${file}.ao`, "styles.md");
  chmodSync(path, 0o644);
  writeFileSync(path, readFileSync(path, "utf8").split("\n").map(edit).join("\n"));
}

/** The w:style of `id` as the saved file holds it. */
const styleXml = (file: string, id: string): string =>
  new RegExp(`<w:style [^>]*w:styleId="${id}".*?</w:style>`, "u").exec(
    mainXml(file, "/word/styles.xml"),
  )?.[0] ?? "";

describe("a style's own language on its line", () => {
  it("shows among its look words, and the first lines name the word", async () => {
    const file = marked('w:val="nl-NL"');
    expect((await runAo(["open", file], {})).exit).toBe(0);
    expect(lineOf(file, NORMAL)).toMatch(/^no marker +Normal · Calibri 11 · lang nl-NL · /u);
    expect(lineOf(file, HEADING)).toContain(" bold · lang nl-NL · ");
    expect(stylesText(file).split("\n")[1]).toContain(" · lang xx-XX · ");
    expect(lineOf(file, PROPS)).toMatch(/also marked "nl-NL \(2 styles\), it-IT \(1 run\)"$/u);
  });

  it("shows no language on the line of a style marked with the document's own", async () => {
    const file = marked('w:val="en-US"');
    await runAo(["open", file], {});
    expect(lineOf(file, NORMAL)).not.toContain("lang");
    expect(lineOf(file, HEADING)).not.toContain("lang");
  });
});

describe("writing a style's language on its line", () => {
  it("sets the style's own language, and the also marked item follows", async () => {
    const file = marked('w:val="nl-NL"');
    await runAo(["open", file], {});
    editLines(file, (l) => (NORMAL.test(l) ? l.replace("lang nl-NL", "lang en-GB") : l));
    const saved = await runAo(["save", file], {});
    expect(saved.exit).toBe(0);
    expect(saved.text).toContain('style "Normal": face lang nl-NL → lang en-GB');
    expect(styleXml(file, "Normal")).toContain('<w:rPr><w:lang w:val="en-GB"/></w:rPr>');
    expect(styleXml(file, "Heading1")).toContain('<w:lang w:val="nl-NL"/>');
    await runAo(["open", file, "--fresh"], {});
    expect(lineOf(file, NORMAL)).toContain(" · lang en-GB · ");
    expect(lineOf(file, PROPS)).toMatch(
      /also marked "en-GB \(1 style\), nl-NL \(1 style\), it-IT \(1 run\)"$/u,
    );
  });

  it("takes the word written beside the one the line showed", async () => {
    const file = marked('w:val="nl-NL"');
    await runAo(["open", file], {});
    editLines(file, (l) =>
      NORMAL.test(l) ? l.replace(/ · (\d+ lines?)$/u, " · lang en-US · $1") : l,
    );
    expect((await runAo(["save", file], {})).exit).toBe(0);
    expect(styleXml(file, "Normal")).toContain('<w:lang w:val="en-US"/>');
    expect(styleXml(file, "Normal")).not.toContain("nl-NL");
  });

  it("puts an East Asian language in its slot, and takes off the one the line names no more", async () => {
    const file = marked('w:val="nl-NL"');
    await runAo(["open", file], {});
    editLines(file, (l) => (HEADING.test(l) ? l.replace("lang nl-NL", "lang ja-JP") : l));
    expect((await runAo(["save", file], {})).exit).toBe(0);
    expect(styleXml(file, "Heading1")).toContain('<w:lang w:eastAsia="ja-JP"/>');
  });

  it("refuses a lang word that names no language tag, and names the form", async () => {
    const file = marked('w:val="nl-NL"');
    await runAo(["open", file], {});
    const bytes = readFileSync(file);
    editLines(file, (l) => (NORMAL.test(l) ? l.replace("lang nl-NL", "lang en GB") : l));
    const saved = await runAo(["save", file], {});
    expect(saved.exit).toBe(1);
    expect(saved.text).toContain("lang en GB is not written: write a language as lang es-ES");
    expect(readFileSync(file).equals(bytes)).toBe(true);
  });
});

describe("taking a style's language off its line", () => {
  it("takes the style's own language off, so its words follow the document's", async () => {
    const file = marked('w:val="nl-NL"');
    await runAo(["open", file], {});
    editLines(file, (l) => l.replace(" · lang nl-NL · ", " · "));
    const saved = await runAo(["save", file], {});
    expect(saved.exit).toBe(0);
    expect(saved.text).toContain("lang nl-NL → no language of its own");
    expect(styleXml(file, "Normal")).not.toContain("<w:lang");
    expect(styleXml(file, "Heading1")).not.toContain("<w:lang");
    expect(styleXml(file, "Heading1")).toContain('<w:szCs w:val="32"/></w:rPr>');
    await runAo(["open", file, "--fresh"], {});
    expect(lineOf(file, PROPS)).toMatch(/language "en-US" · also marked "it-IT \(1 run\)"$/u);
  });

  it("writes the style directly in a tracked save, and says so", async () => {
    const file = marked('w:val="nl-NL"');
    await runAo(["open", file, "--track"], {});
    editLines(file, (l) => l.replace(" · lang nl-NL · ", " · "));
    const saved = await runAo(["save", file, "--track"], {});
    expect(saved.exit).toBe(0);
    expect(saved.text).toContain(
      "Word has no tracked form for a style, so this was written directly",
    );
    const styles = mainXml(file, "/word/styles.xml");
    expect(styles).not.toContain("nl-NL");
    expect(styles).not.toContain("w:rPrChange");
  });
});
