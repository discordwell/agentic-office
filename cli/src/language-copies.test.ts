// Word writes a run's Latin language in w:lang's East Asian and complex-script slots too, where it checks no text. Such
// a copy goes with the language it copies, whether the document's changes, a mark is taken off, or a line, some words
// or a style take another; a Japanese or an Arabic tag in those slots is that script's own and stays.
import { chmodSync, readFileSync, writeFileSync } from "node:fs";
import { join } from "node:path";
import { afterEach, describe, expect, it } from "vitest";
import { runAo } from "./cli.ts";
import { removeCopies } from "./testing/files.ts";
import { editStyles, mainXml, wordFile } from "./testing/word.ts";

afterEach(removeCopies);

const run = (text: string, lang = ""): string =>
  `<w:r>${lang === "" ? "" : `<w:rPr><w:lang ${lang}/></w:rPr>`}<w:t xml:space="preserve">${text}</w:t></w:r>`;
const para = (...runs: string[]): string => `<w:p>${runs.join("")}</w:p>`;
const TWICE = 'w:val="de-DE" w:eastAsia="de-DE"';

const RUNS = [
  para(run("Der Steg ist offen.", TWICE)),
  para(run("Die Pumpe steht hinten.", 'w:eastAsia="de-DE"')),
  para(run("Bitte absperren.", 'w:val="de-DE" w:bidi="de-DE"')),
  para(run("Un mot en français.", 'w:val="fr-FR" w:eastAsia="de-DE"')),
  para(run("Mit eigenen Schriften.", 'w:val="de-DE" w:eastAsia="ja-JP" w:bidi="ar-SA"')),
].join("");
const MARK = `<w:p><w:pPr><w:rPr><w:lang w:eastAsia="de-DE"/></w:rPr></w:pPr>${run("Bis morgen.")}</w:p>`;

/** A file of `body` with the default's w:lang `lang` and Normal's own `normal`. */
function marked(body: string, lang: string, normal = ""): string {
  const file = wordFile("Aushang.docx", body);
  editStyles(file, (xml) =>
    xml
      .replace(/<w:lang [^>]*\/>/u, `<w:lang ${lang}/>`)
      .replace(
        '<w:name w:val="Normal"/><w:qFormat/>',
        `<w:name w:val="Normal"/><w:qFormat/>${normal === "" ? "" : `<w:rPr><w:lang ${normal}/></w:rPr>`}`,
      ),
  );
  return file;
}

/** The folder's file `name` with its text put through `edit`. */
function rewrite(file: string, name: string, edit: (text: string) => string): void {
  const path = join(`${file}.ao`, name);
  chmodSync(path, 0o644);
  const text = readFileSync(path, "utf8");
  const next = edit(text);
  expect(next).not.toBe(text);
  writeFileSync(path, next);
}

const styleLines = (file: string): string[] =>
  readFileSync(join(`${file}.ao`, "styles.md"), "utf8")
    .split("\n")
    .filter((l) => l.startsWith("no marker"));

/** Each w:lang of a part, its attributes as written. */
const langs = (file: string, part?: string): string[] =>
  [...mainXml(file, part).matchAll(/<w:lang ([^>]*)\/>/gu)].map((m) => m[1] ?? "");
const STYLES = "/word/styles.xml";

async function saved(file: string, ...flags: string[]): Promise<string> {
  const out = await runAo(["save", file, ...flags], {});
  expect(out.text).not.toMatch(/Not written|Not saved/u);
  expect(out.exit).toBe(0);
  return out.text;
}

describe("a Latin language in the slots of other scripts", () => {
  it("goes with the document's language in the default, the styles, the runs and the marks", async () => {
    const file = marked(RUNS + MARK, `${TWICE} w:bidi="ar-SA"`, TWICE);
    await runAo(["open", file], {});
    rewrite(file, "styles.md", (t) => t.replace('language "de-DE"', 'language "en-GB"'));
    const text = await saved(file);
    expect(text).toContain(
      "the default, 1 style, 5 runs and 1 paragraph mark that named de-DE now name en-GB",
    );
    const both = 'w:val="en-GB" w:eastAsia="en-GB"';
    expect(langs(file, STYLES)).toEqual([`${both} w:bidi="ar-SA"`, both]);
    expect(langs(file)).toEqual([
      both,
      'w:eastAsia="en-GB"',
      'w:val="en-GB" w:bidi="en-GB"',
      'w:val="fr-FR" w:eastAsia="en-GB"',
      'w:val="en-GB" w:eastAsia="ja-JP" w:bidi="ar-SA"',
      'w:eastAsia="en-GB"',
    ]);
  });

  it("is recorded with the run's change in a tracked save", async () => {
    const file = marked(para(run("Der Steg ist offen.", TWICE)), TWICE);
    const by = ["--track", "--author", "Ingrid Tarn"];
    await runAo(["open", file, ...by], {});
    rewrite(file, "styles.md", (t) => t.replace('language "de-DE"', 'language "en-GB"'));
    await saved(file, ...by);
    expect(mainXml(file)).toMatch(
      /<w:rPr><w:lang w:val="en-GB" w:eastAsia="en-GB"\/><w:rPrChange [^>]*><w:rPr><w:lang w:val="de-DE" w:eastAsia="de-DE"\/><\/w:rPr><\/w:rPrChange><\/w:rPr>/u,
    );
  });

  it("gives way to the East Asian language the same change names", async () => {
    const file = marked(
      para(run("Der Steg ist offen. ", TWICE), run("桟橋は開いています。")),
      TWICE,
    );
    await runAo(["open", file], {});
    rewrite(file, "styles.md", (t) => t.replace(/language "[^"]*"/u, 'language "en-GB, ja-JP"'));
    await saved(file);
    const both = 'w:val="en-GB" w:eastAsia="ja-JP"';
    expect(langs(file, STYLES)).toEqual([both]);
    expect(langs(file)).toEqual([both]);
  });

  it("goes off with the mark taken out of the also marked item", async () => {
    const file = marked(RUNS, 'w:val="en-GB" w:eastAsia="en-US" w:bidi="ar-SA"', TWICE);
    await runAo(["open", file], {});
    rewrite(file, "styles.md", (t) => t.replace(/also marked "[^"]*"/u, 'also marked "fr-FR (1 run)"'));
    await saved(file);
    expect(langs(file, STYLES)).toEqual(['w:val="en-GB" w:eastAsia="en-US" w:bidi="ar-SA"']);
    expect(langs(file)).toEqual([
      'w:val="fr-FR"',
      'w:eastAsia="ja-JP" w:bidi="ar-SA"',
    ]);
  });

  it("goes with the language of a line and of some words", async () => {
    const file = marked(
      [
        para(run("Der Steg ist offen.", TWICE)),
        para(run("Die Pumpe steht hinten.", TWICE)),
        para(run("Mit Japanisch.", 'w:val="de-DE" w:eastAsia="ja-JP"')),
      ].join(""),
      'w:val="en-GB"',
    );
    await runAo(["open", file], {});
    rewrite(file, "body.md", (t) =>
      t
        .replace("[lang de-DE] Der Steg", "[lang nl-NL] Der Steg")
        .replace("[lang de-DE] Die", "Die")
        .replace("[lang de-DE] Mit", "[lang nl-NL] Mit"),
    );
    await saved(file);
    expect(langs(file)).toEqual([
      'w:val="nl-NL" w:eastAsia="nl-NL"',
      'w:val="nl-NL" w:eastAsia="ja-JP"',
    ]);
  });

  it("is named once on a style's line and goes with the style's language", async () => {
    const file = marked(para(run("桟橋は"), run("offen.")), 'w:val="en-GB"', TWICE);
    await runAo(["open", file], {});
    const [normal = ""] = styleLines(file);
    expect(normal.match(/lang de-DE/gu)).toHaveLength(1);
    rewrite(file, "styles.md", (t) => t.replace("· lang de-DE ·", "· lang nl-NL ·"));
    expect(await saved(file)).toContain("lang de-DE → lang nl-NL");
    expect(langs(file, STYLES)).toEqual(['w:val="en-GB"', 'w:val="nl-NL" w:eastAsia="nl-NL"']);
  });
});
