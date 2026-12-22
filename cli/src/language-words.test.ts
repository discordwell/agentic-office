// The language some words or a whole paragraph are checked in, as a look word: a line whose words a run marks in a
// language its styles do not give shows [lang es-ES], and words inside a line show it in a span, [words]{lang fr-FR}.
// Written or taken off there, it sets or takes off the runs' own w:lang, its East Asian and complex-script slots kept.
import { chmodSync, readFileSync, writeFileSync } from "node:fs";
import { join } from "node:path";
import { afterEach, describe, expect, it } from "vitest";
import { runAo } from "./cli.ts";
import { bodyLines, editBody, removeCopies } from "./testing/files.ts";
import { editStyles, mainXml, wordFile } from "./testing/word.ts";

afterEach(removeCopies);

const run = (text: string, lang?: string): string =>
  `<w:r>${lang === undefined ? "" : `<w:rPr><w:lang ${lang}/></w:rPr>`}<w:t xml:space="preserve">${text}</w:t></w:r>`;
const para = (...runs: string[]): string => `<w:p>${runs.join("")}</w:p>`;

/** A sign in two languages: the document's en-US, one line es-ES with its letters' kerning, two words of another es-ES. */
const sign = (): string =>
  wordFile(
    "Sign.docx",
    [
      para(run("The shop opens at nine.")),
      para(
        '<w:r><w:rPr><w:kern w:val="28"/><w:lang w:val="es-ES"/></w:rPr><w:t xml:space="preserve">la tienda abre a las nueve.</w:t></w:r>',
      ),
      para(run("Bring a bag, ", 'w:val="en-US"'), run("por favor", 'w:val="es-ES"'), run(".")),
    ].join(""),
  );

const lineOf = (file: string, words: string): string =>
  bodyLines(file).find((l) => l.includes(words)) ?? "";
/** Each w:lang of the body, as written. */
const langs = (file: string): string[] => mainXml(file).match(/<w:lang [^>]*\/>/gu) ?? [];

describe("a paragraph's or some words' language, shown", () => {
  it("shows a language its styles do not give on the line or on the words", async () => {
    const file = sign();
    expect((await runAo(["open", file], {})).exit).toBe(0);
    expect(lineOf(file, "la tienda")).toMatch(/\[lang es-ES\] la tienda abre a las nueve\.$/u);
    expect(lineOf(file, "Bring a bag")).toMatch(/ Bring a bag, \[por favor\]\{lang es-ES\}\.$/u);
    expect(lineOf(file, "The shop")).not.toContain("lang");
  });

  it("shows nothing new in a file whose runs carry the document's language", async () => {
    const file = wordFile(
      "Plain.docx",
      para(run("One tongue ", 'w:val="en-US"'), run("only.", 'w:val="en-US" w:eastAsia="zh-CN"')),
    );
    await runAo(["open", file], {});
    expect(bodyLines(file).join("\n")).not.toContain("lang");
  });
});

describe("a paragraph's or some words' language, written", () => {
  it("sets a line's runs to the language written in its [ ] and takes only it off where it goes", async () => {
    const file = sign();
    await runAo(["open", file], {});
    editBody(file, (lines) =>
      lines.map((l) =>
        l.includes("The shop")
          ? l.replace("The shop", "[lang es-ES] The shop")
          : l.replace("[lang es-ES] la tienda", "la tienda"),
      ),
    );
    const saved = await runAo(["save", file], {});
    expect(saved.exit).toBe(0);
    const main = mainXml(file);
    expect(main).toMatch(/<w:lang w:val="es-ES"\/><\/w:rPr><w:t[^>]*>The shop opens at nine\./u);
    expect(main).toMatch(/<w:r><w:rPr><w:kern w:val="28"\/><\/w:rPr><w:t[^>]*>la tienda/u);
    await runAo(["open", file, "--fresh"], {});
    expect(lineOf(file, "The shop")).toMatch(/\[lang es-ES\] The shop opens at nine\.$/u);
    expect(lineOf(file, "la tienda")).not.toContain("lang");
  });

  it("sets some words' language from a span and keeps the run's other slots", async () => {
    const file = wordFile(
      "Slots.docx",
      para(run("Use the side door.", 'w:val="en-US" w:eastAsia="zh-CN"')),
    );
    await runAo(["open", file], {});
    editBody(file, (lines) =>
      lines.map((l) => l.replace("side door", "[side door]{lang fr-FR}")),
    );
    expect((await runAo(["save", file], {})).exit).toBe(0);
    expect(langs(file)).toEqual([
      '<w:lang w:val="en-US" w:eastAsia="zh-CN"/>',
      '<w:lang w:val="fr-FR" w:eastAsia="zh-CN"/>',
      '<w:lang w:val="en-US" w:eastAsia="zh-CN"/>',
    ]);
  });

  it("shows and sets East Asian words' language in the slot that checks them", async () => {
    const file = wordFile(
      "Notice.docx",
      para(run("会議は九時です。", 'w:val="en-US" w:eastAsia="ja-JP"')),
    );
    await runAo(["open", file], {});
    expect(lineOf(file, "会議")).toMatch(/\[lang ja-JP\] 会議は九時です。$/u);
    editBody(file, (lines) => lines.map((l) => l.replace("[lang ja-JP]", "[lang ko-KR]")));
    expect((await runAo(["save", file], {})).exit).toBe(0);
    expect(langs(file)).toEqual(['<w:lang w:val="en-US" w:eastAsia="ko-KR"/>']);
    await runAo(["open", file, "--fresh"], {});
    editBody(file, (lines) => lines.map((l) => l.replace("[lang ko-KR] ", "")));
    expect((await runAo(["save", file], {})).exit).toBe(0);
    expect(langs(file)).toEqual(['<w:lang w:val="en-US"/>']);
  });

  it("records a tracked save's language change as a run property change", async () => {
    const file = sign();
    await runAo(["open", file, "--track"], {});
    editBody(file, (lines) =>
      lines.map((l) => l.replace("[lang es-ES] la tienda", "[lang ca-ES] la tienda")),
    );
    const saved = await runAo(["save", file, "--track"], {});
    expect(saved.exit).toBe(0);
    expect(mainXml(file)).toMatch(
      /<w:rPr><w:kern w:val="28"\/><w:lang w:val="ca-ES"\/><w:rPrChange w:id="\d+" w:author="[^"]*" w:date="[^"]*"><w:rPr><w:kern w:val="28"\/><w:lang w:val="es-ES"\/><\/w:rPr><\/w:rPrChange><\/w:rPr><w:t[^>]*>la tienda/u,
    );
    expect(mainXml(file).match(/<w:rPrChange /gu)).toHaveLength(1);
  });

  it("refuses a language that is no language tag and names the form", async () => {
    const file = sign();
    await runAo(["open", file], {});
    editBody(file, (lines) =>
      lines.map((l) => l.replace("The shop", "[lang es ES] The shop")),
    );
    const saved = await runAo(["save", file], {});
    expect(saved.exit).toBe(1);
    expect(saved.text).toContain("[lang es ES] is not written: write a language as lang es-ES");
  });
});

describe("a language written on words and the styles' language taken off in one save", () => {
  it("keeps the words written in the language the styles gave", async () => {
    const file = wordFile("Hall.docx", para(run("Fold the chairs after use.")));
    editStyles(file, (xml) =>
      xml.replace(
        '<w:name w:val="Normal"/><w:qFormat/>',
        '<w:name w:val="Normal"/><w:qFormat/><w:rPr><w:lang w:val="nl-NL"/></w:rPr>',
      ),
    );
    await runAo(["open", file], {});
    editBody(file, (lines) => lines.map((l) => l.replace("the chairs", "[the chairs]{lang nl-NL}")));
    const styles = join(`${file}.ao`, "styles.md");
    chmodSync(styles, 0o644);
    writeFileSync(styles, readFileSync(styles, "utf8").replace(/ · also marked "[^"]*"/u, ""));
    expect((await runAo(["save", file], {})).exit).toBe(0);
    expect(langs(file)).toEqual(['<w:lang w:val="nl-NL"/>']);
    expect(mainXml(file)).toMatch(/<w:lang w:val="nl-NL"\/><\/w:rPr><w:t[^>]*>the chairs<\/w:t>/u);
    await runAo(["open", file, "--fresh"], {});
    expect(lineOf(file, "Fold")).toMatch(/Fold \[the chairs\]\{lang nl-NL\} after use\.$/u);
  });
});

describe("a language named by its name and not its tag", () => {
  it.each([
    ["[lang German] The shop", "[lang German] is not written: write a language as lang de-DE, its language tag."],
    ["The [shop]{lang English}", "a language as lang en-US, its language tag"],
  ])("is not written, with its tag to write: %s", async (typed, told) => {
    const file = sign();
    await runAo(["open", file], {});
    editBody(file, (lines) => lines.map((l) => l.replace("The shop", typed)));
    const saved = await runAo(["save", file], {});
    expect(saved.exit).toBe(1);
    expect(saved.text).toContain(told);
    expect(langs(file).join("")).not.toMatch(/German|English/u);
  });

  it("is no word of a line where a file holds it, and an edit of the line leaves it", async () => {
    const file = wordFile("Sign.docx", para(run("The shop opens at nine.", 'w:val="English"')));
    await runAo(["open", file], {});
    expect(lineOf(file, "The shop")).toMatch(/\} The shop opens at nine\.$/u);
    editBody(file, (lines) => lines.map((l) => l.replace("nine", "ten")));
    expect((await runAo(["save", file], {})).exit).toBe(0);
    expect(mainXml(file)).toContain("The shop opens at ten.");
    expect(langs(file)).toEqual(['<w:lang w:val="English"/>']);
  });
});
