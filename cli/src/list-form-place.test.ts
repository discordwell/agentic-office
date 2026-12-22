// A list typed in a form of its own stands where the list its items come from, or the list beside it, stands: only the
// number's form changes, so its items keep that list's indent. a) to c) typed in place of three numbered items' ⟨1.⟩,
// and a new "- a) …" line after them; the new line's receipt names the style it takes. On items numbered by their
// style, as Word writes List Number, and by each item's own numbering, as other tools write a template's.
import { afterEach, describe, expect, it } from "vitest";
import { runAo } from "./cli.ts";
import { editBody, removeCopies, reopenedLines } from "./testing/files.ts";
import { editStyles, mainXml, wordFile } from "./testing/word.ts";

afterEach(removeCopies);

const para = (text: string, ppr = ""): string =>
  `<w:p>${ppr === "" ? "" : `<w:pPr>${ppr}</w:pPr>`}<w:r><w:t xml:space="preserve">${text}</w:t></w:r></w:p>`;

const TASKS = ["Open bookings.", "Confirm rooms.", "Send invoices."];

/** Three tasks in List Number, numbered by the style or item by item, between a heading and a closing line. */
function tasks(numbered: "by its style" | "item by item"): string {
  const own =
    numbered === "by its style" ? "" : '<w:numPr><w:ilvl w:val="0"/><w:numId w:val="2"/></w:numPr>';
  const file = wordFile(
    "Tasks.docx",
    [
      para("Tasks", '<w:pStyle w:val="Heading1"/>'),
      ...TASKS.map((t) => para(t, `<w:pStyle w:val="ListNumber"/>${own}`)),
      para("Closing words."),
    ].join(""),
  );
  if (numbered === "item by item")
    editStyles(file, (xml) =>
      xml.replace(
        /(<w:style [^>]*w:styleId="ListNumber"[^>]*>[\s\S]*?)<w:numPr>[\s\S]*?<\/w:numPr>/u,
        "$1",
      ),
    );
  return file;
}

const first = (re: RegExp, text: string): string | undefined => re.exec(text)?.[1];

/** The paragraph whose words, over its runs, hold `words`. */
const paragraph = (file: string, words: string): string =>
  [...mainXml(file).matchAll(/<w:p\b[\s\S]*?<\/w:p>/gu)]
    .map((m) => m[0])
    .find((p) => p.replace(/<[^>]+>/gu, "").includes(words)) ?? "";

/** The left indent that level 0 of a paragraph's list gives it: the list of its own numPr, else its style's. */
function listIndent(file: string, words: string): string | undefined {
  const p = paragraph(file, words);
  const style = first(/<w:pStyle w:val="([^"]+)"\/>/u, p) ?? "";
  const styled =
    first(
      new RegExp(`(<w:style [^>]*w:styleId="${style}"[\\s\\S]*?</w:style>)`, "u"),
      mainXml(file, "/word/styles.xml"),
    ) ?? "";
  const numId =
    first(/<w:numId w:val="(\d+)"\/>/u, p) ?? first(/<w:numId w:val="(\d+)"\/>/u, styled);
  const numbering = mainXml(file, "/word/numbering.xml");
  const abs = first(
    new RegExp(`<w:num w:numId="${numId}">[\\s\\S]*?<w:abstractNumId w:val="(\\d+)"/>`, "u"),
    numbering,
  );
  const def =
    first(
      new RegExp(`(<w:abstractNum w:abstractNumId="${abs}"[^>]*>[\\s\\S]*?</w:abstractNum>)`, "u"),
      numbering,
    ) ?? "";
  return first(/<w:lvl w:ilvl="0"[^>]*>[\s\S]*?<w:ind w:left="(\d+)"/u, def);
}

const shown = (lines: readonly string[], words: readonly string[]): (string | undefined)[] =>
  words.map((w) =>
    lines.find((l) => l.includes(w))?.replace(/^\{[0-9a-z]{6}\} (?:\[[^\]]*\] )?/u, ""),
  );

describe.each(["by its style", "item by item"] as const)("tasks numbered %s", (n) => {
  it("typed a) to c) in place of their numbers keep their list's indent", async () => {
    const file = tasks(n);
    const indent = listIndent(file, TASKS[0] as string);
    expect(indent).toBeDefined();
    await runAo(["open", file], {});
    editBody(file, (ls) =>
      ls.map((l) => {
        const k = TASKS.findIndex((t) => l.includes(`⟩ ${t}`));
        return k < 0 ? l : l.replace(/⟨[^⟩]*⟩/u, `${"abc"[k]})`);
      }),
    );
    expect((await runAo(["save", file], {})).exit).toBe(0);
    expect(shown(await reopenedLines(file), TASKS)).toEqual(
      TASKS.map((t, k) => `- ⟨${"abc"[k]})⟩ ${t}`),
    );
    expect(TASKS.map((t) => listIndent(file, t))).toEqual(TASKS.map(() => indent));
  });

  it("a new line typed - a) after them keeps their list's indent, and its receipt names its style", async () => {
    const file = tasks(n);
    const indent = listIndent(file, TASKS[0] as string);
    expect(indent).toBeDefined();
    await runAo(["open", file], {});
    editBody(file, (ls) =>
      ls.flatMap((l) => (l.includes(TASKS[2] as string) ? [l, "- a) Bring the forms."] : [l])),
    );
    const r = await runAo(["save", file], {});
    expect(r.exit).toBe(0);
    expect(shown(await reopenedLines(file), ["Bring the forms."])).toEqual([
      "- ⟨a)⟩ Bring the forms.",
    ]);
    expect(listIndent(file, "Bring the forms.")).toBe(indent);
    // The style the line has in the file, by its name.
    const id = first(/<w:pStyle w:val="([^"]+)"\/>/u, paragraph(file, "Bring the forms."));
    const name = first(
      new RegExp(`<w:style [^>]*w:styleId="${id}"[^>]*><w:name w:val="([^"]+)"/>`, "u"),
      mainXml(file, "/word/styles.xml"),
    );
    expect(r.text).toContain(`new line "Bring the forms." (item a) · ${name})`);
  });
});
