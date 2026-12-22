// A paragraph told not to keep with the next, w:keepNext off, under a style that keeps, as other programs write their
// headings: its line says so, so a heading that ends a page is no riddle, and the save takes the words off or puts
// them on. A paragraph whose style does not keep either says nothing.
import { afterEach, describe, expect, it } from "vitest";
import { runAo } from "./cli.ts";
import { bodyLines, editBody, removeCopies, reopenedLines } from "./testing/files.ts";
import { run } from "./testing/toc.ts";
import { mainXml, wordFile } from "./testing/word.ts";

afterEach(removeCopies);

const OFF = '<w:keepNext w:val="0"/>';
const styled = (text: string, props: string): string => `<w:p><w:pPr>${props}</w:pPr>${run(text)}</w:p>`;
const file = (): string =>
  wordFile(
    "Kiln notes.docx",
    [
      styled("Glazes", `<w:pStyle w:val="Heading1"/>${OFF}`),
      styled("Ash glaze wants a slow cooling.", OFF),
      styled("Clays", '<w:pStyle w:val="Heading1"/>'),
      styled("Red clay is dug in June.", ""),
    ].join(""),
  );
const words = (lines: readonly string[]): string[] =>
  lines.filter((l) => /Glazes|Ash glaze|Clays|Red clay/u.test(l)).map((l) => l.replace(/^\{\w{6}\} /u, ""));
/** The paragraph properties of the paragraph that holds these words. */
const propsOf = (f: string, text: string): string =>
  mainXml(f).split("<w:p>").find((p) => p.includes(text))?.split("</w:pPr>")[0] ?? "";

describe("a paragraph told not to keep with the next", () => {
  it("says so on its line where its style keeps, and nowhere else", async () => {
    const f = file();
    await runAo(["open", f], {});
    expect(words(bodyLines(f))).toEqual([
      "[not kept with next] # Glazes",
      "Ash glaze wants a slow cooling.",
      "# Clays",
      "Red clay is dug in June.",
    ]);
  });

  it("keeps as its style does once the words are taken off, and not once they are put on", async () => {
    const f = file();
    await runAo(["open", f], {});
    editBody(f, (lines) =>
      lines.map((l) => l.replace("[not kept with next] # Glazes", "# Glazes").replace("# Clays", "[not kept with next] # Clays")),
    );
    const saved = await runAo(["save", f], {});
    expect(saved.exit, saved.text).toBe(0);
    expect({ glazes: propsOf(f, "Glazes").includes(OFF), clays: propsOf(f, "Clays").includes(OFF) }).toEqual({
      glazes: false,
      clays: true,
    });
    expect(words(await reopenedLines(f)).filter((l) => l.includes("#"))).toEqual(["# Glazes", "[not kept with next] # Clays"]);
  });
});
