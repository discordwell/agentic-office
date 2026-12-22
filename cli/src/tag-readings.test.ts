// A line whose tag is taken off is saved in the style a line with no tag had, whatever style the save gives the lines
// round it, and a new line [like {anchor}] a line of a style its marker does not give takes that style and saves.
import { afterEach, describe, expect, it } from "vitest";
import { runAo } from "./cli.ts";
import { bodyLines, editBody, removeCopies } from "./testing/files.ts";
import { mainXml, withStyles, wordFile } from "./testing/word.ts";

afterEach(removeCopies);

const style = (id: string, name: string): string =>
  `<w:style w:type="paragraph" w:customStyle="1" w:styleId="${id}"><w:name w:val="${name}"/><w:basedOn w:val="Normal"/></w:style>`;
const STYLES = style("PlainA", "Plain A") + style("QuoteB", "Quote B") + style("NoteC", "Note C");
const p = (id: string, t: string): string =>
  `<w:p><w:pPr><w:pStyle w:val="${id}"/></w:pPr><w:r><w:t>${t}</w:t></w:r></w:p>`;

describe("a line's tag once saved", () => {
  it("taken off in the save that gives the other lines another style is the style no tag had", async () => {
    const file = wordFile(
      "Tags.docx",
      [p("PlainA", "One."), p("PlainA", "Two."), p("PlainA", "Three."), p("QuoteB", "Four.")].join(
        "",
      ),
    );
    withStyles(file, STYLES);
    await runAo(["open", file], {});
    // Three lines move to Note C, which then is what a line with no tag has; the fourth takes off its tag, which said
    // Plain A in the folder it was taken off in.
    editBody(file, (ls) =>
      ls.map((l) =>
        l
          .replace(/^(\{[0-9a-z]{6}\}) (One|Two|Three)\./u, "$1 [Note C] $2.")
          .replace("[Quote B] Four", "Four"),
      ),
    );
    const saved = await runAo(["save", file], {});
    expect(saved.exit, saved.text).toBe(0);
    expect(mainXml(file)).toMatch(/<w:pStyle w:val="PlainA"\/>(?:(?!<\/w:p>).)*Four\./u);
    expect(mainXml(file).match(/<w:pStyle w:val="NoteC"\/>/gu)).toHaveLength(3);
  });

  it("a new line like a line of another style takes that style, with the look its words give", async () => {
    const file = wordFile(
      "Like.docx",
      [p("PlainA", "One."), p("QuoteB", "Two."), p("PlainA", "Three.")].join(""),
    );
    withStyles(file, STYLES);
    await runAo(["open", file], {});
    const two = /^\{([0-9a-z]{6})\} \[Quote B\]/u.exec(
      bodyLines(file).find((l) => l.includes("Two")) ?? "",
    )?.[1];
    editBody(file, (ls) => [
      ...ls.filter((l) => l !== ""),
      `[like {${two ?? ""}} · page break before] Five.`,
      "",
    ]);
    const saved = await runAo(["save", file], {});
    expect(saved.exit).toBe(0);
    const five =
      /<w:p\b(?:(?!<\/w:p>).)*Five\.(?:(?!<\/w:p>).)*<\/w:p>/u.exec(mainXml(file))?.[0] ?? "";
    expect(five).toContain('<w:pStyle w:val="QuoteB"/>');
    expect(five).toMatch(/<w:pageBreakBefore(?: w:val="(?:1|true|on)")?\/>/u);
  });
});
