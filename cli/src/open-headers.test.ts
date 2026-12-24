// ao open prints a Word file's headers and footers with its body where they are a few lines, numbered as the file has
// them, so that who changes a revision or a date in the body sees the header that repeats it. Headers with no words,
// and those of many lines, are named by the guide alone.
import { afterEach, describe, expect, it } from "vitest";
import { runAo } from "./cli.ts";
import { removeCopies } from "./testing/files.ts";
import { wordFile } from "./testing/word.ts";

afterEach(removeCopies);

const para = (text: string): string => `<w:p><w:r><w:t xml:space="preserve">${text}</w:t></w:r></w:p>`;
async function opened(header: string, body = para("The heron stands in the reeds.")): Promise<string> {
  const out = await runAo(["open", wordFile("Heron.docx", body, header)], {});
  expect(out.exit, out.text).toBe(0);
  return out.text;
}
const HEADERS = /^header-footer\.md:$/mu;

describe("ao open of a file with a header", () => {
  it("prints its line under its file's name, above the body", async () => {
    const text = await opened(para("Heron watch · 7 June 2032"));
    expect(text).toMatch(
      /\nheader-footer\.md:\n +1\t\{\w{6}\} \[section 1 · header\] Heron watch · 7 June 2032\n\n(?:.*\n)*?body\.md:\n +1\t/u,
    );
    expect(text).toContain("Its guide, README.md, follows, then header-footer.md and body.md.");
  });

  it("says under it that the pages show it already, but not of a page number alone", async () => {
    const already = "\nThe pages show these lines already: do not write them into the text as well, here or in a file made from this one.\n\nbody.md:\n";
    expect(await opened(para("Heron watch · 7 June 2032"))).toContain(already);
    expect(await opened(`<w:p><w:fldSimple w:instr=" PAGE "><w:r><w:t>1</w:t></w:r></w:fldSimple></w:p>`)).not.toContain("show these lines already");
  });

  it("prints it above the start of a body too long to print whole", async () => {
    const long = Array.from({ length: 900 }, (_, k) => para(`On day ${k + 1} the heron stood in the reeds until noon.`));
    const text = await opened(para("Heron watch"), long.join(""));
    expect(text).toMatch(HEADERS);
    expect(text).toMatch(/follows, then header-footer\.md and body\/00-start\.md\./u);
    expect(text.length).toBeLessThan(28_000);
    expect(text).toContain("The rest did not fit in this answer");
  });

  it.each([
    ["with no words", para("")],
    ["of many lines", Array.from({ length: 9 }, (_, k) => para(`Warden ${k + 1}`)).join("")],
    ["of one very long line", para("The heron stands. ".repeat(80))],
  ])("does not print one %s", async (_, header) => {
    const text = await opened(header);
    expect(text).not.toMatch(HEADERS);
    expect(text).toContain("follows, then body.md.");
    expect(text).toMatch(/header-footer\.md, \d+ lines?/u);
  });
});
