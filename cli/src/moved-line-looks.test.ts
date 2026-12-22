// A line moved with a look taken off it or put on it in the same save: the paragraph has the look its line shows at
// its new place, and the receipt names what changed beside "moved".
import { afterEach, describe, expect, it } from "vitest";
import { runAo } from "./cli.ts";
import { editBody, removeCopies } from "./testing/files.ts";
import { mainXml, wordFile } from "./testing/word.ts";

afterEach(removeCopies);

const p = (text: string, pPr = ""): string =>
  `<w:p>${pPr === "" ? "" : `<w:pPr>${pPr}</w:pPr>`}<w:r><w:t>${text}</w:t></w:r></w:p>`;
const SHADED = '<w:shd w:val="clear" w:color="auto" w:fill="E2EFDA"/><w:jc w:val="center"/>';
const REST = p("The hall opens at nine.") + p("Bring your own cup.");

/** The first line put under the next one with `edit` made to it, and what the save said. */
async function moved(file: string, edit: (line: string) => string, args: readonly string[]) {
  expect((await runAo(["open", file], {})).exit).toBe(0);
  editBody(file, ([first = "", second = "", ...rest]) => [second, edit(first), ...rest]);
  const saved = await runAo(["save", file, ...args], {});
  expect(saved.exit, saved.text).toBe(0);
  return saved.text;
}
/** The properties the moved paragraph has at its new place. */
const now = (file: string): string => {
  const xml = mainXml(file);
  const at = xml.lastIndexOf("Dues are four.");
  const props = /<w:pPr>(.*?)<\/w:pPr>/u.exec(xml.slice(xml.lastIndexOf("<w:p>", at), at))?.[1];
  return (props ?? "").replace(/<w:pPrChange.*?<\/w:pPrChange>/gu, "");
};

describe.each([
  ["direct", []],
  ["tracked", ["--track"]],
] as const)("a line moved, %s,", (_, args) => {
  it("loses the shading and centring it no longer shows, and says so", async () => {
    const file = wordFile("Hall.docx", p("Dues are four.", SHADED) + REST);
    const text = await moved(file, (l) => l.replace(/\} \[[^\]]*\] /u, "} "), args);
    expect(now(file)).not.toContain("E2EFDA");
    expect(now(file)).not.toContain('<w:jc w:val="center"/>');
    expect(text).toContain("no shading");
  });

  it("takes the centring put on it, and says so", async () => {
    const file = wordFile("Hall.docx", p("Dues are four.") + REST);
    const text = await moved(file, (l) => l.replace("} ", "} [centered] "), args);
    expect(now(file)).toContain('<w:jc w:val="center"/>');
    expect(text).toContain("aligned center");
  });

  it("says nothing of a look it keeps", async () => {
    const file = wordFile("Hall.docx", p("Dues are four.", SHADED) + REST);
    const text = await moved(file, (l) => l, args);
    expect(now(file)).toContain("E2EFDA");
    expect(text).not.toMatch(/shad|aligned/u);
  });
});
