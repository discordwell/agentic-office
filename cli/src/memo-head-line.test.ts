// The lines of a memo's head, a label, a tab and its words, hang their words beside the label. A new line of plain
// words typed under the last of them opens the memo's text, so it looks as the text does, or as plain text where there
// is none yet; a new line with a label of its own looks as the head's lines do.
import { afterEach, describe, expect, it } from "vitest";
import { runAo } from "./cli.ts";
import { editBody, removeCopies } from "./testing/files.ts";
import { para, run } from "./testing/toc.ts";
import { mainXml, wordFile } from "./testing/word.ts";

afterEach(removeCopies);

const HANGS = '<w:ind w:left="1440" w:hanging="1440"/>';
const head = (label: string, words: string): string =>
  `<w:p><w:pPr><w:tabs><w:tab w:val="left" w:pos="1440"/></w:tabs><w:spacing w:after="60"/>${HANGS}</w:pPr>${run(label)}<w:r><w:tab/></w:r>${run(words)}</w:p>`;
const HEAD = [
  head("To:", "All wardens"),
  head("From:", "The boat house"),
  head("Subject:", "Berths closed for repair in June"),
];
const TEXT = '<w:spacing w:line="276" w:lineRule="auto"/><w:jc w:val="both"/>';
const text = (words: string): string => `<w:p><w:pPr>${TEXT}</w:pPr>${run(words)}</w:p>`;

/** The paragraph properties of the new line `typed` under the head's last line, less what a tracked change records. */
async function under(body: readonly string[], typed: string, ...how: string[]): Promise<{ pPr: string; said: string }> {
  const file = wordFile("Memo.docx", [...HEAD, ...body].join(""));
  await runAo(["open", file, ...how], {});
  editBody(file, (lines) => lines.toSpliced(lines.findIndex((l) => l.includes("Subject:")) + 1, 0, typed));
  const saved = await runAo(["save", file], {});
  expect(saved.exit, saved.text).toBe(0);
  const words = typed.split("⇥").at(-1) ?? "";
  const made = mainXml(file).match(/<w:p>(?:(?!<\/w:p>).)*<\/w:p>/gsu)?.find((p) => p.includes(words)) ?? "";
  const pPr = /<w:pPr>(.*?)<\/w:pPr>/su.exec(made)?.[1] ?? "";
  return { pPr: pPr.replace(/<w:rPr>.*<\/w:rPr>/su, "").replace(/<w:pPrChange.*$/su, ""), said: saved.text };
}

describe("a new line under the last line of a memo's head", () => {
  it.each([[[]], [["--track"]]])("is plain text where no text stands yet (%j)", async (how) => {
    const { pPr, said } = await under([], "Please move your boat by noon.", ...how);
    expect(pPr).not.toMatch(/w:ind|w:tabs|w:spacing/u);
    expect(said).not.toContain("hanging");
  });

  it("looks as the memo's text does", async () => {
    const { pPr } = await under([text("Berths 4 to 9 close on 1 June.")], "Please move your boat by noon.");
    expect(pPr).toContain(TEXT);
    expect(pPr).not.toMatch(/w:ind|w:tabs/u);
  });

  it("looks as plain text does where the memo's is plain", async () => {
    const { pPr } = await under([para("Berths 4 to 9 close on 1 June.")], "Please move your boat by noon.");
    expect(pPr).not.toMatch(/w:ind|w:tabs|w:spacing/u);
  });

  it("looks as the head's lines do with a label of its own", async () => {
    const { pPr } = await under([text("Berths 4 to 9 close on 1 June.")], "Copy:⇥The pilots");
    expect(pPr).toContain(HANGS);
    expect(pPr).toContain('w:pos="1440"');
  });
});
