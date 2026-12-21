// A line with no marker written after a list, in a file whose body holds only the list's items, is a paragraph of the
// body's style, not one more item: no paragraph of its kind is there to copy, and the item it goes after is not one.
import { rmSync } from "node:fs";
import { afterEach, expect, it } from "vitest";
import { runAo } from "./cli.ts";
import { bodyLines, editBody, removeCopies, written } from "./testing/files.ts";
import { mainXml } from "./testing/word.ts";

afterEach(removeCopies);

const JOBS = ["Oil the latch.", "Sweep the step."];

/** The paragraph properties of the body's paragraph holding `words`. */
const pPrOf = (xml: string, words: string): string | undefined => {
  const paras = [...xml.matchAll(/<w:p[ >][\s\S]*?<\/w:p>/gu)].map(([x]) => x);
  const p = paras.find((x) => x.includes(words));
  return p === undefined ? undefined : (/<w:pPr>[\s\S]*?<\/w:pPr>/u.exec(p)?.[0] ?? "");
};

/** A new file whose body is the two items, saved. */
async function listOnly(name: string): Promise<string> {
  const file = written(name, new Uint8Array());
  rmSync(file);
  expect((await runAo(["new", file], {})).exit).toBe(0);
  editBody(file, (ls) => [
    ...JOBS.map((j) => `- ${j}`),
    ...ls.filter((l) => l.includes("⟦end of")),
  ]);
  expect((await runAo(["save", file], {})).exit).toBe(0);
  return file;
}

const before = (end: string, added: readonly string[]) => (ls: string[]) =>
  ls.flatMap((l) => (l.includes(end) ? [...added, l] : [l]));

it("a plain line after a list that is all the body holds saves as a Normal paragraph", async () => {
  const file = await listOnly("Shed chores.docx");
  editBody(file, before("⟦end of", ["Back by six."]));
  const out = await runAo(["save", file], {});
  const line = out.text.includes('new line "Back by six." (Normal)');
  expect({ exit: out.exit, line }, out.text).toEqual({ exit: 0, line: true });
  const pPr = pPrOf(mainXml(file), "Back by six.") ?? "";
  expect(pPr).not.toContain("<w:numPr>");
  expect(pPr).not.toContain("ListBullet");
  expect(bodyLines(file).find((l) => l.endsWith("Back by six."))).toMatch(
    /^\{[0-9a-z]{6}\} Back by six\.$/u,
  );
});

it("a heading and a tagged line after such a list take their styles and no bullet", async () => {
  const file = await listOnly("Gate jobs.docx");
  editBody(file, before("⟦end of", ["## Later", "[Title] Back by six."]));
  const out = await runAo(["save", file], {});
  expect(out.exit, out.text).toBe(0);
  const xml = mainXml(file);
  expect([pPrOf(xml, "Later"), pPrOf(xml, "Back by six.")]).toEqual([
    expect.not.stringContaining("<w:numPr>"),
    expect.not.stringContaining("<w:numPr>"),
  ]);
  expect(bodyLines(file).filter((l) => /Later|Back by six/u.test(l))).toEqual([
    expect.stringMatching(/^\{[0-9a-z]{6}\} ## Later$/u),
    expect.stringMatching(/^\{[0-9a-z]{6}\} \[Title\] Back by six\.$/u),
  ]);
});
