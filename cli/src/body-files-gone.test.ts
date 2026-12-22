// A file of body/ the agent took out of a long Word file's folder: its text is where the agent typed it, in another file
// of the folder, once; and gone from the document where it stands nowhere.
import { readFileSync, rmSync, writeFileSync } from "node:fs";
import { join } from "node:path";
import { inFolderOrder } from "@agentic-office/service/folder";
import { afterEach, describe, expect, it } from "vitest";
import { runAo } from "./cli.ts";
import { bodyFiles, removeCopies } from "./testing/files.ts";
import { mainXml, wordFile } from "./testing/word.ts";

afterEach(removeCopies);

const entry = (n: number): string =>
  `Entry ${n} of the slip's log gives the hour, the tide and the number of boats on the rails, and who was on watch.`;
const entries = (from: number): string[] => [...Array(80).keys()].map((k) => entry(from + k));
const part = (title: string, from: number): string =>
  [
    `<w:p><w:pPr><w:pStyle w:val="Heading1"/></w:pPr><w:r><w:t>${title}</w:t></w:r></w:p>`,
    ...entries(from).map((l) => `<w:p><w:r><w:t>${l}</w:t></w:r></w:p>`),
  ].join("");
const SPRING = ["Spring", ...entries(100)];
const SUMMER = ["Summer", ...entries(200)];
const AUTUMN = ["Autumn", ...entries(300)];

/** A log of three parts, long enough for a file of body/ each: the paths of the files, and one to read and write them. */
async function log() {
  const file = wordFile("Slip log.docx", part("Spring", 100) + part("Summer", 200) + part("Autumn", 300));
  await runAo(["open", file], {});
  const files = bodyFiles(file).sort(inFolderOrder);
  expect(files).toEqual(["body/01-spring.md", "body/02-summer.md", "body/03-autumn.md"]);
  const at = (path: string): string => join(`${file}.ao`, path);
  return {
    file,
    files,
    read: (path: string): string => readFileSync(at(path), "utf8"),
    write: (path: string, text: string): void => writeFileSync(at(path), text),
    gone: (...paths: readonly string[]): void => paths.forEach((path) => rmSync(at(path))),
    save: () => runAo(["save", file], {}),
  };
}
const words = (file: string): string[] =>
  [...mainXml(file).matchAll(/<w:p[ >].*?<\/w:p>/gsu)]
    .map((p) => [...p[0].matchAll(/<w:t(?: [^>]*)?>([^<]*)</gu)].map((t) => t[1]).join(""))
    .filter((t) => t !== "");
const bare = (text: string): string => text.replace(/^\{\w+\} ?/gmu, "").replace(/^.*⟦end.*\n/gmu, "");

it("a text typed again with no anchor changes nothing where its lines are nearly alike", async () => {
  const { files, file, read, write, save } = await log();
  for (const f of files) write(f, bare(read(f)));
  const { exit, text } = await save();
  expect(exit, text).toBe(0);
  expect(text).toContain("no change was needed");
  expect(words(file)).toEqual([...SPRING, ...SUMMER, ...AUTUMN]);
});

describe("a file of body/ taken out of a Word file's folder", () => {
  it.each([
    ["with its anchors", (t: string): string => t],
    ["without them", bare],
  ])("has its text once, where another file holds it %s", async (_, typed) => {
    const { file, read, write, gone, save } = await log();
    write("body/01-spring.md", read("body/01-spring.md") + typed(read("body/02-summer.md")));
    gone("body/02-summer.md");
    const { exit, text } = await save();
    expect(exit, text).toBe(0);
    expect(words(file)).toEqual([...SPRING, ...SUMMER, ...AUTUMN]);
  });

  it("has its text once where the whole text is typed into the first file", async () => {
    const { file, files, read, write, gone, save } = await log();
    write("body/01-spring.md", files.map((f) => bare(read(f))).join(""));
    gone("body/02-summer.md", "body/03-autumn.md");
    const { exit, text } = await save();
    expect(exit, text).toBe(0);
    expect(words(file)).toEqual([...SPRING, ...SUMMER, ...AUTUMN]);
  });

  it("moves to the place it is typed at", async () => {
    const { file, read, write, gone, save } = await log();
    write("body/01-spring.md", read("body/02-summer.md") + read("body/01-spring.md"));
    gone("body/02-summer.md");
    const { exit, text } = await save();
    expect(exit, text).toBe(0);
    expect(words(file)).toEqual([...SUMMER, ...SPRING, ...AUTUMN]);
  });

  it.each([
    ["body/02-summer.md", [...SPRING, ...AUTUMN]],
    ["body/03-autumn.md", [...SPRING, ...SUMMER]],
  ])("takes its text out where no other file holds it: %s", async (path, left) => {
    const { file, gone, save } = await log();
    gone(path);
    const { exit, text } = await save();
    expect(exit, text).toBe(0);
    expect(words(file)).toEqual(left);
    expect(text).toContain(`is taken out, but for what stands in another file: ${path}.`);
  });

  it("takes out the text that a new file with other words stands for", async () => {
    const { file, write, gone, save } = await log();
    gone("body/02-summer.md");
    write("body/02-summer-in-short.md", "# Summer\nThe slip was shut from June to August.\n");
    const { exit, text } = await save();
    expect(exit, text).toBe(0);
    expect(words(file)).toEqual([...SPRING, "Summer", "The slip was shut from June to August.", ...AUTUMN]);
  });

  it("puts every file back, and says so, where none is left and no other holds the text", async () => {
    const { file, files, gone, save } = await log();
    gone(...files);
    const { exit, text } = await save();
    expect(exit, text).toBe(0);
    expect(words(file)).toEqual([...SPRING, ...SUMMER, ...AUTUMN]);
    expect(text).toContain("put back as the document has it");
    expect(bodyFiles(file).sort(inFolderOrder)).toEqual(files);
  });
});
