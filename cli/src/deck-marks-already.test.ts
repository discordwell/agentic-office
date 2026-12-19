// Bold written on words a title's bold style already makes bold asks for nothing: the save writes nothing, says so
// once, and lays the line out as the file gives it, so the next save has nothing to save. So too where the words'
// own runs are bold already, as a file may hold them.
import { readFileSync, rmSync, writeFileSync } from "node:fs";
import { join } from "node:path";
import { afterEach, expect, it } from "vitest";
import { ao, edit, slidePath } from "./testing/deck-folder.ts";
import { partsRewritten } from "./testing/decks.ts";
import { removeCopies, written } from "./testing/files.ts";

afterEach(removeCopies);

const SLIDE = [
  '# slide · layout "Title and Content"',
  "title: Where the tide money goes",
  "content:",
  "  Moorings and chains",
  "  A second slipway",
  "",
].join("\n");

async function harbour(name: string): Promise<string> {
  const file = written(name, new Uint8Array());
  rmSync(file);
  await ao("new", file);
  writeFileSync(join(`${file}.ao`, "slides/01a.md"), SLIDE);
  if ((await ao("save", file)).exit !== 0) throw new Error("the slide was not added");
  return file;
}

// The title's words, on its paragraph's line or on the piece's own.
const TITLE = /[}:] Where the tide money goes$/u;

/** The save of a title line with `to`'s marks, the bytes after it against before, the line after, the next save. */
async function marked(file: string, to: string): Promise<Record<string, unknown>> {
  edit(file, 2, TITLE, (l) => l.replace("Where the tide money goes", to));
  const was = readFileSync(file);
  const saved = await ao("save", file);
  const line = readFileSync(slidePath(file, 2), "utf8")
    .split("\n")
    .find((l) => l.includes("money goes"));
  return {
    exit: saved.exit,
    head: saved.text.split("\n")[0],
    answered: saved.text.match(/already so/gu)?.length ?? 0,
    same: readFileSync(file).equals(was),
    line,
    again: (await ao("save", file)).text.split("\n")[0],
  };
}

const ANSWER = {
  exit: 0,
  head: expect.stringMatching(/^Nothing to write: /u),
  answered: 1,
  same: true,
  line: expect.stringMatching(TITLE),
  again: expect.stringMatching(/^Nothing to save: /u),
};

it("answers bold on a word of a bold title as already so, and writes nothing", async () => {
  const file = await harbour("Tide.pptx");
  expect(await marked(file, "Where the **tide** money goes")).toEqual(ANSWER);
});

it("answers bold on the whole of a bold title as already so, and writes nothing", async () => {
  const file = await harbour("Tide whole.pptx");
  expect(await marked(file, "**Where the tide money goes**")).toEqual(ANSWER);
});

it("answers bold on a word whose own run is bold already in a bold title, and writes nothing", async () => {
  const made = await harbour("Tide runs made.pptx");
  // The title's word in a run of its own with b="1", as a file may hold it: the line still shows no **.
  const file = written(
    "Tide runs.pptx",
    partsRewritten(
      new Uint8Array(readFileSync(made)),
      (d) => [d.slides[1]?.part].filter((x) => x !== undefined),
      (xml) =>
        xml.replace(
          /<a:r>(<a:rPr[^>]*?)(\/>|>[\s\S]*?<\/a:rPr>)<a:t>Where the tide money goes<\/a:t><\/a:r>/u,
          (_, open: string, rest: string) =>
            `<a:r>${open}${rest}<a:t>Where the </a:t></a:r>` +
            `<a:r>${open} b="1"${rest}<a:t>tide</a:t></a:r>` +
            `<a:r>${open}${rest}<a:t> money goes</a:t></a:r>`,
        ),
    ),
  );
  await ao("open", file);
  expect(await marked(file, "Where the **tide** money goes")).toEqual(ANSWER);
});
