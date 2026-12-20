// `text N pt` on a piece's line sizes all its text: a slide number's field, and a line break inside a paragraph with
// its own size, take the size as the words do, so the save writes it and reads it back as written, and the folder
// closes.
import { readFileSync, rmSync, writeFileSync } from "node:fs";
import { join } from "node:path";
import { afterEach, expect, it } from "vitest";
import { ao, slidePath } from "./testing/deck-folder.ts";
import { partsRewritten } from "./testing/decks.ts";
import { removeCopies, written } from "./testing/files.ts";

afterEach(removeCopies);

/** A new deck whose second slide holds a text box at 11 pt, its one paragraph two lines with a break between. */
async function hoistDeck(name: string): Promise<string> {
  const file = written(name, new Uint8Array());
  rmSync(file);
  expect((await ao("new", file)).exit).toBe(0);
  const theme = readFileSync(join(`${file}.ao`, "theme.md"), "utf8");
  const layout = /^- "([^"]+)": title · /mu.exec(theme)?.[1] ?? "";
  writeFileSync(
    join(`${file}.ao`, "slides/01a.md"),
    `# slide · layout "${layout}"\ntitle: Hoist checks\ntext box · x 1.00 y 2.00 w 3.00 h 1.20 · text 11 pt\n  Winch greased in spring↵Hook next\n`,
  );
  expect((await ao("save", file)).exit).toBe(0);
  return file;
}

/** The piece's line of slide 2 set to `size`, saved: the lines not written, the line after, and the close's exit. */
async function sized(file: string, piece: RegExp, size: string) {
  const path = slidePath(file, 2);
  writeFileSync(
    path,
    readFileSync(path, "utf8").replace(piece, (l) => l.replace(/text \d+ pt/u, size)),
  );
  const saved = await ao("save", file);
  return {
    refused: saved.text.split("\n").filter((l) => /not written/iu.test(l)),
    line: readFileSync(path, "utf8").match(piece)?.[0] ?? "",
    closed: (await ao("close", file)).exit,
  };
}

it("writes a size on a slide number", async () => {
  const file = await hoistDeck("Hoist checks.pptx");
  const number = /^\{[a-z0-9]+\} slide number · .* · text \d+ pt: .*$/mu;
  expect(readFileSync(slidePath(file, 2), "utf8")).toMatch(number);
  const got = await sized(file, number, "text 14 pt");
  expect({ ...got, line: / · text 14 pt: /u.test(got.line) }).toEqual({
    refused: [],
    line: true,
    closed: 0,
  });
});

it("writes a size on a box whose line break and paragraph end have their own size", async () => {
  const made = await hoistDeck("Hoist checks first.pptx");
  expect((await ao("close", made)).exit).toBe(0);
  // As PowerPoint writes them: the break and the paragraph's end each state the words' size.
  const bytes = partsRewritten(
    new Uint8Array(readFileSync(made)),
    (d) => (d.slides[1] === undefined ? [] : [d.slides[1].part]),
    (xml) =>
      xml.replace(
        /<a:br(?:\/>|>.*?<\/a:br>)(.*?Hook next<\/a:t><\/a:r>)(?:<a:endParaRPr[^>]*\/>)?<\/a:p>/u,
        '<a:br><a:rPr lang="en-US" sz="1100"/></a:br>$1<a:endParaRPr lang="en-US" sz="1100"/></a:p>',
      ),
  );
  const file = written("Hoist checks again.pptx", bytes);
  expect((await ao("open", file)).exit).toBe(0);
  const box = /^\{[a-z0-9]+\} text box · .* · text \d+ pt.*$/mu;
  expect(readFileSync(slidePath(file, 2), "utf8").match(box)?.[0]).toMatch(/ · text 11 pt\b/u);
  const got = await sized(file, box, "text 16 pt");
  expect({ ...got, line: / · text 16 pt\b/u.test(got.line) }).toEqual({
    refused: [],
    line: true,
    closed: 0,
  });
});
