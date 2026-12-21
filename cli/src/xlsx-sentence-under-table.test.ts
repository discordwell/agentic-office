// A typed sentence under a table that runs past the table's columns, and so sets the printed width, is said with the
// way out a save writes: the sentence cut into lines one a cell down its column, each short enough to keep within the
// table's columns, where wrapping it in its own column makes its row as tall as all its lines. Written so, the sheet
// prints one page across.
import { readFileSync, writeFileSync } from "node:fs";
import { join } from "node:path";
import { afterEach, describe, expect, it } from "vitest";
import { writeXlsx, XSheet } from "@agentic-office/bench/generator/xlsx";
import { runAo } from "./cli.ts";
import { removeCopies, written } from "./testing/files.ts";

afterEach(removeCopies);

const NO_RENDERER = { PATH: "" };
const NOTE =
  "kilos of each ridge's crop as weighed at the shed, before any were given away or spoiled; a gap in a row means the ridge was left fallow for that whole part of the year and nothing was lifted from it.";
const SPLIT =
  /A8's text runs to column [E-Z] and sets th(?:at|e printed) width: written as lines of at most (\d+) characters, one a cell in A8 to A(\d+), it keeps within columns A to D, so the sheet prints one page across/u;

/** Sheet "Furrows": a table A1:D6 of a ridge and three weights, with no print set-up. */
function furrows(): string {
  const s = new XSheet("Furrows");
  s.line(1, 1, [{ v: "ridge" }, { v: "sown" }, { v: "raised" }, { v: "lifted" }]);
  for (let r = 2; r <= 6; r++)
    s.line(r, 1, [{ v: `r${r}` }, { v: r * 3 }, { v: r * 4 }, { v: r * 5 }]);
  return written("Tilth.xlsx", writeXlsx({ title: "Tilth", sheets: [s], names: [], date1904: false }));
}

/** The folder's file `name` with `change` made to its text. */
function edit(file: string, name: string, change: (text: string) => string): void {
  const path = join(`${file}.ao`, name);
  writeFileSync(path, change(readFileSync(path, "utf8")));
}

/** The sentence's words in lines of at most `chars` characters, each as full as it goes, as a person cuts it. */
function cut(chars: number): string[] {
  const lines = [""];
  for (const word of NOTE.split(" ")) {
    const last = lines.at(-1) ?? "";
    if (last === "") lines[lines.length - 1] = word;
    else if (last.length + 1 + word.length <= chars) lines[lines.length - 1] = `${last} ${word}`;
    else lines.push(word);
  }
  return lines;
}

describe("a long sentence typed under a table", () => {
  it("is said with the lines that keep within the table, and written so the sheet prints one page across", async () => {
    const file = furrows();
    expect((await runAo(["open", file], NO_RENDERER)).exit).toBe(0);
    edit(file, "sheets/Furrows.md", (t) => `${t.trimEnd()}\nA8: ${NOTE}\n`);
    const first = await runAo(["save", file], NO_RENDERER);
    const said = SPLIT.exec(first.text);
    expect(said?.[0] ?? first.text).toMatch(SPLIT);
    const lines = cut(Number(said?.[1]));
    expect(lines.length).toBe(Number(said?.[2]) - 7);
    edit(file, "sheets/Furrows.md", (t) =>
      t.replace(`A8: ${NOTE}`, lines.map((l, k) => `A${8 + k}: ${l}`).join("\n")),
    );
    const second = await runAo(["save", file], NO_RENDERER);
    expect(second.exit).toBe(0);
    expect(second.text).toMatch(/^- Furrows prints about 1 page wide and 1 tall .*; before this save, 2 wide and 1 tall$/mu);
    expect(second.text).not.toMatch(/text runs to column/u);
  });

  it("is said with those lines on a sheet set one page wide, with the scale it then prints at", async () => {
    const file = furrows();
    expect((await runAo(["open", file], NO_RENDERER)).exit).toBe(0);
    edit(file, "book.md", (t) => t.replace("1. Furrows", "1. Furrows · one page wide"));
    edit(file, "sheets/Furrows.md", (t) => `${t.trimEnd()}\nA8: ${NOTE}\n`);
    const saved = await runAo(["save", file], NO_RENDERER);
    expect(saved.exit).toBe(0);
    const line = saved.text.split("\n").find((l) => l.startsWith("- Furrows prints about")) ?? saved.text;
    expect(line).toMatch(SPLIT);
    expect(line).toMatch(/so the sheet prints one page across at about 100%/u);
  });

  it("is said with rows to insert for its lines where the rows below it hold something, with the others that run out", async () => {
    const file = furrows();
    expect((await runAo(["open", file], NO_RENDERER)).exit).toBe(0);
    const more = `the same as was ${NOTE.slice(24)}`;
    edit(file, "sheets/Furrows.md", (t) => `${t.trimEnd()}\nA8: ${NOTE}\nA9: ${more}\nA10: weighed twice\n`);
    const first = await runAo(["save", file], NO_RENDERER);
    const said =
      /after `insert (\d+) rows after 8`, its words in lines of at most (\d+) characters, one a cell in A8 to A(\d+), keep within columns A to D, and A9's text, which runs past column D too, the same way in a later save, so the sheet prints one page across/u.exec(
        first.text,
      );
    expect(said, first.text).not.toBeNull();
    const [rows, chars, last] = [1, 2, 3].map((k) => Number(said?.[k]));
    const lines = cut(chars ?? 0);
    expect([rows, last]).toEqual([lines.length - 1, 7 + lines.length]);
    edit(file, "sheets/Furrows.md", (t) =>
      t.replace(
        `A8: ${NOTE}`,
        [`A8: ${lines[0]}`, `insert ${rows} rows after 8`, ...lines.slice(1).map((l, k) => `A${9 + k}: ${l}`)].join("\n"),
      ),
    );
    const second = await runAo(["save", file], NO_RENDERER);
    expect(second.exit, second.text).toBe(0);
    // What stood under it moved down, and its own text is now the one that runs out.
    expect(second.text).toMatch(new RegExp(`A${8 + lines.length}'s text runs to column`, "u"));
    const sheet = readFileSync(join(`${file}.ao`, "sheets/Furrows.md"), "utf8");
    expect(sheet).toContain(`A${8 + lines.length}: ${more}`);
    expect(sheet).toContain(`A${9 + lines.length}: weighed twice`);
  });

  it("made longer on a sheet set one page wide, is said again once the sheet prints too small to read", async () => {
    const file = furrows();
    expect((await runAo(["open", file], NO_RENDERER)).exit).toBe(0);
    edit(file, "book.md", (t) => t.replace("1. Furrows", "1. Furrows · one page wide"));
    edit(file, "sheets/Furrows.md", (t) => `${t.trimEnd()}\nA8: ${NOTE.slice(0, 110)}\n`);
    const first = await runAo(["save", file], NO_RENDERER);
    const before = Number(/Furrows prints about 1 page wide and 1 tall at about (\d+)%/u.exec(first.text)?.[1]);
    expect(before, first.text).toBeGreaterThan(80);
    edit(file, "sheets/Furrows.md", (t) => t.replace(NOTE.slice(0, 110), NOTE));
    const second = await runAo(["save", file], NO_RENDERER);
    expect(second.exit).toBe(0);
    const line = second.text.split("\n").find((l) => l.startsWith("- Furrows prints about")) ?? second.text;
    const now = Number(/prints about 1 page wide and 1 tall at about (\d+)%/u.exec(line)?.[1]);
    expect(now, line).toBeLessThan(before - 20);
    expect(line).toMatch(SPLIT);
    expect(line).toContain(`before this save, 1 wide and 1 tall at about ${before}%`);
  });

  it("is not cut into rows below it that hold something", async () => {
    const file = furrows();
    expect((await runAo(["open", file], NO_RENDERER)).exit).toBe(0);
    edit(file, "sheets/Furrows.md", (t) => `${t.trimEnd()}\nA8: ${NOTE}\nA10: weighed twice\n`);
    const saved = await runAo(["save", file], NO_RENDERER);
    expect(saved.exit).toBe(0);
    expect(saved.text).toMatch(/A8's text runs to column [E-Z]/u);
    expect(saved.text).not.toMatch(/written as lines/u);
  });
});
