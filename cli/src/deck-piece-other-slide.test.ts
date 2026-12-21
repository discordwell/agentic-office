// A piece's lines written on another slide's file: a save moves no piece from one slide to another, so the lines are
// not written there, and the piece's own slide is not deleted while they stand there, even with its file deleted. The
// refusal names the piece's slide and what to write for a new piece in its place, which a save then writes.
import { existsSync, readFileSync, rmSync, writeFileSync } from "node:fs";
import { join } from "node:path";
import { afterEach, describe, expect, it } from "vitest";
import { ao, reread, slidePath } from "./testing/deck-folder.ts";
import { removeCopies, written } from "./testing/files.ts";

afterEach(removeCopies);

/** A picture of one blue dot. */
const DOT = Buffer.from(
  "iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVR42mNkYPj/HwADBwIAMCbHYQAAAABJRU5ErkJggg==",
  "base64",
);

/** The name of the layout whose theme.md line lists these placeholders. */
function layoutWith(file: string, places: string): string {
  const theme = readFileSync(join(`${file}.ao`, "theme.md"), "utf8");
  return new RegExp(`^- "([^"]+)": ${places} · `, "mu").exec(theme)?.[1] ?? "";
}

/** A deck of a cover, a slide of bullets, and a slide that holds a table and a text box. */
async function deck(): Promise<string> {
  const file = written("Grog.pptx", new Uint8Array());
  rmSync(file);
  expect((await ao("new", file)).exit).toBe(0);
  const layout = layoutWith(file, "title, content");
  const slides = join(`${file}.ao`, "slides");
  writeFileSync(
    join(slides, "01a.md"),
    [
      `# slide · layout "${layout}"`,
      "title: Grog tally",
      "content:",
      "  - Nub count rises",
      "  - Lug count holds",
      "",
    ].join("\n"),
  );
  writeFileSync(
    join(slides, "01b.md"),
    [
      `# slide · layout "${layout}"`,
      "title: Frit tally",
      "table · x 0.60 y 1.85 w 8.00 h 1.20",
      "  | Hopper | Quern |",
      "  | Sagger | 4 |",
      "  | Bisque | 1 |",
      "text box · x 0.60 y 5.60 w 6.00 h 0.80: Spout check due",
      "",
    ].join("\n"),
  );
  expect((await ao("save", file)).exit).toBe(0);
  return file;
}

/** The lines of a piece's block in slide n's file: the line `find` matches and every indented line under it. */
function cut(file: string, n: number, find: RegExp): { lines: string[]; anchor: string } {
  const path = slidePath(file, n);
  const all = readFileSync(path, "utf8").split("\n");
  const at = all.findIndex((l) => find.test(l));
  let end = at + 1;
  while (end < all.length && (all[end] ?? "").startsWith("  ")) end++;
  writeFileSync(path, [...all.slice(0, at), ...all.slice(end)].join("\n"));
  return { lines: all.slice(at, end), anchor: /^\{([a-z0-9]+)\}/u.exec(all[at] ?? "")?.[1] ?? "" };
}

/** `lines` written into slide n's file before its notes. */
function pasted(file: string, n: number, lines: readonly string[]): void {
  const path = slidePath(file, n);
  const all = readFileSync(path, "utf8").split("\n");
  const notes = all.findIndex((l) => l.startsWith("notes {"));
  writeFileSync(path, [...all.slice(0, notes), ...lines, ...all.slice(notes)].join("\n"));
}

/** The deck's slides as deck.md counts them after the save. */
const slideCount = (file: string): number =>
  Number(/^(\d+) slides? /mu.exec(readFileSync(join(`${file}.ao`, "deck.md"), "utf8"))?.[1] ?? 0);

describe("a piece's lines written on another slide's file", () => {
  it("keeps the table's slide, whose file is deleted, and says the table's lines are a table's", async () => {
    const file = await deck();
    const own = slidePath(file, 3);
    const table = cut(file, 3, /table 3 × 2/u);
    pasted(file, 2, table.lines);
    rmSync(own);
    const s = await ao("save", file);
    expect(s.text).not.toMatch(/which is no table/u);
    const said = new RegExp(
      `^- slides/02-[a-z0-9]+\\.md line \\d+: not written: \\{${table.anchor}\\} is a table of slide 3 \\{[a-z0-9]+\\}: a save moves no piece from one slide to another`,
      "mu",
    );
    expect(s.text).toMatch(said);
    expect(s.text).toMatch(/`table · x 0\.60 y 1\.85 w 8\.00 h 1\.20[^`]*`/u);
    expect(s.text).not.toMatch(/slide \{[a-z0-9]+\} deleted: Frit tally$/mu);
    expect(slideCount(file)).toBe(3);
    expect(existsSync(own)).toBe(true);
    expect(await reread(file, 3)).toMatch(/\| \{[a-z0-9]+\} Sagger \| \{[a-z0-9]+\} 4 \|/u);
    expect(s.exit).toBe(1);
  });

  it("writes the table on the other slide and deletes its own slide once its lines are written as a new table", async () => {
    const file = await deck();
    const table = cut(file, 3, /table 3 × 2/u);
    // The table's line as the refusal asks, its rows without their anchors.
    const anew = table.lines.map((l, i) =>
      i === 0
        ? l.replace(/^\{[a-z0-9]+\} (?:content · )?table 3 × 2 · /u, "table · ")
        : l.replace(/\{[a-z0-9]+\} /gu, ""),
    );
    pasted(file, 2, anew);
    rmSync(slidePath(file, 3));
    const s = await ao("save", file);
    expect(s.text).toMatch(/slide \{[a-z0-9]+\} deleted: Frit tally$/mu);
    expect(slideCount(file)).toBe(2);
    expect(await reread(file, 2)).toMatch(/\| \{[a-z0-9]+\} Sagger \| \{[a-z0-9]+\} 4 \|/u);
  });

  it("keeps the table's slide, whose file is deleted, while the table's lines stand on a new slide's file", async () => {
    const file = await deck();
    const table = cut(file, 3, /table 3 × 2/u);
    const layout = layoutWith(file, "title, content");
    writeFileSync(
      join(`${file}.ao`, "slides", "02a.md"),
      [`# slide · layout "${layout}"`, "title: Tessel tally", ...table.lines, ""].join("\n"),
    );
    rmSync(slidePath(file, 3));
    const s = await ao("save", file);
    expect(s.text).toMatch(new RegExp(`^- slides/02a\\.md line 3: not written: \\{${table.anchor}\\} `, "mu"));
    expect(s.text).not.toMatch(/slide \{[a-z0-9]+\} deleted: Frit tally$/mu);
    expect(await reread(file, slideCount(file))).toMatch(/\| \{[a-z0-9]+\} Sagger \| \{[a-z0-9]+\} 4 \|/u);
  });

  it("keeps the table's slide, whose file is deleted, while the table's lines stand on a copied slide's file", async () => {
    const file = await deck();
    const table = cut(file, 3, /table 3 × 2/u);
    const copy = join(`${file}.ao`, "slides", "02b.md");
    writeFileSync(copy, readFileSync(slidePath(file, 2), "utf8"));
    const all = readFileSync(copy, "utf8").split("\n");
    const notes = all.findIndex((l) => l.startsWith("notes {"));
    writeFileSync(copy, [...all.slice(0, notes), ...table.lines, ...all.slice(notes)].join("\n"));
    rmSync(slidePath(file, 3));
    const s = await ao("save", file);
    expect(s.text).not.toMatch(/slide \{[a-z0-9]+\} deleted: Frit tally$/mu);
    expect(s.text).not.toMatch(/^Text of the deleted slide/mu);
    expect(slideCount(file)).toBe(4);
    expect(await reread(file, 4)).toMatch(/\| \{[a-z0-9]+\} Sagger \| \{[a-z0-9]+\} 4 \|/u);
    const named = s.text.split("\n").filter((l) => l.includes(`not written: {${table.anchor}} is a table of slide `));
    expect(named).toHaveLength(1);
  });

  it("keeps a text box on its own slide that stays, and says how to write it anew on the other", async () => {
    const file = await deck();
    const box = cut(file, 3, / text box · /u);
    pasted(file, 2, box.lines);
    const s = await ao("save", file);
    expect(s.text).toMatch(
      new RegExp(
        `^- slides/02-[a-z0-9]+\\.md line \\d+: not written: \\{${box.anchor}\\} is a text box of slide 3 \\{[a-z0-9]+\\}: a save moves no piece from one slide to another.*delete \`\\{${box.anchor}\\} \``,
        "mu",
      ),
    );
    expect(await reread(file, 3)).toMatch(/text box · .*: Spout check due/u);
    expect(await reread(file, 2)).not.toMatch(/Spout check due/u);
  });

  it("says how to write a chart, a picture and a slide's number that another slide holds", async () => {
    const file = await deck();
    const slides = join(`${file}.ao`, "slides");
    writeFileSync(join(`${file}.ao`, "..", "dot.png"), DOT);
    writeFileSync(
      join(slides, "03a.md"),
      [
        `# slide · layout "${layoutWith(file, "title")}"`,
        "title: Tessel tally",
        "chart column · x 0.60 y 1.85 w 6.00 h 3.00",
        "  categories: Nub · Lug",
        '  series "Hopper": 3 · 5',
        "  alt: Nub and Lug",
        "picture · x 7.00 y 1.85 w 2.00 h 2.00: dot.png",
        "  alt: Hopper",
        "",
      ].join("\n"),
    );
    expect((await ao("save", file)).exit).toBe(0);
    for (const find of [/ chart, /u, / picture "/u, / slide number · /u]) pasted(file, 2, cut(file, 4, find).lines);
    rmSync(slidePath(file, 4));
    const s = await ao("save", file);
    expect(s.text).toMatch(/ is a chart of slide 4 .*`chart column · x 0\.60 y 1\.85 w 6\.00 h 3\.00` \(or bar, line, pie\)/u);
    expect(s.text).toMatch(/ is a picture of slide 4 .*`picture · x 7\.00 y 1\.85 w 2\.00 h 2\.00: <image file beside the deck>`/u);
    expect(s.text).toMatch(/ is a slide number of slide 4 .* Delete these lines: a slide's slide number comes with its layout$/mu);
    expect(slideCount(file)).toBe(4);
  });

  it("keeps a picture on its slide while a new slide's file, which takes none, holds its line", async () => {
    const file = await deck();
    const [slides, title] = [join(`${file}.ao`, "slides"), `# slide · layout "${layoutWith(file, "title")}"`];
    writeFileSync(join(`${file}.ao`, "..", "dot.png"), DOT);
    writeFileSync(
      join(slides, "03a.md"),
      [title, "title: Tessel tally", "picture · x 7.00 y 1.85 w 2.00 h 2.00: dot.png", "  alt: Hopper", ""].join("\n"),
    );
    expect((await ao("save", file)).exit).toBe(0);
    const picture = cut(file, 4, / picture "/u);
    writeFileSync(join(slides, "04a.md"), [title, "title: Quern tally", ...picture.lines, ""].join("\n"));
    const s = await ao("save", file);
    expect(s.text).toMatch(new RegExp(`^- slides/04a\\.md line 3: not written: \\{${picture.anchor}\\} `, "mu"));
    expect(s.text).not.toMatch(new RegExp(`\\{${picture.anchor}\\} picture "[^"]*" deleted$`, "mu"));
    expect(await reread(file, 4)).toMatch(/ picture "[^"]*" · x 7\.00 y 1\.85 /u);
  });

  it("keeps a text box's slide, whose file is deleted, while the box's line stands on another slide's file", async () => {
    const file = await deck();
    const box = cut(file, 3, / text box · /u);
    pasted(file, 2, box.lines);
    rmSync(slidePath(file, 3));
    const s = await ao("save", file);
    expect(s.text).not.toMatch(/slide \{[a-z0-9]+\} deleted: Frit tally$/mu);
    expect(slideCount(file)).toBe(3);
    expect(await reread(file, 3)).toMatch(/text box · .*: Spout check due/u);
    expect(s.exit).toBe(1);
  });
});
