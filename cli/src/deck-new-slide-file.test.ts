// A new file in slides/ is a new slide wherever its name puts it, whatever its first line says or leaves out.
import { copyFileSync, readdirSync, readFileSync, renameSync, rmSync, writeFileSync } from "node:fs";
import { basename, dirname, join } from "node:path";
import { afterAll, afterEach, describe, expect, it, test } from "vitest";
import { ao, pieceAdded, reread, slidePath } from "./testing/deck-folder.ts";
import { removeCopies, written } from "./testing/files.ts";
import { savedDeck } from "./testing/foot.ts";
import { newDeck } from "./testing/new-deck.ts";
import { smallDeck } from "./testing/small-deck.ts";

describe("with anchors the deck has not", () => {
  afterEach(removeCopies);

  async function newDeck(name: string): Promise<string> {
    const file = written(name, new Uint8Array());
    rmSync(file);
    await ao("new", file);
    return file;
  }

  const slideFiles = (file: string): string[] => readdirSync(join(`${file}.ao`, "slides")).sort();

  it("reads a new slide's anchored lines as new pieces and keeps its title, table, alt and notes", async () => {
    const file = await newDeck("Damson crates.pptx");
    writeFileSync(
      join(`${file}.ao`, "slides/01a-damsons.md"),
      [
        '# slide 1a · layout "Title and Content"',
        "{qq7001} title · x 0.92 y 0.40 w 11.50 h 1.45 · fits: Damson crates by farm",
        "{qq7002} content · table 3 × 2 · x 0.92 y 1.90 w 11.50 h 3.00",
        "  alt: Crates of damsons from each farm",
        "  | Farm | Crates |",
        "  | Wyecombe | 31 |",
        "  | Hollowby End | 46 |",
        "notes {qq7003}:",
        "Hollowby End sent the most.",
        "",
      ].join("\n"),
    );
    const saved = await ao("save", file);
    const slide = await reread(file, 2);
    const lines = slide.split("\n").map((l) => l.trim());
    expect({
      exit: saved.exit,
      said: /\{qq7001\} and \{qq7002\} are no anchors of this deck/u.test(saved.text),
      notWritten: /Not written/u.test(saved.text),
      title: lines.some((l) => /^\{[a-z0-9]+\} Damson crates by farm$/u.test(l)),
      table: / table 3 × 2 /u.test(slide),
      rows: [/\} Farm \|/u, /\} Wyecombe \|/u, /\} Hollowby End \|/u].map((re) =>
        re.test(slide),
      ),
      alt: lines.includes("alt: Crates of damsons from each farm"),
      notes: lines.some((l) => /^\{[a-z0-9]+\} Hollowby End sent the most\.$/u.test(l)),
      empty: /empty placeholder/u.test(slide),
      files: slideFiles(file).length,
    }).toEqual({
      exit: 0,
      said: true,
      notWritten: false,
      title: true,
      table: true,
      rows: [true, true, true],
      alt: true,
      notes: true,
      empty: false,
      files: 2,
    });
  });
});

describe("with an anchor on its first line", () => {
  afterEach(removeCopies);

  const slides = (file: string): string => join(`${file}.ao`, "slides");

  async function deck(name: string): Promise<string> {
    const file = written(name, new Uint8Array());
    rmSync(file);
    expect((await ao("new", file)).exit).toBe(0);
    writeFileSync(join(slides(file), "02a.md"), '# slide · layout "Title Only"\ntitle: Weir gates\n');
    writeFileSync(join(slides(file), "02b.md"), '# slide · layout "Title Only"\ntitle: Eel ladders\n');
    expect((await ao("save", file)).exit).toBe(0);
    return file;
  }

  it("adds a new slide whose head line carries an anchor the deck does not have, and says its own", async () => {
    const file = await deck("Weir gates.pptx");
    writeFileSync(
      join(slides(file), "03a.md"),
      [
        '# {k2m4np} slide 4 · layout "Title Only"',
        "{t4b8cd} title: Two more gates by autumn",
        "{w3x5zz} text box · x 0.92 y 2.20 w 6.00 h 0.60: The lower gate sticks",
        "",
      ].join("\n"),
    );
    const saved = await ao("save", file);
    const said = [...saved.text.matchAll(/\{k2m4np\}[^\n]*read as a new slide, now \{([a-z0-9]+)\}/gu)];
    expect({ exit: saved.exit, said: said.length, times: saved.text.split("{k2m4np}").length - 1 }).toEqual({
      exit: 0,
      said: 1,
      times: 1,
    });
    const slide = await reread(file, 4);
    expect(slide).toContain(`# {${said[0]?.[1] ?? ""}} slide 4`);
    expect(slide).toContain("Two more gates by autumn");
    expect(slide).toContain("The lower gate sticks");
  });
});

describe("with no layout named", () => {
  afterEach(removeCopies);

  async function made(lines: readonly string[]) {
    const file = written("Beds.pptx", new Uint8Array());
    rmSync(file);
    await ao("new", file);
    writeFileSync(join(`${file}.ao`, "slides/01a.md"), `${lines.join("\n")}\n`);
    return { file, ...(await ao("save", file)) };
  }

  it.each([
    [["title: Beans"], "Title Only"],
  ])("a new slide that names no layout, with %j, is read as %s", async (lines, layout) => {
    const { file, exit, text } = await made(["# slide", ...lines]);
    expect(exit, text).toBe(0);
    expect(text).toContain(`names no layout: read as \`layout "${layout}"\``);
    expect(readFileSync(slidePath(file, 2), "utf8")).toContain(`slide 2 · layout "${layout}"`);
  });

  it("a slide whose lines name no place is refused, with the layouts to choose from", async () => {
    const { exit, text } = await made(["# slide", "rectangle · x 1 y 2 w 3 h 1: Beans"]);
    expect(exit).toBe(1);
    expect(text).toContain("starts with its layout");
  });
});

describe("several slides in one file", () => {
  afterEach(removeCopies);

  const LEEKS = ['# slide · layout "Title and Content"', "title: Leeks", "content:", "- Sow in March", "- Hoe in May"];

  const PEAS = ['# slide · layout "Title and Content"', "title: Peas", "content:", "- Stake them early", "notes: Bring twine."];

  const KALE = ["# slide", "title: Kale", "content:", "- Net it"];

  async function made(): Promise<string> {
    const file = written("Beds.pptx", new Uint8Array());
    rmSync(file);
    await ao("new", file);
    return file;
  }

  const put = (file: string, name: string, lines: readonly string[]): void => writeFileSync(join(`${file}.ao`, "slides", name), `${lines.join("\n")}\n`);

  /** Each slide of the folder by its title and the words of its list and notes, in order. */
  const slides = (file: string): string[] =>
    readdirSync(join(`${file}.ao`, "slides")).sort().slice(1).map((f) => {
      const text = readFileSync(join(`${file}.ao`, "slides", f), "utf8");
      return ["Leeks", "Peas", "Kale", "Sow in March", "Hoe in May", "Stake them early", "Bring twine.", "Net it", "Beans"].filter((w) => text.includes(w)).join(" / ");
    });

  it.each([
    ["one right under another", []],
  ])("three slides in a new file, %s", async (_, between) => {
    const file = await made();
    put(file, "01a.md", [...LEEKS, ...between, ...PEAS, ...between, ...KALE]);
    const { exit, text } = await ao("save", file);
    expect(exit, text).toBe(0);
    expect(text).toMatch(/slides\/01a\.md line 1: the 3 slides typed in this file are read as a file each/u);
    expect(slides(file)).toEqual(["Leeks / Sow in March / Hoe in May", "Peas / Stake them early / Bring twine.", "Kale / Net it"]);
  });

  it("a slide typed under a slide that stands goes right after it, and one that is refused stays to be mended", async () => {
    const file = await made();
    put(file, "01a.md", LEEKS);
    put(file, "01b.md", ['# slide · layout "Title Only"', "title: Beans"]);
    expect((await ao("save", file)).exit).toBe(0);
    const at = slidePath(file, 2);
    writeFileSync(at, `${readFileSync(at, "utf8").replace("Hoe in May", "Hoe in June")}\n${PEAS.join("\n").replace("Title and Content", "Beds")}\n`);
    const first = await ao("save", file);
    expect(first.exit).toBe(1);
    expect(slides(file).map((s) => s.split(" / ")[0])).toEqual(["Leeks", "Peas", "Beans"]);
    const peas = join(`${file}.ao`, "slides", readdirSync(join(`${file}.ao`, "slides")).sort()[2] ?? "");
    writeFileSync(peas, readFileSync(peas, "utf8").replace('"Beds"', '"Title and Content"'));
    const { exit, text } = await ao("save", file);
    expect(exit, text).toBe(0);
    expect(slides(file)).toEqual(["Leeks / Sow in March", "Peas / Stake them early / Bring twine.", "Beans"]);
  });
});

describe("with a number on its first line", () => {
  afterEach(removeCopies);

  const head = (n: string, title: string): string => `# slide${n} · layout "Title Only"\ntitle: ${title}\n`;

  /** A deck of a title slide, "Wash" and "Fill", and what a save says of `text` typed as slides/`name`. */
  async function typed(name: string, text: string): Promise<{ file: string; said: string }> {
    const { file } = await newDeck(head("", "Wash"));
    writeFileSync(join(dirname(slidePath(file, 2)), "02a.md"), head("", "Fill"));
    expect((await ao("save", file)).exit).toBe(0);
    writeFileSync(join(dirname(slidePath(file, 2)), name), text);
    const save = await ao("save", file);
    expect(save.exit, save.text).toBe(0);
    return { file, said: save.text.split("\n").find((l) => l.includes("slide added from layout")) ?? "" };
  }

  const titleAt = (file: string, n: number): string => /\btitle · [^\n]*\n(?: {2}\{\w+\} )?(\w+)/u.exec(readFileSync(slidePath(file, n), "utf8"))?.[1] ?? "";

  it("says the file name that puts it where its first line says, and that name does", async () => {
    const { file, said } = await typed("01a.md", head(" 4", "Rinse"));
    expect(titleAt(file, 2)).toBe("Rinse");
    const name = /it is slide 2, .* rename its file `slides\/([^`]+)` to put it at 4/u.exec(said)?.[1] ?? "";
    expect(name, said).not.toBe("");
    const path = slidePath(file, 2);
    renameSync(path, join(dirname(path), name));
    const save = await ao("save", file);
    expect(save.exit, save.text).toBe(0);
    expect([2, 3, 4].map((n) => titleAt(file, n))).toEqual(["Wash", "Fill", "Rinse"]);
    expect(basename(slidePath(file, 4))).toMatch(/^04-/u);
  });
});

describe("in place of a slide that stands", () => {
  afterEach(removeCopies);

  /** The slide's file written anew. */
  const ANEW = '# slide · layout "Title Only"\ntitle: Garganey passage\n';

  it("names the deleted slide's number line, written under the slide that replaced it, as the one to delete", async () => {
    const file = written("Garganey.pptx", new Uint8Array());
    rmSync(file);
    expect((await ao("new", file)).exit).toBe(0);
    writeFileSync(
      join(`${file}.ao`, "slides/01a.md"),
      ['# slide · layout "Title Only"', "title: Garganey passage", ""].join("\n"),
    );
    expect((await ao("save", file)).exit).toBe(0);
    const path = slidePath(file, 2);
    const [line, old] = /^\{([a-z0-9]+)\} slide number · .*$/mu.exec(readFileSync(path, "utf8")) ?? ["", ""];
    writeFileSync(path, `${ANEW}${line}\n`);
    // The number line asks what the new slide gets: the slide's own takes its place.
    const second = await ao("save", file);
    expect(second.text).toMatch(/; its slide number comes with the layout, its line now the slide's own$/mu);
    expect(second.text).not.toMatch(/not written/u);
    pieceAdded(file, 2, line);
    const third = await ao("save", file);
    const own = "is not a piece of this deck: this slide's own slide number is \\{[a-z0-9]+\\}, on line \\d+";
    expect(third.text).toMatch(new RegExp(`\\{${old}\\} ${own}: delete this line`, "u"));
    const now = slidePath(file, 2);
    writeFileSync(now, readFileSync(now, "utf8").replace(new RegExp(`^\\{${old}\\} [^\\n]*\\n`, "mu"), ""));
    expect((await ao("save", file)).text).toMatch(/^Nothing to save/u);
  });
});

describe("a slide the save does not write", () => {
  afterEach(removeCopies);

  /** A deck of two sections, `peat` of slides 1 and 2, `loam` of 3 and 4. */
  async function soils(): Promise<{ file: string; dir: string }> {
    const file = written("Soils.pptx", new Uint8Array());
    rmSync(file);
    await ao("new", file);
    const dir = join(`${file}.ao`, "slides");
    for (const f of readdirSync(dir)) rmSync(join(dir, f));
    ["peat", "peat", "loam", "loam"].forEach((section, i) =>
      writeFileSync(join(dir, `0${i + 1}.md`), `# slide · layout "Title Only" · section "${section}"\ntitle: Soil ${i + 1}\n`),
    );
    expect((await ao("save", file)).exit).toBe(0);
    return { file, dir };
  }

  /** The slides of the file in order, by their titles, as a copy of it opened anew has them. */
  async function titles(file: string): Promise<string[]> {
    const copy = written("Anew.pptx", new Uint8Array(readFileSync(file)));
    await ao("open", copy);
    const dir = join(`${copy}.ao`, "slides");
    return readdirSync(dir).sort().map((f) => /Soil \d/u.exec(readFileSync(join(dir, f), "utf8"))?.[0] ?? "");
  }

  it.each([
    ["a new slide", (dir: string) => writeFileSync(join(dir, "03z.md"), '# slide · layout "Title Only" · section "peat"\ntitle: Soil 5\n')],
    ["a copied slide", (dir: string, one: string) => {
      copyFileSync(one, join(dir, "02z.md"));
      writeFileSync(join(dir, "02z.md"), readFileSync(one, "utf8").replace('"peat"', '"clay"').replace("Soil 1", "Soil 5"));
      writeFileSync(join(dir, "03z.md"), readFileSync(one, "utf8").replace('"peat"', '"clay"').replace("Soil 1", "Soil 6"));
    }],
  ] as const)("is not in the file where the receipt says %s is not written", async (_, put) => {
    const { file, dir } = await soils();
    put(dir, slidePath(file, 1));
    const four = slidePath(file, 4);
    writeFileSync(four, readFileSync(four, "utf8").replace("Soil 4", "Soil 9"));
    const s = await ao("save", file);
    expect(s.exit).toBe(1);
    expect(s.text).toMatch(/^- slides\/03z\.md line 1: .*not written/imu);
    expect(await titles(file)).toEqual(["Soil 1", "Soil 2", "Soil 3", "Soil 9"]);
  });
});

describe("in a deck of no slides", () => {
  afterAll(removeCopies);

  test("a deck of no slides lists its layouts, and its first save writes the slides", async () => {
    const bare = written("Bare.pptx", smallDeck("Bare", []));
    const opened = await ao("open", bare);
    expect(opened.text).toMatch(/- "Title and Content": title, content/u);
    writeFileSync(join(`${bare}.ao`, "slides", "01.md"), '# slide · layout "Title Only"\ntitle: Tides\n');
    expect(await ao("save", bare)).toMatchObject({ exit: 0 });
    expect(savedDeck(bare).deck.slides).toHaveLength(1);
  });
});
