// The ⚑ lines of a slide's file are ao's own: copied, moved or typed they cost a save nothing, and one deleted puts
// its piece back.
import { readdirSync, readFileSync, rmSync, writeFileSync } from "node:fs";
import { join } from "node:path";
import { box, type GPiece, writePptx } from "@agentic-office/bench/generator/pptx";
import { afterEach, describe, expect, it } from "vitest";
import { ao, edit, slidePath } from "./testing/deck-folder.ts";
import { partsRewritten } from "./testing/decks.ts";
import { removeCopies, written } from "./testing/files.ts";

afterEach(removeCopies);

describe("passed over", () => {
  /** A deck with a list on slide 2, a text box, a table and notes on slide 3, saved; then the list set to 16 pt. */
  async function hill(): Promise<string> {
    const file = written("Hill.pptx", new Uint8Array());
    rmSync(file);
    expect((await ao("new", file)).exit).toBe(0);
    const slides = join(`${file}.ao`, "slides");
    writeFileSync(join(slides, "02.md"), '# slide · layout "Title and Content"\ntitle: Pack for the hill\ncontent:\n  • Bring gloves\n  • Bring string\n  • Bring soup\n');
    writeFileSync(
      join(slides, "03.md"),
      '# slide · layout "Title Only"\ntitle: Ferns by the wall\ntext box · x 1.00 y 2.00 w 6.00 h 0.60: Moss\ntable · x 1.00 y 3.00 w 6.00 h 1.20\n  | Fern | Height |\n  | Hart | 0.4 m |\n  | Male | 1.1 m |\nnotes: Say where the wall is.\n',
    );
    expect((await ao("save", file)).exit).toBe(0);
    edit(file, 2, (t) => t.replace(/^(\{\w+\} content · x [\d.]+ y [\d.]+ w [\d.]+ h [\d.]+)/mu, "$1 · text 16 pt"));
    expect((await ao("save", file)).exit).toBe(0);
    expect(readFileSync(slidePath(file, 2), "utf8")).toContain("(delete this line to put it back)");
    return file;
  }

  const edit = (file: string, n: number | string, f: (text: string) => string): void => {
    const path = typeof n === "number" ? slidePath(file, n) : join(`${file}.ao`, n);
    const text = readFileSync(path, "utf8");
    expect(f(text)).not.toBe(text);
    writeFileSync(path, f(text));
  };

  const FLAG = "⚑ seen, and left as it is";

  /** `lines` put under the first line `find` matches. */
  const under = (find: RegExp, ...lines: string[]) => (text: string): string => {
    const all = text.split("\n");
    const at = all.findIndex((l) => find.test(l));
    expect(at).toBeGreaterThanOrEqual(0);
    return [...all.slice(0, at + 1), ...lines, ...all.slice(at + 1)].join("\n");
  };

  const PLACES: readonly (readonly [string, number | string, (text: string) => string])[] = [
    ["at the left edge among a list's lines", 2, under(/Bring gloves/u, FLAG)],
    ["in master.md", "master.md", (t) => `${t.trimEnd()}\n${FLAG}\n`],
  ];

  const silent = (text: string): void => {
    expect(text).not.toMatch(/not written|not read|Not saved|read only|put back/iu);
  };

  describe("a ⚑ line typed or changed", () => {
    it.each(PLACES)("%s costs a save nothing", async (_, n, to) => {
      const file = await hill();
      edit(file, n, to);
      edit(file, 3, (t) => t.replace(": Moss", ": Moss and lichen"));
      const s = await ao("save", file);
      expect(s.exit, s.text).toBe(0);
      expect(s.text).toMatch(/^Saved Hill\.pptx: 1 change written\./u);
      silent(s.text);
      const now = [2, 3].map((k) => readFileSync(slidePath(file, k), "utf8")).join("\n");
      expect(now).toContain(": Moss and lichen");
      expect(now).toMatch(/\} content · .* · text 16 pt/u);
      expect(now).not.toMatch(/seen, and left|on purpose/u);
      expect((await ao("save", file)).text).toMatch(/^Nothing to save/u);
    });
  });

  describe("a ⚑ line that offers to put its piece back", () => {
    it("puts nothing back where a new piece's line is typed above it", async () => {
      const file = await hill();
      edit(file, 2, under(/Bring soup/u, "text box · x 8.00 y 6.00 w 3.00 h 0.60: Tea"));
      const s = await ao("save", file);
      expect(s.exit, s.text).toBe(0);
      expect(s.text).toMatch(/^Saved Hill\.pptx: 1 change written\./u);
      expect(readFileSync(slidePath(file, 2), "utf8")).toMatch(/\} content · .* · text 16 pt/u);
    });

    it("puts the piece back where it is deleted, as before", async () => {
      const file = await hill();
      edit(file, 2, (t) => t.split("\n").filter((l) => !/^\s*⚑/u.test(l)).join("\n"));
      const s = await ao("save", file);
      expect(s.exit, s.text).toBe(0);
      expect(s.text).toMatch(/put back to its look and place/u);
      expect(readFileSync(slidePath(file, 2), "utf8")).not.toMatch(/text 16 pt/u);
    });
  });
});

describe("under another line", () => {
  /** A new deck whose slide 2 lists three things to bring, saved, and then, with `size`, set to that size; its path. */
  async function notes(name: string, size: number | null): Promise<string> {
    const file = written(name, new Uint8Array());
    rmSync(file);
    expect((await ao("new", file)).exit).toBe(0);
    const theme = readFileSync(join(`${file}.ao`, "theme.md"), "utf8");
    const layout = /^- "([^"]+)": title, content · /mu.exec(theme)?.[1] ?? "";
    writeFileSync(
      join(`${file}.ao`, "slides/02.md"),
      [`# slide · layout "${layout}"`, "title: Pack for the hill", "content:", "  • Bring gloves", "  • Bring string", "  • Bring soup", ""].join("\n"),
    );
    expect((await ao("save", file)).exit).toBe(0);
    if (size === null) return file;
    edit(file, (t) => t.replace(/^(\{[a-z0-9]+\} content · x [\d.]+ y [\d.]+ w [\d.]+ h [\d.]+)/mu, `$1 · text ${size} pt`));
    expect((await ao("save", file)).exit).toBe(0);
    return file;
  }

  const edit = (file: string, f: (text: string) => string): void => {
    const path = slidePath(file, 2);
    const text = readFileSync(path, "utf8");
    const next = f(text);
    expect(next).not.toBe(text);
    writeFileSync(path, next);
  };

  it("puts nothing back for a ⚑ line a new line typed above it leaves under another", async () => {
    const file = await notes("Pack for the hill.pptx", 16);
    expect(readFileSync(slidePath(file, 2), "utf8")).toMatch(/\} • Bring gloves\n {4}⚑ 16 pt where the deck's /u);
    edit(file, (t) => t.replace("} • Bring gloves\n", "} • Bring gloves\n  • Bring tea\n"));
    const s = await ao("save", file);
    expect(s.text).toMatch(/: a line added after \{[a-z0-9]+\}: "Bring tea"$/mu);
    expect(s.text).not.toMatch(/put back/u);
    const after = readFileSync(slidePath(file, 2), "utf8");
    expect(after).toMatch(/^\{[a-z0-9]+\} content · .* · text 16 pt · /mu);
    expect(after).toMatch(/\} • Bring gloves\n {4}⚑ 16 pt where the deck's [^\n]*\n {2}\{[a-z0-9]+\} • Bring tea\n/u);
  });

  it("names a ⚑ line written by hand under a paragraph as not read, with the line that sets its size", async () => {
    const file = await notes("Pack for the hill by hand.pptx", null);
    edit(file, (t) => t.replace("} • Bring string\n", "} • Bring string\n    ⚑ 16 pt where the deck's body text is 24 pt\n"));
    const s = await ao("save", file);
    const line = s.text.split("\n").find((l) => l.includes("⚑ line is what a save writes")) ?? "";
    expect(line).toMatch(
      /not written: a ⚑ line is what a save writes, and one written by hand is not read: write `text 16 pt` on \{[a-z0-9]+\}'s line to set that size$/u,
    );
  });

  it("writes every line of a save whose new line was typed above a ⚑ line, and leaves none unwritten", async () => {
    const file = await notes("Pack for the hill again.pptx", 16);
    edit(file, (t) => t.replace("} • Bring gloves\n", "} • Bring gloves\n  • Bring tea\n"));
    const s = await ao("save", file);
    expect({ exit: s.exit, first: s.text.split("\n")[0] }).toEqual({
      exit: 0,
      first: "Saved Pack for the hill again.pptx: 1 change written.",
    });
    expect(s.text).not.toMatch(/not written|Not written|put back/u);
    const after = readFileSync(slidePath(file, 2), "utf8");
    expect(after).toMatch(/\} • Bring gloves\n {4}⚑ 16 pt where the deck's [^\n]*\n {2}\{[a-z0-9]+\} • Bring tea\n/u);
    expect(after).toMatch(/^\{[a-z0-9]+\} content · .* · text 16 pt · /mu);
  });
});

describe("counted in deck.md", () => {
  const title = (text: string): GPiece => ({
    kind: "shape",
    name: "Title 1",
    ph: { type: "title", idx: 0 },
    body: { paras: [{ runs: [{ text }] }] },
  });

  const words = (id: number, text: string, size: number, at: ReturnType<typeof box>): GPiece => ({
    kind: "shape",
    name: `Words ${id}`,
    textBox: true,
    box: at,
    body: { paras: [{ runs: [{ text, size }] }], autofit: "none" },
  });

  /** Slide 1: large words taller than their box, over empty slide. Slide 2: words over a second box, and a third box. */
  function deck(): string {
    const bytes = writePptx({
      title: "Sagger tally",
      theme: {
        name: "Office",
        colors: {
          dk1: "000000",
          lt1: "FFFFFF",
          dk2: "44546A",
          lt2: "E7E6E6",
          accent1: "4472C4",
          accent2: "ED7D31",
          accent3: "A5A5A5",
          accent4: "FFC000",
          accent5: "5B9BD5",
          accent6: "70AD47",
          hlink: "0563C1",
          folHlink: "954F72",
        },
        major: "Calibri Light",
        minor: "Calibri",
      },
      sectionTitleSize: 40,
      slides: [
        {
          layout: "Title Only",
          pieces: [title("Sagger tally"), words(2, "bisque first, raku if we must", 110, box(0.9, 2.1, 11.5, 3.4))],
        },
        {
          layout: "Title Only",
          pieces: [
            title("Raku by dusk"),
            words(2, "nine pots of the slow bisque stand on the lower bats until dusk", 18, box(0.9, 2, 3, 0.4)),
            words(3, "raku takes two hours", 18, box(0.9, 2.45, 3, 0.8)),
            words(4, "groundhog earthenware", 18, box(8, 2, 4, 2)),
          ],
        },
      ],
      charts: [],
      media: [],
    });
    return written("Sagger.pptx", bytes);
  }

  /** For each slide, the ⚑ deck.md counts on its line and the ⚑ lines its own file prints. */
  function counts(file: string): { counted: number[]; printed: number[] } {
    const listed = readFileSync(join(`${file}.ao`, "deck.md"), "utf8").match(/^slides\/.*$/gmu) ?? [];
    const n = readdirSync(join(`${file}.ao`, "slides")).length;
    return {
      counted: listed.map((l) => Number(/ · (\d+) ⚑$/u.exec(l)?.[1] ?? 0)),
      printed: Array.from({ length: n }, (_, i) => readFileSync(slidePath(file, i + 1), "utf8").match(/^ *⚑/gmu)?.length ?? 0),
    };
  }

  const LARGE = /^\{[a-z0-9]+\} text box .*: bisque first/u;

  const PAST = / · needs \d\.\d\d in, \d\.\d\d in past its box onto empty slide · /u;

  it("counts the ⚑ a save prints: words its narrower box breaks, and words it made run farther", async () => {
    const file = deck();
    await ao("open", file);
    edit(file, 1, LARGE, (l) => l.replace(" h 3.40 ", " h 2.60 "));
    edit(file, 2, /: groundhog earthenware$/u, (l) => l.replace(" w 4.00 ", " w 1.00 "));
    const saved = await ao("save", file);
    expect(saved.text).toContain("2 changes written");
    expect(readFileSync(slidePath(file, 1), "utf8")).toMatch(/^ {2}⚑ overflows by \d\.\d\d in \(needs \d\.\d\d in\)/mu);
    expect(readFileSync(slidePath(file, 2), "utf8")).toMatch(/^ {2}⚑ ".*" breaks "/mu);
    const { counted, printed } = counts(file);
    expect(counted).toEqual(printed);
  });

  it("calls no fault of a save an overflow another program put in the file since ao open", async () => {
    const file = deck();
    await ao("open", file);
    // The third box of slide 2, one line of 18 pt, made lower than its words by another program.
    const lower = (xml: string): string =>
      xml.replace(/(<a:ext cx="\d+" cy=")1828800("\/>(?:(?!<p:sp>).)*groundhog earthenware)/su, "$1182880$2");
    writeFileSync(file, partsRewritten(readFileSync(file), (d) => [d.slides[1]?.part].filter((x) => x !== undefined), lower));
    expect((await ao("open", file)).text).toContain("changed on disk since the folder was laid out");
    const third = (): string => readFileSync(slidePath(file, 2), "utf8").split("\n").find((l) => l.endsWith(": groundhog earthenware")) ?? "";
    expect(third()).toMatch(PAST);
    edit(file, 2, /: Raku by dusk$/u, (l) => l.replace("dusk", "noon"));
    const saved = await ao("save", file);
    expect(saved.text).toContain("1 change written");
    expect(third()).toMatch(PAST);
    const anchor = /^\{([a-z0-9]+)\}/u.exec(third())?.[1] ?? "none";
    expect(saved.text).not.toContain(`{${anchor}}`);
    const { counted, printed } = counts(file);
    expect(counted).toEqual(printed);
  });
});
