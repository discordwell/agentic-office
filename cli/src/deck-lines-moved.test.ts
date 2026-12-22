// A line of words moved to another box, title or place takes its words with it and no bullet or look that place has
// not.
import { readFileSync, rmSync, writeFileSync } from "node:fs";
import { join } from "node:path";
import { afterEach, describe, expect, it } from "vitest";
import { ao, reread, slidePath } from "./testing/deck-folder.ts";
import { removeCopies, written } from "./testing/files.ts";
import { newDeck, slideXml } from "./testing/new-deck.ts";

afterEach(removeCopies);

/** The first layout whose placeholders are `places`, by theme.md. */
function layoutWith(file: string, places: string): string {
  const theme = readFileSync(join(`${file}.ao`, "theme.md"), "utf8");
  const name = new RegExp(`^- "([^"]+)": ${places} · `, "mu").exec(theme)?.[1];
  if (name === undefined) throw new Error(`no layout's placeholders are ${places}`);
  return name;
}

describe("every line of a box", () => {
  const BOX = ["Skein work", "Carding comes first", "Spinning comes after"];

  /** A deck whose slide 2 has a title, a left and a right placeholder of one line each, and a text box of BOX. */
  async function loomDeck(): Promise<string> {
    const file = written("Looms.pptx", new Uint8Array());
    rmSync(file);
    expect((await ao("new", file)).exit).toBe(0);
    writeFileSync(
      join(`${file}.ao`, "slides/01a.md"),
      [
        `# slide · layout "${layoutWith(file, "title, left, right")}"`,
        "title: Loom rota",
        "left:",
        "  Warp threads",
        "right:",
        "  Heddle checks",
        `text box · x 0.60 y 5.40 w 12.00 h 1.00: ${BOX[0] ?? ""}`,
        ...BOX.slice(1).map((t) => `  ${t}`),
        "",
      ].join("\n"),
    );
    expect((await ao("save", file)).exit).toBe(0);
    return file;
  }

  /** Slide 2's box lines moved under the right placeholder's line, `reword` applied to each, the box's line deleted. */
  function movedIntoRight(file: string, reword: (line: string) => string = (l) => l): void {
    const path = slidePath(file, 2);
    const lines = readFileSync(path, "utf8").split("\n");
    const box = lines.findIndex((l) => / text box · /u.test(l));
    const paras = lines.slice(box + 1, box + 1 + BOX.length).map(reword);
    const kept = lines.filter((_, i) => i < box || i > box + BOX.length);
    const right = kept.findIndex((l) => l.endsWith("Heddle checks"));
    writeFileSync(path, [...kept.slice(0, right + 1), ...paras, ...kept.slice(right + 1)].join("\n"));
  }

  /** Each piece line of a slide's file with the words of the paragraph lines under it. */
  function pieces(text: string): string[] {
    const out: string[] = [];
    for (const l of text.split("\n")) {
      const head = /^\{[a-z0-9]+\} ([a-z ]+?) · /u.exec(l);
      if (head !== null) {
        const words = / · [^:]*: (\S.*)$/u.exec(l)?.[1];
        out.push(words === undefined ? (head[1] ?? "") : `${head[1] ?? ""} | ${words}`);
      }
      const para = /^ {2}\{[a-z0-9]+\} (?:• )?(.+)$/u.exec(l);
      if (para !== null && out.length > 0) out[out.length - 1] += ` | ${para[1] ?? ""}`;
    }
    return out;
  }

  describe("a box's paragraphs moved into a placeholder and the box deleted", () => {
    it("moves every paragraph, the last one too, and deletes the box", async () => {
      const file = await loomDeck();
      movedIntoRight(file);
      const s = await ao("save", file);
      expect(s.text).not.toMatch(/Not written/u);
      expect(pieces(await reread(file, 2))).toEqual([
        "title | Loom rota",
        "left | Warp threads",
        `right | Heddle checks | ${BOX.join(" | ")}`,
        "slide number | ⟦slide number⟧",
      ]);
      expect(s.exit).toBe(0);
    });

    it("keeps the box a refused move leaves a paragraph in, saying so in words", async () => {
      const file = await loomDeck();
      // The last line's words take a tag a slide's text does not carry: its edit is refused, and so its move.
      movedIntoRight(file, (l) => l.replace("comes after", "comes <kbd>after</kbd>"));
      const s = await ao("save", file);
      expect(s.text).toMatch(
        / text box deleted\. Not written: .*\{[a-z0-9]+\}, moved out of it, is not written/u,
      );
      expect(s.text).not.toMatch(/Not written: [a-z]+_[a-z_]+:/u);
      expect(s.text).not.toMatch(/^- .* text box deleted$/mu);
      expect(pieces(await reread(file, 2))).toEqual([
        "title | Loom rota",
        "left | Warp threads",
        `right | Heddle checks | ${BOX.slice(0, 2).join(" | ")}`,
        "slide number | ⟦slide number⟧",
        `text box | ${BOX[2] ?? ""}`,
      ]);
      expect(s.exit).toBe(1);
    });
  });
});

describe("its bullet", () => {
  const SLIDE = [
    '# slide · layout "Title and Content"',
    "title:",
    "  Baskets",
    "content:",
    "  Soak",
    "  Peel",
    "  Weave",
    "text box · x 7.00 y 4.00 w 5.00 h 0.90:",
    "  Willow first",
    "  Hazel next",
  ].join("\n");

  /** The line of `words` put right under the one of `under`, saved; the slide's file then, and the receipt. */
  async function moved(words: string, under: string, as = (line: string): string => line): Promise<{ file: string; text: string; said: string }> {
    const { file } = await newDeck(SLIDE);
    const path = slidePath(file, 2);
    const ls = readFileSync(path, "utf8").split("\n");
    const line = ls.find((l) => l.endsWith(words)) ?? "";
    writeFileSync(path, ls.filter((l) => l !== line).flatMap((l) => (l.endsWith(under) ? [l, as(line)] : [l])).join("\n"));
    const s = await ao("save", file);
    expect(s.exit, s.text).toBe(0);
    expect((await ao("save", file)).text).toMatch(/^Nothing to save/u);
    return { file, text: readFileSync(path, "utf8"), said: s.text };
  }

  it("draws none where its bullet was taken off as it was moved", async () => {
    const { text } = await moved("• Peel", "Willow first", (l) => l.replace("• ", ""));
    expect(text).toMatch(/\} Willow first\n {2}\{\w+\} Peel\n/u);
  });

  it("draws none in a title", async () => {
    const { text } = await moved("• Peel", "Baskets");
    expect(text).toMatch(/\} Baskets\n {2}\{\w+\} Peel\n/u);
  });
});

describe("a title's lines", () => {
  const TWO = ["title:", "  Boats by quay", "  and by season"];

  const ONE = ["title:", "  Boats by quay"];

  const BOX = ["text box · x 1.00 y 2.00 w 6.00 h 1.20:", "  Ropes", "  Sails"];

  /** The deck with `title` and a box on slide 2, its file saved after `edit`, whose lines are the slide's. */
  async function saved(title: readonly string[], edit: (ls: string[]) => string[]): Promise<{ file: string; words: string[][]; text: string }> {
    const { file } = await newDeck(['# slide · layout "Title Only"', ...title, ...BOX].join("\n"));
    const path = slidePath(file, 2);
    writeFileSync(path, edit(readFileSync(path, "utf8").split("\n")).join("\n"));
    const s = await ao("save", file);
    expect(s.exit, s.text).toBe(0);
    expect((await ao("save", file)).text).toMatch(/^Nothing to save/u);
    const bodies = [...slideXml(file, 2).matchAll(/<p:txBody>.*?<\/p:txBody>/gsu)].map(([b]) => [...b.matchAll(/<a:t>([^<]*)</gu)].map((m) => m[1] ?? ""));
    return { file, words: bodies.filter((b) => b.join("") !== "2"), text: readFileSync(path, "utf8") };
  }

  /** The lines with the one of `words` taken out and put right under the one of `under`. */
  const moved = (words: string, under: string) => (ls: string[]): string[] => {
    const line = ls.find((l) => l.endsWith(` ${words}`)) ?? "";
    return ls.filter((l) => l !== line).flatMap((l) => (l.endsWith(` ${under}`) ? [l, line] : [l]));
  };

  it("trade places", async () => {
    const { words } = await saved(TWO, moved("Boats by quay", "and by season"));
    expect(words).toEqual([["and by season", "Boats by quay"], ["Ropes", "Sails"]]);
  });

  it("leave the title to a line typed in it", async () => {
    const { words } = await saved(ONE, (ls) => moved("Boats by quay", "Ropes")(ls).flatMap((l) => (/^\{\w+\} title · /u.test(l) ? [l, "  Ships and seasons"] : [l])));
    expect(words).toEqual([["Ships and seasons"], ["Ropes", "Boats by quay", "Sails"]]);
  });
});

describe("onto a piece's line", () => {
  /**
   * A deck whose slide 2 holds `paras` in its content, then the first one's line taken out and written, with its anchor,
   * as a title line above the content, with the lines `under` (by their words) moved from the content to under it.
   */
  async function anchorOnTitle(paras: readonly string[], under: readonly string[]): Promise<string> {
    const file = written("Heddles.pptx", new Uint8Array());
    rmSync(file);
    await ao("new", file);
    writeFileSync(
      join(`${file}.ao`, "slides/01a.md"),
      [`# slide · layout "${layoutWith(file, "title, content")}"`, "content:"]
        .concat(paras.map((p) => `  ${p}`), [""])
        .join("\n"),
    );
    expect((await ao("save", file)).exit).toBe(0);
    const path = slidePath(file, 2);
    const lines = readFileSync(path, "utf8").split("\n");
    const first = lines.find((l) => l.endsWith(` ${paras[0] ?? ""}`)) ?? "";
    const moved = lines.filter((l) => under.some((w) => l.endsWith(` ${w}`)));
    const anchor = /\{([a-z0-9]+)\}/u.exec(first)?.[1] ?? "";
    const edited = lines.filter((l) => l !== first && !moved.includes(l));
    const content = edited.findIndex((l) => / content · /u.test(l));
    edited.splice(
      content,
      0,
      `{${anchor}} title · x 0.60 y 0.42 w 12.13 h 1.25 · fits: ${paras[0] ?? ""}`,
      ...moved,
    );
    writeFileSync(path, edited.join("\n"));
    return file;
  }

  it("keeps a paragraph whose anchor heads a title line, and names the line to write", async () => {
    const file = await anchorOnTitle(["Heddle roster", "Pirn keepers on each bench"], []);
    const s = await ao("save", file);
    expect(s.text).not.toMatch(/deleted: "Heddle roster"/u);
    expect(s.text).toMatch(
      /: not written: \{[a-z0-9]+\} is the anchor of a paragraph, not of a piece: .*`title: Heddle roster` with no anchor/u,
    );
    expect(await reread(file, 2)).toMatch(/^ {2}\{[a-z0-9]+\} (?:• )?Heddle roster$/mu);
    // The line kept as written stands above the content's block, whose lines stay its own: a save again deletes none.
    expect((await ao("save", file)).text).not.toMatch(/^- .* deleted: /mu);
    expect(await reread(file, 2)).toMatch(/^ {2}\{[a-z0-9]+\} (?:• )?Pirn keepers on each bench$/mu);
  });
});

describe("from a box's line to lines under it", () => {
  const BOX = /^(\{[a-z0-9]+\} text box · x 8\.00 y 2\.00 w 4\.00 h 1\.50)[^\n]*: \+38% since spring$/mu;

  /** A new deck with a slide holding a box of one line of words, saved: the deck's path. */
  async function boxed(name: string): Promise<string> {
    const file = written(name, new Uint8Array());
    rmSync(file);
    await ao("new", file);
    writeFileSync(
      join(`${file}.ao`, "slides", "02.md"),
      [
        '# slide · layout "Title Only"',
        "title: Damson yields",
        "text box · x 8.00 y 2.00 w 4.00 h 1.50 · text 24 pt: +38% since spring",
        "",
      ].join("\n"),
    );
    const save = await ao("save", file);
    if (save.exit !== 0 || !BOX.test(readFileSync(slidePath(file, 2), "utf8")))
      throw new Error(save.text);
    return file;
  }

  it("puts lines written under a box in place of the words its line held", async () => {
    const file = await boxed("Damson.pptx");
    const path = slidePath(file, 2);
    writeFileSync(
      path,
      readFileSync(path, "utf8").replace(
        BOX,
        "$1 · text 24 pt\n  Past yields do not promise future crates.\n  From the orchard ledger.",
      ),
    );
    const receipt = (await ao("save", file)).text;
    const now = await reread(file, 2);
    expect({
      old: now.includes("+38% since spring"),
      first: now.includes("Past yields do not promise future crates."),
      second: now.includes("From the orchard ledger."),
      said: receipt.includes('"+38% since spring"'),
    }).toEqual({ old: false, first: true, second: true, said: true });
  });

  it("names a box's words taken off its line with no line under it to take them as kept", async () => {
    const file = await boxed("Damson again.pptx");
    const path = slidePath(file, 2);
    writeFileSync(path, readFileSync(path, "utf8").replace(BOX, "$1 · text 24 pt"));
    const save = await ao("save", file);
    expect({
      exit: save.exit,
      named: /Not written[\s\S]*"\+38% since spring"/u.test(save.text),
      kept: (await reread(file, 2)).includes("+38% since spring"),
    }).toEqual({ exit: 1, named: true, kept: true });
  });
});
