// A slide's title is its title placeholder's words: a loose box can take that place, and words taken out leave it
// empty, not lost.
import { readFileSync, rmSync, writeFileSync } from "node:fs";
import { join } from "node:path";
import { writePptx } from "@agentic-office/bench/generator/pptx";
import { DEFAULT_LIMITS, openPackage, partXml } from "@agentic-office/service/core";
import type { PartName } from "@agentic-office/types";
import { afterEach, describe, expect, it } from "vitest";
import { ao, edit, slidePath } from "./testing/deck-folder.ts";
import { partsRewritten } from "./testing/decks.ts";
import { removeCopies, written } from "./testing/files.ts";
import { deckPart } from "./testing/small-deck.ts";

afterEach(removeCopies);

describe("a loose text box", () => {
  const WORDS = "Where the ferry money goes";

  const BOX = /^\{[a-z0-9]+\} text box · /u;

  const PLACE = /^\{[a-z0-9]+\} title · (x [\d.]+ y [\d.]+ w [\d.]+ h [\d.]+)/mu;

  /** A slide's title placeholder as another tool writes a title by hand: a bold 40 pt Georgia text box. */
  const looseBox = (xml: string): string =>
    xml.replace(/<p:sp>(?:(?!<\/p:sp>)[\s\S])*?type="title"[\s\S]*?<\/p:sp>/u, () =>
      [
        '<p:sp><p:nvSpPr><p:cNvPr id="40" name="TextBox 39"/><p:cNvSpPr txBox="1"/><p:nvPr/></p:nvSpPr>',
        '<p:spPr><a:xfrm><a:off x="548640" y="274320"/><a:ext cx="7315200" cy="914400"/></a:xfrm>',
        '<a:prstGeom prst="rect"><a:avLst/></a:prstGeom><a:noFill/></p:spPr>',
        '<p:txBody><a:bodyPr wrap="square" rtlCol="0"/><a:lstStyle/><a:p><a:r>',
        `<a:rPr lang="en-GB" sz="4000" b="1"><a:latin typeface="Georgia"/></a:rPr><a:t>${WORDS}</a:t>`,
        "</a:r></a:p></p:txBody></p:sp>",
      ].join(""),
    );

  /** A new deck whose second slide is `slide`, saved. */
  async function deckWith(name: string, slide: string): Promise<string> {
    const file = written(name, new Uint8Array());
    rmSync(file);
    await ao("new", file);
    writeFileSync(join(`${file}.ao`, "slides/01a.md"), slide);
    if ((await ao("save", file)).exit !== 0) throw new Error("the slide was not added");
    return file;
  }

  /** A new deck whose second slide has its title in a loose text box; and its layout's title place. */
  async function looseDeck(name: string): Promise<{ file: string; place: string }> {
    const made = await deckWith(
      `${name} made.pptx`,
      `# slide · layout "Title and Content"\ntitle: ${WORDS}\ncontent:\n  • Fares\n  • Fuel\n`,
    );
    const place = PLACE.exec(readFileSync(slidePath(made, 2), "utf8"))?.[1] ?? "";
    const bytes = partsRewritten(
      new Uint8Array(readFileSync(made)),
      (d) => [d.slides[1]?.part].filter((x) => x !== undefined),
      looseBox,
    );
    const file = written(`${name}.pptx`, bytes);
    if ((await ao("open", file)).exit !== 0) throw new Error("the deck does not open");
    return { file, place };
  }

  /** Slide n's XML in the saved deck. */
  function slideXml(file: string, n: number): string {
    const opened = openPackage(new Uint8Array(readFileSync(file)), DEFAULT_LIMITS, ["presentation"]);
    if (!opened.ok) throw new Error("the deck does not open");
    const read = partXml(opened.doc, `/ppt/slides/slide${n}.xml`);
    return read?.ok === true ? read.xml.text : "";
  }

  /** The slide's title shape, and whether it carries a box, a size, a face or bold of its own. */
  function titleShape(xml: string) {
    const sp =
      /<p:sp>(?:(?!<\/p:sp>)[\s\S])*?<p:ph type="title"\/>[\s\S]*?<\/p:sp>/u.exec(xml)?.[0] ?? "";
    return {
      found: sp !== "",
      words: sp.includes(`<a:t>${WORDS}</a:t>`),
      own: /<a:xfrm|\ssz="|\sb="1"|Georgia|<a:prstGeom/u.test(sp),
      box: xml.includes('txBox="1"'),
    };
  }

  describe("a slide whose title is a loose text box", () => {
    it("takes its layout's title when the box line's word becomes title", async () => {
      const { file, place } = await looseDeck("Ferry");
      edit(file, 2, BOX, (l) => l.replace(" text box · ", " title · "));
      const saved = await ao("save", file);
      const lines = readFileSync(slidePath(file, 2), "utf8");
      const again = await ao("save", file);
      expect({
        exit: saved.exit,
        said: /text box → title: .* is now the layout's title/u.test(saved.text),
        read: PLACE.exec(lines)?.[1],
        boxLine: BOX.test(lines.split("\n")[1] ?? ""),
        listed: readFileSync(join(`${file}.ao`, "deck.md"), "utf8").includes(`· ${WORDS}`),
        shape: titleShape(slideXml(file, 2)),
        again: /^Nothing to save/u.test(again.text),
      }).toEqual({
        exit: 0,
        said: true,
        read: place,
        boxLine: false,
        listed: true,
        shape: { found: true, words: true, own: false, box: false },
        again: true,
      });
    });

    it("is named with why where its layout has no title, and where the slide holds one", async () => {
      const file = await deckWith(
        "Blank.pptx",
        `# slide · layout "Blank"\ntext box · x 0.60 y 0.30 w 8.00 h 1.00: **${WORDS}**\n`,
      );
      edit(file, 2, BOX, (l) => l.replace(" text box · ", " title · "));
      const blank = await ao("save", file);
      const held = await looseDeck("Held");
      edit(held.file, 2, BOX, (l) => l.replace(" text box · ", " content · "));
      const twice = await ao("save", held.file);
      expect({
        blank: /layout "Blank" has no title placeholder; .*"Title and Content".* have one/u.test(
          blank.text,
        ),
        twice: /holds its content already, \{[a-z0-9]+\}/u.test(twice.text),
        nothing: /Nothing to write/u.test(blank.text + twice.text),
        exits: [blank.exit, twice.exit],
      }).toEqual({ blank: true, twice: true, nothing: false, exits: [1, 1] });
    });
  });
});

describe("a slide without one", () => {
  const FLAG = /^ {2}⚑ this slide has no title, .*write `title: words`$/u;

  const SLIDES: Readonly<Record<string, string>> = {
    "01a.md": '# slide · layout "Title and Content"\ntitle: Ferry fares\ncontent:\n  • Adults\n',
    "01b.md": '# slide · layout "Title and Content"\ntitle: Fuel costs\ncontent:\n  • Diesel\n',
    "01c.md": '# slide · layout "Blank"\ntext box · x 1.00 y 1.00 w 6.00 h 1.00: Quay map\n',
  };

  /** Each slide's ⚑ no-title lines, and the line after its head. */
  function flagsOf(file: string, count: number): { flags: number; second: boolean }[] {
    return Array.from({ length: count }, (_, i) => {
      const lines = readFileSync(slidePath(file, i + 1), "utf8").split("\n");
      return { flags: lines.filter((l) => FLAG.test(l)).length, second: FLAG.test(lines[1] ?? "") };
    });
  }

  describe("a slide with no title", () => {
    it("is named under its head line only where its layout has a title that the slide does not hold", async () => {
      const file = written("Quay.pptx", new Uint8Array());
      rmSync(file);
      await ao("new", file);
      for (const [name, text] of Object.entries(SLIDES))
        writeFileSync(join(`${file}.ao`, "slides", name), text);
      if ((await ao("save", file)).exit !== 0) throw new Error("the slides were not added");
      const before = flagsOf(file, 4);
      // The third slide's title deleted, its line and its words under it: the slide no longer holds its layout's title.
      const path = slidePath(file, 3);
      const lines = readFileSync(path, "utf8").split("\n");
      const at = lines.findIndex((l) => /^\{[a-z0-9]+\} title · /u.test(l));
      const end = lines.findIndex((l, i) => i > at && !l.startsWith(" "));
      writeFileSync(path, [...lines.slice(0, at), ...lines.slice(end)].join("\n"));
      const cut = await ao("save", file);
      const after = flagsOf(file, 4);
      const listed = readFileSync(join(`${file}.ao`, "deck.md"), "utf8");
      edit(file, 3, /^ {2}\{[a-z0-9]+\} • Diesel$/u, (l) => l.replace("Diesel", "Diesel and oil"));
      const edited = await ao("save", file);
      const again = await ao("save", file);
      expect({
        before,
        cut: cut.exit,
        said: /line 2: ⚑ this slide has no title, /u.test(cut.text),
        after,
        counted: /^slides\/03-[a-z0-9]+\.md · Title and Content · \(no title\) · \d+ ⚑$/mu.test(listed),
        edited: [edited.exit, /1 change written/u.test(edited.text)],
        again: /^Nothing to save/u.test(again.text),
      }).toEqual({
        before: [0, 0, 0, 0].map(() => ({ flags: 0, second: false })),
        cut: 0,
        said: true,
        after: [
          { flags: 0, second: false },
          { flags: 0, second: false },
          { flags: 1, second: true },
          { flags: 0, second: false },
        ],
        counted: true,
        edited: [0, true],
        again: true,
      });
    });
  });
});

describe("a new title line", () => {
  it("names a new title line on a slide whose title stays in the folder's words, and the advice followed saves", async () => {
    const file = written("Ledgers.pptx", new Uint8Array());
    rmSync(file);
    await ao("new", file);
    const theme = readFileSync(join(`${file}.ao`, "theme.md"), "utf8");
    const content = /^- "([^"]+)": title, content · [^·]* · one idea/mu.exec(theme)?.[1] ?? "";
    writeFileSync(
      join(`${file}.ao`, "slides/01a.md"),
      [`# slide · layout "${content}"`, "title: ledger pages", "content:", "  folio one", ""].join("\n"),
    );
    expect((await ao("save", file)).exit).toBe(0);
    const path = slidePath(file, 2);
    const before = readFileSync(path, "utf8");
    const title = /^\{([a-z0-9]+)\} title · /mu.exec(before)?.[1] ?? "";
    writeFileSync(path, before.replace(/^\{[a-z0-9]+\} title · .*$/mu, "title: ledger leaves"));
    const saved = await ao("save", file);
    expect({
      exit: saved.exit,
      said: saved.text.split("\n").filter((l) => /^- slides\/02-[a-z0-9]+\.md line 2: not written: /u.test(l)),
      engine: /fill:|expected its words/u.test(saved.text),
    }).toEqual({
      exit: 1,
      said: [
        expect.stringMatching(
          new RegExp(`: not written: this slide holds its title already, \\{${title}\\}: write the words on that line, and delete this one$`, "u"),
        ),
      ],
      engine: false,
    });
    // Followed: the title's paragraph line under the title's line with the new words, the new line deleted.
    const lines = readFileSync(path, "utf8").split("\n");
    const para = lines.find((l) => l.endsWith(" ledger pages")) ?? "";
    const kept = lines.filter((l) => l !== "title: ledger leaves" && l !== para);
    const at = kept.findIndex((l) => l.startsWith(`{${title}} title · `));
    writeFileSync(
      path,
      [...kept.slice(0, at + 1), para.replace("ledger pages", "ledger leaves"), ...kept.slice(at + 1)].join("\n"),
    );
    const again = await ao("save", file);
    const after = readFileSync(path, "utf8");
    expect({
      exit: again.exit,
      title: new RegExp(`^\\{${title}\\} title · .*\\n  \\{[a-z0-9]+\\} ledger leaves$`, "mu").test(after),
      pages: after.includes("ledger pages"),
    }).toEqual({ exit: 0, title: true, pages: false });
  });
});

describe("words taken out", () => {
  it.each([
    ["", "with nothing after the anchor"],
    [" ", "with a space after the anchor"],
  ])("empties a title and a note whose words are taken out of their line%s", async (left, _) => {
    const file = written("Hedges.pptx", new Uint8Array());
    rmSync(file);
    await ao("new", file);
    writeFileSync(join(`${file}.ao`, "slides", "01a.md"), '# slide · layout "Title Only"\ntitle: Hedges\ntext box · x 1.00 y 2.00 w 5.00 h 1.00: Cut in March\nnotes: Bring the shears.\n');
    expect((await ao("save", file)).exit).toBe(0);
    edit(file, 2, /\} Hedges$/u, (l) => l.replace(/ Hedges$/u, left));
    edit(file, 2, /\} Bring the shears\.$/u, (l) => l.replace(/ Bring the shears\.$/u, left));
    const s = await ao("save", file);
    expect(s.exit, s.text).toBe(0);
    expect(deckPart(file, "/ppt/slides/slide2.xml")).toContain("Cut in March");
    expect(deckPart(file, "/ppt/slides/slide2.xml")).not.toContain("Hedges");
    expect(readFileSync(slidePath(file, 2), "utf8")).not.toMatch(/Hedges|shears/u);
    expect((await ao("save", file)).text).toMatch(/^Nothing to save/u);
  });
});

describe("a title of two lines in the file's list", () => {
  const surgery = (): Uint8Array =>
    writePptx({
      title: "Surgery",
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
          pieces: [
            {
              kind: "shape",
              name: "Title 1",
              ph: { type: "title", idx: 0 },
              body: { paras: [{ runs: [{ text: "Heron Lane surgery: spring review" }] }] },
            },
          ],
        },
      ],
      charts: [],
      media: [],
    });

  function part(file: string, name: string): string {
    const o = openPackage(new Uint8Array(readFileSync(file)), DEFAULT_LIMITS, ["presentation"]);
    const x = o.ok ? partXml(o.doc, name as PartName) : null;
    if (x?.ok !== true) throw new Error(`${name} does not read`);
    return x.xml.text;
  }

  it("lists a title broken over two lines with a space at the break", async () => {
    const file = written("Surgery.pptx", surgery());
    await ao("open", file);
    edit(file, 1, /Heron Lane/u, (l) => l.replace("surgery: spring", "surgery:↵spring"));
    const save = await ao("save", file);
    const titles = [...part(file, "/docProps/app.xml").matchAll(/<vt:lpstr>([^<]*)<\/vt:lpstr>/gu)];
    expect({
      exit: save.exit,
      listed: titles.at(-1)?.[1],
      broken: /surgery:<\/a:t><\/a:r><a:br\b/u.test(part(file, "/ppt/slides/slide1.xml")),
    }).toEqual({ exit: 0, listed: "Heron Lane surgery: spring review", broken: true });
  });
});
