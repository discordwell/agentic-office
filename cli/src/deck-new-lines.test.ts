// A line added to a slide's text, however it is typed, is a line of that text and looks like the lines beside it.
import { readFileSync, rmSync, writeFileSync } from "node:fs";
import { join } from "node:path";
import { box, type GRun, writePptx } from "@agentic-office/bench/generator/pptx";
import { DEFAULT_LIMITS, openPackage } from "@agentic-office/service/core";
import { effectiveRun, readDeck } from "@agentic-office/service/core/pml";
import { afterEach, beforeEach, describe, expect, it } from "vitest";
import { ao, edit, pieceAdded, reread, slidePath } from "./testing/deck-folder.ts";
import { partsRewritten } from "./testing/decks.ts";
import { removeCopies, written } from "./testing/files.ts";
import { savedDeck } from "./testing/foot.ts";

afterEach(removeCopies);

const THEME = {
  name: "Office",
  colors: {
    dk1: "1C1C1C",
    lt1: "FFFFFF",
    dk2: "23404A",
    lt2: "EEEEEE",
    accent1: "2B6F5E",
    accent2: "C46A1B",
    accent3: "777777",
    accent4: "5A4B8A",
    accent5: "A33B3B",
    accent6: "3B7DA3",
    hlink: "0563C1",
    folHlink: "954F72",
  },
  major: "Cambria",
  minor: "Calibri",
} as const;

describe("beside lines of a content place", () => {
  const LINES = ["Eelgrass beds mapped", "Shingle bank surveyed", "Slipway swept"];

  /** A slide whose content lists the lines, each in its run's look, with `line` added last and saved: its words as drawn. */
  async function added(looks: readonly Omit<GRun, "text">[], line: string): Promise<Record<string, unknown>> {
    const file = written(
      "Tidemill.pptx",
      writePptx({
        title: "Tidemill",
        theme: THEME,
        sectionTitleSize: 40,
        slides: [
          {
            layout: "Title and Content",
            pieces: [
              { kind: "shape", name: "Title 1", ph: { type: "title", idx: 0 }, body: { paras: [{ runs: [{ text: "Tidemill in June" }] }] } },
              {
                kind: "shape",
                name: "Content 2",
                ph: { type: "obj", idx: 1 },
                body: { paras: LINES.map((text, i) => ({ runs: [{ ...looks[i % looks.length], text }] })) },
              },
            ],
          },
        ],
        charts: [],
        media: [],
      }),
    );
    await ao("open", file);
    const path = slidePath(file, 1);
    const lines = readFileSync(path, "utf8").split("\n");
    const last = lines.findIndex((l) => l.includes("Slipway swept"));
    const next = lines.findIndex((l, i) => i > last && !l.trim().startsWith("⚑"));
    lines.splice(next, 0, `  • ${line}`);
    writeFileSync(path, lines.join("\n"));
    const save = await ao("save", file);
    expect(save.exit, save.text).toBe(0);
    const opened = openPackage(new Uint8Array(readFileSync(file)), DEFAULT_LIMITS, ["presentation"]);
    if (!opened.ok) throw new Error("the deck does not open");
    const read = readDeck(opened.doc);
    const slide = read.ok ? read.model.slides[0] : undefined;
    if (!read.ok || slide === undefined) throw new Error("the deck does not read");
    const run = effectiveRun(read.model, slide, { piece: [1] }, LINES.length, 0);
    return { pt: run.sizePt, bold: run.bold, rgb: run.color.rgb, face: run.face };
  }

  const BROWN = { size: 16, color: { rgb: "7A3B12" }, font: "Georgia" } as const;

  it("gives a new line the size, colour and typeface the lines beside it share", async () => {
    expect(await added([BROWN], "Mooring rings painted")).toEqual({ pt: 16, bold: false, rgb: "7A3B12", face: "Georgia" });
  });

  it.each([
    ["regular where it is typed with no mark", "Mooring rings painted", false],
  ])("writes a new line beside bold lines %s", async (_, line, bold) => {
    expect(await added([{ ...BROWN, bold: true }], line)).toEqual({ pt: 16, bold, rgb: "7A3B12", face: "Georgia" });
  });
});

describe("in a card", () => {
  const EMU = 914_400;

  const at = (x: number, y: number, w: number, h: number): string =>
    `<a:xfrm><a:off x="${x * EMU}" y="${y * EMU}"/><a:ext cx="${w * EMU}" cy="${h * EMU}"/></a:xfrm>`;

  const said = (words: string, look = ""): string => `<a:p><a:r><a:rPr lang="en-US"${look}/><a:t>${words}</a:t></a:r></a:p>`;

  const ref = (name: string, idx: string, colour: string): string => `<a:${name} idx="${idx}"><a:schemeClr val="${colour}"/></a:${name}>`;

  /** As another tool draws them: a card whose style alone makes its words white, and a label whose list style sets its words. */
  const CARD = `<p:sp><p:nvSpPr><p:cNvPr id="91" name="Card 1"/><p:cNvSpPr/><p:nvPr/></p:nvSpPr><p:spPr>${at(5, 2, 4, 2.5)}<a:prstGeom prst="roundRect"><a:avLst/></a:prstGeom><a:solidFill><a:srgbClr val="2E6B4F"/></a:solidFill></p:spPr><p:style>${ref("lnRef", "0", "accent1")}${ref("fillRef", "1", "accent1")}${ref("effectRef", "0", "accent1")}${ref("fontRef", "minor", "lt1")}</p:style><p:txBody><a:bodyPr wrap="square" anchor="ctr"/><a:lstStyle/>${said("Towpath", ' sz="1600"')}${said("shingle relaid by summer", ' sz="1600"')}</p:txBody></p:sp>`;

  const LABEL = `<p:sp><p:nvSpPr><p:cNvPr id="92" name="Label 1"/><p:cNvSpPr txBox="1"/><p:nvPr/></p:nvSpPr><p:spPr>${at(0.5, 3.5, 4, 1.5)}<a:prstGeom prst="rect"><a:avLst/></a:prstGeom><a:noFill/></p:spPr><p:txBody><a:bodyPr wrap="square"/><a:lstStyle><a:lvl1pPr algn="ctr"><a:defRPr sz="1100"/></a:lvl1pPr></a:lstStyle>${said("Bollards painted")}${said("in 2029")}</p:txBody></p:sp>`;

  let file = "";

  beforeEach(async () => {
    const made = written("Lock works.pptx", new Uint8Array());
    rmSync(made);
    expect((await ao("new", made)).exit).toBe(0);
    const slide = (f: string, ls: string[]): void =>
      writeFileSync(join(`${made}.ao`, "slides", f), `${['# slide · layout "Title Only"', ...ls].join("\n")}\n`);
    slide("01a.md", ["title: Lock works"]);
    // Text boxes on three slides, so that the deck has a habit for its text: 18 pt, left and dark.
    for (const n of ["1", "2", "3"]) slide(`01b${n}.md`, [`title: Reach ${n}`, `text box · x 1.00 y 2.00 w 6.00 h 1.00: dredging of reach ${n}`]);
    expect((await ao("save", made, "--close")).exit).toBe(0);
    const bytes = partsRewritten(
      new Uint8Array(readFileSync(made)),
      (d) => (d.slides[1] === undefined ? [] : [d.slides[1].part]),
      (xml) => xml.replace("</p:spTree>", `${CARD}${LABEL}</p:spTree>`),
    );
    file = written("Lock works again.pptx", bytes);
    expect((await ao("open", file)).exit).toBe(0);
  });

  /** The facts of the piece on slide 2 that `find` heads, but for how its words fit. */
  const factsOf = (find: RegExp): string =>
    (readFileSync(slidePath(file, 2), "utf8").split("\n").find((l) => find.test(l)) ?? "").replace(/ · (?:fits|needs)[^·]*/gu, "").trimEnd();

  /** The slide's file with `lines` put after the line of `words`, saved. */
  async function saved(words: string, line: string): Promise<void> {
    const path = slidePath(file, 2);
    const ls = readFileSync(path, "utf8").split("\n");
    ls.splice(ls.findIndex((l) => l.endsWith(` ${words}`)) + 1, 0, line);
    writeFileSync(path, ls.join("\n"));
    const s = await ao("save", file);
    expect(s.exit, s.text).toBe(0);
    expect(readFileSync(path, "utf8")).toContain(line.trim().replace(/^\{\w+\} /u, ""));
  }

  const CARD_LINE = / rounded rectangle · /u;

  describe("a line added to a box whose lines leave their look to the box", () => {
    it.each([
      ["a card, one level deeper", CARD_LINE, "Towpath", "    posts set at the lock"],
    ])("looks as they do: %s", async (_, find, after, line) => {
      const was = factsOf(find);
      expect(was).toMatch(/ · x /u);
      await saved(after, line);
      expect(factsOf(find)).toBe(was);
    });
  });
});

describe("one level down", () => {
  /** A new deck whose slide 2 holds three lines in its content, at `size` points where given, saved. */
  async function deck(size: number | null): Promise<string> {
    const file = written("Kite day.pptx", new Uint8Array());
    rmSync(file);
    await ao("new", file);
    const theme = readFileSync(join(`${file}.ao`, "theme.md"), "utf8");
    const layout = /^- "([^"]+)": title, content · /mu.exec(theme)?.[1] ?? "";
    const content = `content${size === null ? "" : ` · text ${size} pt`}:`;
    const lines = ["  • Bring a long tail", "  • Tie the bridle", "  • Wind the reel"];
    writeFileSync(join(`${file}.ao`, "slides/01a.md"), [`# slide · layout "${layout}"`, "title: Kite day", content, ...lines, ""].join("\n"));
    await ao("save", file);
    return file;
  }

  /** Lines written under the line of slide 2 that holds these words, or the lines under its flag, and the save's exit. */
  async function under(file: string, words: string, ...lines: string[]): Promise<number> {
    const path = slidePath(file, 2);
    const all = readFileSync(path, "utf8").split("\n");
    const at = all.findIndex((l) => l.endsWith(words)) + 1;
    all.splice(all[at]?.trim().startsWith("⚑") === true ? at + 1 : at, 0, ...lines);
    writeFileSync(path, all.join("\n"));
    return (await ao("save", file)).exit;
  }

  /** Each paragraph of slide 2's content in the saved file: its level, the size its words state, and its words. */
  function paragraphs(file: string): string[] {
    const { deck: d, xml } = savedDeck(file);
    const s = d.slides[1];
    return [...(s === undefined ? "" : xml(s.part)).matchAll(/<a:p>.*?<\/a:p>/gsu)].flatMap(([p]) => {
      const words = /<a:t>([^<]*)/u.exec(p)?.[1] ?? "";
      if (words === "" || words === "Kite day" || /^\d+$/u.test(words)) return [];
      const [level, size] = [/ lvl="(\d)"/u.exec(p)?.[1] ?? "0", /<a:rPr[^>]* sz="(\d+)"/u.exec(p)?.[1]];
      return [`${Number(level) + 1} ${size === undefined ? "its level's" : Number(size) / 100}: ${words}`];
    });
  }

  it("gives a line added one level down the size of the line it is under where that is the smaller", async () => {
    const file = await deck(16);
    expect(await under(file, "Tie the bridle", "    • With a bowline")).toBe(0);
    expect(await under(file, "Wind the reel", "  • Walk upwind", "    • Past the hedge", "      • Not over the road")).toBe(0);
    expect(paragraphs(file)).toEqual([
      "1 16: Bring a long tail",
      "1 16: Tie the bridle",
      "2 16: With a bowline",
      "1 16: Wind the reel",
      "1 16: Walk upwind",
      "2 16: Past the hedge",
      "3 16: Not over the road",
    ]);
  });
});

describe("typed at the left edge", () => {
  async function beans(): Promise<string> {
    const file = written("Trellis plan.pptx", new Uint8Array());
    rmSync(file);
    await ao("new", file);
    writeFileSync(join(`${file}.ao`, "slides/01a.md"), '# slide · layout "Title and Content"\ntitle: The beans\ncontent:\n- Sow them in May\n- Water them daily\nnotes: Bring the canes.\n');
    expect((await ao("save", file)).exit).toBe(0);
    return file;
  }

  /** What a save makes of slide 2 with `lines` typed after the line that ends so. */
  async function after(ends: string, ...lines: readonly string[]) {
    const file = await beans();
    const at = slidePath(file, 2);
    const text = readFileSync(at, "utf8");
    const next = text.split("\n").flatMap((l) => (l.endsWith(ends) ? [l, ...lines] : [l]));
    expect(next.length).toBe(text.split("\n").length + lines.length);
    writeFileSync(at, next.join("\n"));
    const out = await ao("save", file);
    const slide = await reread(file, 2);
    return { ...out, slide, words: [...slide.matchAll(/^ {2}\{\w+\} (.*)$/gmu)].map((m) => m[1]) };
  }

  const REST = ["The beans", "• Sow them in May", "• Water them daily"] as const;

  it.each([
    ["- ", ["- Tie them to the canes", "- Pick them in July"]],
  ])("%s under a placeholder's bullets is a bullet of it", async (_, lines) => {
    const { exit, text, words } = await after("Water them daily", ...lines);
    expect(exit, text).toBe(0);
    expect(words.slice(0, 5)).toEqual([...REST, "• Tie them to the canes", "• Pick them in July"]);
    expect(text).toContain("the bullets typed at the left edge under this line are read as its lines");
  });

  it("bullets and words under a new box's line are the box's", async () => {
    const { exit, text, slide } = await after("Water them daily", "text box · x 1.00 y 5.00 w 6.00 h 1.20", "Ask at the shed", "- for canes", "- for string");
    expect(exit, text).toBe(0);
    expect(text).toContain("the lines typed at the left edge under this line are read as its words");
    expect(slide).toMatch(/^\{\w+\} text box · x 1\.00 y 5\.00 [^\n]*\n {2}\{\w+\} Ask at the shed\n {2}\{\w+\} • for canes\n {2}\{\w+\} • for string$/mu);
  });

  it("a bullet under the title is no line of it, and a line that names a piece no layout has stays refused", async () => {
    const title = await after("The beans", "- A row a week");
    expect(title.exit).toBe(1);
    expect(title.words.slice(0, 3)).toEqual([...REST]);
    const named = await after("Water them daily", "sidebar: Buy string");
    expect(named.exit).toBe(1);
    expect(named.words.slice(0, 3)).toEqual([...REST]);
  });
});

describe("typed below the line's colon", () => {
  /** An opened deck of one slide: a title and one line of 24 pt accent words in a text box. */
  async function lantern(): Promise<string> {
    const file = written(
      "Tallow.pptx",
      writePptx({
        title: "Tallow",
        theme: THEME,
        sectionTitleSize: 40,
        slides: [
          {
            layout: "Title Only",
            pieces: [
              { kind: "shape", name: "Title 1", ph: { type: "title", idx: 0 }, body: { paras: [{ runs: [{ text: "Tallow stall" }] }] } },
              {
                kind: "shape",
                name: "TextBox 2",
                textBox: true,
                box: box(0.9, 2.1, 11.5, 1.2),
                body: { paras: [{ runs: [{ text: "Wicks trimmed", size: 24, color: { slot: "accent1" } }] }] },
              },
            ],
          },
        ],
        charts: [],
        media: [],
      }),
    );
    await ao("open", file);
    return file;
  }

  const NEW = "text box · x 0.90 y 4.20 w 11.50 h 1.00";

  const BELOW = "\n  Meet at the lychgate\n  Bring a jar";

  it.each([
    ["its colours", `${NEW} · text 16 pt · words A33B3B on FFFFFF:${BELOW}`, "A33B3B|accent5"],
  ])("writes a new text box whose words are below the colon after %s", async (_, lines, colour) => {
    const file = await lantern();
    pieceAdded(file, 1, lines);
    const save = await ao("save", file);
    expect(save.exit, save.text).toBe(0);
    expect(await reread(file, 1)).toMatch(
      new RegExp(
        `^\\{\\w+\\} text box · x 0\\.90 y 4\\.20 [^\\n]*text 16 pt(?: · words (?:${colour}))?\\n  \\{\\w+\\} Meet at the lychgate\\n  \\{\\w+\\} Bring a jar$`,
        "mu",
      ),
    );
  });

  it("adds a line to a box that stands whose words are put below its line's colon, and refuses nothing", async () => {
    const file = await lantern();
    edit(file, 1, /: Wicks trimmed$/u, (l) => l.replace(/ Wicks trimmed$/u, "\n  Wicks trimmed\n  Oil topped up"));
    const save = await ao("save", file);
    expect(save.exit, save.text).toBe(0);
    expect(save.text).not.toMatch(/not written/iu);
    expect(await reread(file, 1)).toMatch(/words accent1\n(?: +⚑ .*\n)* {2}\{\w+\} Wicks trimmed\n {2}\{\w+\} Oil topped up$/mu);
  });
});

describe("typed after the line's colon", () => {
  /** A new deck with one slide after its cover, of these lines, saved: slide 2. */
  async function deckOf(lines: readonly string[]): Promise<string> {
    const file = written("Kelp rafts.pptx", new Uint8Array());
    rmSync(file);
    await ao("new", file);
    writeFileSync(join(`${file}.ao`, "slides/01a.md"), `${lines.join("\n")}\n`);
    await ao("save", file);
    return file;
  }

  const slideLines = (file: string): string[] =>
    readFileSync(slidePath(file, 2), "utf8").split("\n");

  /** Slide 2's file with the line after the one `head` matches deleted, and that one changed by `to`. */
  function rewritten(file: string, head: RegExp, to: (l: string) => string): void {
    const lines = slideLines(file);
    const k = lines.findIndex((l) => head.test(l));
    writeFileSync(
      slidePath(file, 2),
      [...lines.slice(0, k), to(lines[k] ?? ""), ...lines.slice(k + 2)].join("\n"),
    );
  }

  const TITLE = /^\{[a-z0-9]+\} title · .* · fits$/u;

  describe("a title whose words a save laid out on a line under it", () => {
    it("takes words written after its line's `: ` once no line is left under it", async () => {
      const file = await deckOf(['# slide · layout "Title Only"', "title: Hulls by slipway"]);
      const laid = slideLines(file);
      rewritten(file, TITLE, (l) => `${l}: Hulls by slipway, June`);
      const saved = await ao("save", file);
      const now = slideLines(file);
      expect({
        laid: laid.some((l) => /^ {2}\{[a-z0-9]+\} Hulls by slipway$/u.test(l)),
        head: saved.text.split("\n")[0],
        refused: saved.text.includes("Not written"),
        deleted: saved.text.includes("deleted"),
        words: now.filter((l) => l.includes("Hulls by slipway, June")).length,
        empty: now.some((l) => l.includes("⚑ empty placeholder")),
      }).toEqual({
        laid: true,
        head: "Saved Kelp rafts.pptx: 1 change written.",
        refused: false,
        deleted: false,
        words: 1,
        empty: false,
      });
    });
  });
});
