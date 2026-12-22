// Words that run past their box where a viewer would see it have a ⚑ with a size or a height that holds them, and
// none where nothing shows.
import { readFileSync, rmSync, writeFileSync } from "node:fs";
import { join } from "node:path";
import { box, type GPiece, writePptx } from "@agentic-office/bench/generator/pptx";
import { afterEach, describe, expect, it } from "vitest";
import { ao, edit, slidePath } from "./testing/deck-folder.ts";
import { copied, removeCopies, written } from "./testing/files.ts";
import { boxOf, smallDeck, titleOf } from "./testing/small-deck.ts";

afterEach(removeCopies);

const ITEMS = [
  "Tea at the door",
  "Knots for the lines",
  "Patching torn sails",
  "Spool sizes",
  "Tails and their weight",
  "Flying in a light wind",
  "Soup in the shed",
  "Kites with two lines",
  "Lamps for flying late",
  "Packing the kites away",
];

describe("farther than when the deck was opened", () => {
  /** A new deck whose slide 2 lists the day's ten items, more than its body holds; the deck's path. */
  async function agenda(): Promise<string> {
    const file = written("Kite day.pptx", new Uint8Array());
    rmSync(file);
    expect((await ao("new", file)).exit).toBe(0);
    const theme = readFileSync(join(`${file}.ao`, "theme.md"), "utf8");
    const layout = /^- "([^"]+)": title, content · /mu.exec(theme)?.[1] ?? "";
    writeFileSync(
      join(`${file}.ao`, "slides/02.md"),
      [`# slide · layout "${layout}"`, "title: The day", "content:", ...ITEMS.map((x) => `  • ${x}`), ""].join("\n"),
    );
    expect((await ao("save", file)).exit).toBe(0);
    return file;
  }

  /** The ⚑ overflow line under the piece whose line starts with `label`, in slide n's file. */
  function overflowOf(file: string, n: number, label: string): string | null {
    const lines = readFileSync(slidePath(file, n), "utf8").split("\n");
    const k = lines.findIndex((l) => new RegExp(`^\\{[a-z0-9]+\\} ${label} · `, "u").test(l));
    const under = lines.slice(k + 1).filter((l, i, all) => all.slice(0, i + 1).every((x) => x.startsWith("  ")));
    return under.find((l) => l.trim().startsWith("⚑ overflows by")) ?? null;
  }

  it("names a body's overflow at a save that makes its words run farther than at ao open", async () => {
    const copy = copied(await agenda(), "Opened.pptx");
    expect((await ao("open", copy)).exit).toBe(0);
    const path = slidePath(copy, 2);
    writeFileSync(
      path,
      readFileSync(path, "utf8").replace(/^( *)(\{[a-z0-9]+\} • Spool sizes)$/mu, "$1$2\n$1• Mittens for cold hands"),
    );
    const s = await ao("save", copy);
    expect(s.text).toMatch(/⚑ overflows by/u);
    expect(overflowOf(copy, 2, "content")).not.toBeNull();
  });
});

describe("onto an empty part of the slide", () => {
  const LINES = ["Stage three of the eastern locks", "Read by the towpath board", "Second reading"];

  const words = (name: string, y: number, paras: readonly string[]): GPiece => ({
    kind: "shape",
    name,
    textBox: true,
    box: box(0.9, y, 6, 0.5),
    body: { paras: paras.map((text) => ({ runs: [{ text, size: 18 }] })), autofit: "none" },
  });

  /** One slide: three lines in a box one line tall, over empty slide, and the same over a caption below it. */
  const towpath = (): Uint8Array =>
    writePptx({
      title: "Towpath",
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
              body: { paras: [{ runs: [{ text: "Lockside reading" }] }] },
            },
            words("Open 2", 2.0, LINES),
            words("Crowded 3", 4.2, LINES.map((l) => `${l}, again`)),
            words("Caption 4", 4.8, ["Sluicegate figures follow"]),
          ],
        },
      ],
      charts: [],
      media: [],
    });

  /** The ⚑ overflow lines of the piece whose first paragraph is `first`. */
  const overflowsUnder = (text: string, first: string): string[] => {
    const blocks = text.split(/\n(?=\{)/u);
    const block = blocks.find((b) => b.split("\n").some((l) => l.endsWith(`} ${first}`))) ?? "";
    return block.split("\n").filter((l) => l.includes("⚑ overflows") || l.includes("⚑ may overflow"));
  };

  it("names the overflow a save made longer, onto nothing too", async () => {
    const file = written("Towpath.pptx", towpath());
    await ao("open", file);
    const path = slidePath(file, 1);
    const text = readFileSync(path, "utf8");
    expect(text).toContain("} Second reading\n");
    const longer = "Second reading, with the harbour figures and the count of barges through each of the gates";
    writeFileSync(path, text.replace("} Second reading\n", `} ${longer}\n`));
    await ao("save", file);
    expect(overflowsUnder(readFileSync(path, "utf8"), LINES[0] ?? "").length).toBe(1);
  });
});

describe("the size the ⚑ gives", () => {
  /** A new deck whose slide 2 holds `content`, saved; the deck's path and the save's text. */
  async function slideOf(name: string, content: readonly string[]): Promise<{ file: string; text: string }> {
    const file = written(name, new Uint8Array());
    rmSync(file);
    expect((await ao("new", file)).exit).toBe(0);
    const theme = readFileSync(join(`${file}.ao`, "theme.md"), "utf8");
    const layout = /^- "([^"]+)": title, content · /mu.exec(theme)?.[1] ?? "";
    writeFileSync(
      join(`${file}.ao`, "slides/02.md"),
      [`# slide · layout "${layout}"`, "title: The day", "content:", ...content, ""].join("\n"),
    );
    const s = await ao("save", file);
    expect(s.exit).toBe(0);
    return { file, text: s.text };
  }

  const flagsOf = (file: string, n: number): string[] =>
    readFileSync(slidePath(file, n), "utf8")
      .split("\n")
      .filter((l) => /^ {2}⚑ (?:overflows|the table's foot runs)/u.test(l));

  /** The ⚑'s size added where it says, to the end of the line it names, and saved; the slide's ⚑ lines after. */
  async function followed(file: string, flag: string): Promise<string[]> {
    const m = /add `· (text \d+ pt)` to the end of the `(\{[a-z0-9]+\})[^`]*` line/u.exec(flag);
    expect(m).not.toBeNull();
    const path = slidePath(file, 2);
    const lines = readFileSync(path, "utf8").split("\n");
    writeFileSync(path, lines.map((l) => (l.startsWith(`${m?.[2]} `) ? `${l} · ${m?.[1]}` : l)).join("\n"));
    expect((await ao("save", file)).exit).toBe(0);
    return flagsOf(file, 2);
  }

  it("says a body's size goes at the end of its line, and so written, its words fit", async () => {
    const { file } = await slideOf("Kite day.pptx", ITEMS.map((x) => `  • ${x}`));
    const [flag] = flagsOf(file, 2);
    expect(flag).toMatch(
      /^ {2}⚑ overflows by [\d.]+ in \(needs [\d.]+ in\): add `· text \d+ pt` to the end of the `\{[a-z0-9]+\} content ·` line, or move its last \d+ paragraphs to another slide, to keep its words inside$/u,
    );
    expect(await followed(file, flag ?? "")).toEqual([]);
  });
});

describe("by a hair", () => {
  const BULLETS = [
    "  • Gantry refit starts in May 2031, led by Brenna Valk",
    "  • From 1 March 2031, Netting and Rigging become one crew, Rope Works, under Corvin Ashdale",
    "  • From 1 March 2031, Hoists move from Yard Supply to Gantry Works",
    "  • Tobiah Grieve leaves on 30 June 2031; from July, Wrenna Isby covers Yard Supply while we recruit",
    "    • Wrenna Isby keeps the shift rota and the hoist keys until a new head of Yard Supply starts in the autumn",
    "  • New review board for gantry schemes from March, chaired by Tobiah Grieve until 30 June; chair after that to be named",
  ];

  /** A new deck given a Title and Content slide 2 of `bullets`, saved: its content line, the ⚑ under it, the receipt. */
  async function saved(bullets: readonly string[]) {
    const file = written("Gantry moves.pptx", new Uint8Array());
    rmSync(file);
    await ao("new", file);
    const slide = ['# slide · layout "Title and Content"', "title: What moves in 2031", "content:"];
    writeFileSync(join(`${file}.ao`, "slides", "02.md"), [...slide, ...bullets, ""].join("\n"));
    const receipt = (await ao("save", file)).text;
    const lines = readFileSync(slidePath(file, 2), "utf8").split("\n");
    const at = lines.findIndex((l) => /^\{\w+\} content · /u.test(l));
    const under = lines.slice(at + 1);
    const end = under.findIndex((l) => !l.startsWith("  ⚑"));
    return { line: lines[at] ?? "", flags: under.slice(0, end), receipt };
  }

  it("puts no overflow ⚑ on bullets a hair past their box's text area, over clear slide", async () => {
    const { line, flags, receipt } = await saved(BULLETS);
    expect(line).not.toContain("fits");
    expect(flags.filter((f) => f.includes("overflow"))).toEqual([]);
    expect(receipt).toContain("No fault new since ao open is left in the file.");
  });
});

describe("a taller box or row", () => {
  const NOTE =
    "The first ferry leaves at 05:40 from Monday until Friday. The crew meet the bosun at the foot of the ramp half an hour before, in winter gear, with a charged radio, and count the lorries aloud as they come on board.";

  /** A box of `words` in a row at `y`, 0.80 in high, at `x`. */
  const card = (name: string, x: number, y: number, words: string): GPiece => ({ ...boxOf(name, y, words), box: box(x, y, 2.6, 0.8) });

  /** Two cards at `y` and a line of text under them. */
  const deck = (y: number): string =>
    written(
      "Ramp.pptx",
      smallDeck("Ramp", [
        { layout: "Title Only", pieces: [titleOf("At the ramp")] },
        {
          layout: "Title Only",
          pieces: [titleOf("Two changes"), card("Start", 1, y, "Start early"), card("Rest", 4, y, "Rest longer"), boxOf("Desk", y + 1.2, "Ask the duty desk")],
        },
      ]),
    );

  /** The save's last line on the overflow once the first card holds the note. */
  async function told(y: number): Promise<string> {
    const file = deck(y);
    await ao("open", file);
    edit(file, 2, /Start early$/u, (l) => l.replace("Start early", NOTE));
    const lines = (await ao("save", file)).text.split("\n");
    return lines.findLast((l) => l.includes("overflows by")) ?? "";
  }

  describe("words that no text size fits into their box", () => {
    it("are told the height of the row that holds them, and where what is under it goes", async () => {
      expect(await told(2)).toMatch(
        /\(needs (\d\.\d\d) in\): write `h \d\.\d[05]` for `h 0\.80` on lines \d+ and \d+, and `y \d\.\d\d` for `y 3\.20` on line \d+, which keeps its words and their size; else, as no text size down to \d+ pt fits, give it a larger box, or move part of its words to another slide/u,
      );
    });

    it("are told a larger box or another slide where the slide has no room under the row", async () => {
      expect(await told(4)).toMatch(/\(needs \d\.\d\d in\): no text size down to \d+ pt fits; give it a larger box, or move part of its words to another slide/u);
    });
  });
});

describe("empty lines after the last words", () => {
  const WORDS = ["Lane hours held", "Two new coaches"];

  type At = { readonly x: number; readonly y: number; readonly w: number; readonly h: number };

  type Body = Extract<GPiece, { kind: "shape" }>["body"];

  /**
   * A text box 2 in high, 3 in down, of two lines of 20 pt, 0.7 in together, and `blank` empty ones after them; a caption
   * where the lines that run out of the box are: under it, or above it where its text is held at its middle.
   */
  const deck = (blank: number, anchor: "t" | "ctr", words: readonly string[]): Uint8Array => {
    const textBox = (name: string, at: At, body: Body): GPiece => ({
      kind: "shape",
      name,
      textBox: true,
      box: box(at.x, at.y, at.w, at.h),
      ...(body === undefined ? {} : { body }),
    });
    return writePptx({
      title: "Season report",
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
        major: "Calibri",
        minor: "Calibri",
      },
      sectionTitleSize: 40,
      slides: [
        {
          layout: "Blank",
          pieces: [
            textBox("Notes", { x: 0.9, y: 3, w: 6, h: 2 }, {
              anchor,
              paras: [
                ...words.map((text) => ({ runs: [{ text, size: 20 }] })),
                ...Array.from({ length: blank }, () => ({ runs: [] })),
              ],
            }),
            textBox("Caption", { x: 0.9, y: anchor === "t" ? 5.2 : 2.3, w: 6, h: 0.6 }, {
              paras: [{ runs: [{ text: "Counted in spring", size: 20 }] }],
            }),
          ],
        },
      ],
      charts: [],
      media: [],
    });
  };

  /** The box's line and the ⚑ lines of its overflow and of what is drawn over what, as ao open lays the slide out. */
  async function opened(bytes: Uint8Array): Promise<{ file: string; line: string; flags: string[] }> {
    const file = written("Season report.pptx", bytes);
    const open = await ao("open", file);
    expect(open.exit, open.text).toBe(0);
    return { file, ...shown(file) };
  }

  function shown(file: string): { line: string; flags: string[] } {
    const lines = readFileSync(slidePath(file, 1), "utf8").split("\n");
    return {
      line: lines.find((l) => /^\{[a-z0-9]+\} .* y 3\.00 /u.test(l)) ?? "",
      flags: lines.filter((l) => /⚑ (?:overflows|may overflow|in front of|behind)/u.test(l)),
    };
  }

  describe("empty lines after the last words of a box that holds its text at its middle", () => {
    it("push the words out: the ⚑ says to delete them, and with them deleted it is gone", async () => {
      const { file, flags } = await opened(deck(9, "ctr", WORDS));
      expect(flags.join("\n")).toMatch(
        /⚑ overflows by .*: delete its 9 empty last lines to keep its words inside$/mu,
      );
      const path = slidePath(file, 1);
      const text = readFileSync(path, "utf8");
      writeFileSync(path, text.replace(/^ {2}\{[a-z0-9]+\} *\n/gmu, ""));
      const saved = await ao("save", file);
      expect(saved.exit, saved.text).toBe(0);
      expect(shown(file).flags).toEqual([]);
    });
  });
});
