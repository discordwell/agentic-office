// What a save made untrue elsewhere in the deck, a date in the notes or an agenda's line, is named until it is
// mended.
import { mkdtempSync, readFileSync, rmSync, writeFileSync } from "node:fs";
import { tmpdir } from "node:os";
import { join } from "node:path";
import { box, type GSlide, writePptx } from "@agentic-office/bench/generator/pptx";
import { afterEach, beforeEach, describe, expect, it } from "vitest";
import { runAo } from "./cli.ts";
import { bridgeDeck, reworded } from "./testing/bridge-deck.ts";
import { ao, edit } from "./testing/deck-folder.ts";
import { removeCopies, written } from "./testing/files.ts";
import { freeFile } from "./testing/like-deck.ts";
import { COLORS } from "./testing/notes-deck.ts";
import { contentOf, titleOf } from "./testing/small-deck.ts";

describe("untrue", () => {
  afterEach(removeCopies);

  const NONE = "No fault new since ao open is left in the file.";

  /** Five slides of a pottery's winter: its title and day, its agenda, a table beside its chart, a cost, what comes next. */
  async function kilns(): Promise<string> {
    const slide = (title: string, lines: readonly string[], notes?: readonly string[]): GSlide => ({
      layout: "Title and Content",
      pieces: [titleOf(title), contentOf(lines)],
      ...(notes === undefined ? {} : { notes: [...notes] }),
    });
    const fired: GSlide = {
      layout: "Title Only",
      pieces: [
        titleOf("What we fired in winter"),
        { kind: "table", name: "Table 2", box: box(0.8, 1.8, 5, 2), rows: [["Ware", "Pots"], ["Raku", "140"], ["Slipware", "96"]] },
        { kind: "chart", name: "Chart 3", box: box(6.8, 1.8, 5.5, 4), chart: 0, alt: "Pots by ware" },
      ],
    };
    const file = written(
      "Kilns.pptx",
      writePptx({
        title: "Kilns",
        theme: { name: "Office", colors: COLORS, major: "Calibri", minor: "Calibri" },
        sectionTitleSize: 40,
        slides: [
          slide("Kiln rounds, 4 March 2032", ["For all who fire here"], ["The yard opens at nine on 4 March 2032."]),
          slide("What this covers", ["What we fired in winter", "What a firing costs", "What comes next"]),
          fired,
          slide("What a firing costs", ["Wood came to $4,320 in all", "The pots are on slide 3"], ["The $4,320 is paid."]),
          slide("What comes next", ["Raku again in the autumn"]),
        ],
        charts: [{ title: "", categories: ["Raku", "Slipware"], series: [{ name: "Pots", values: [140, 96] }] }],
        media: [],
      }),
    );
    const opened = await ao("open", file);
    expect(opened.exit, opened.text).toBe(0);
    return file;
  }

  /** The save's lines after its faults' own last line, and whether it says that no fault is left. */
  async function left(file: string): Promise<string[]> {
    const { text } = await ao("save", file);
    expect(text).toContain("Saved Kilns.pptx");
    const lines = text.split("\n");
    const at = lines.findLastIndex((l) => l.startsWith("No fault new") || l.startsWith("No overflow, overlap") || l.startsWith("Faults new"));
    expect(at, text).toBeGreaterThan(0);
    return [...(lines[at] === NONE ? [NONE] : []), ...lines.slice(at + 1)];
  }

  describe("what a deck's save left untrue elsewhere", () => {
    it("is named in another slide's notes, once, and handed over before the deck closes", async () => {
      const file = await kilns();
      edit(file, 1, / title /u, (l) => l.replace("4 March", "11 March"));
      const said =
        /^"4 March 2032", changed to "11 March 2032" in slides\/01-\w+\.md line 2, still stands in slides\/01-\w+\.md line \d+ \("The yard opens at nine on 4 March 2032\."\)\. Write "11 March 2032" there, unless it means another date\.$/u;
      expect(await left(file)).toEqual([expect.stringMatching(said)]);
      edit(file, 5, /autumn/u, (l) => l.replace("autumn", "summer"));
      expect(await left(file)).toEqual([
        expect.stringMatching(/^Untrue still, as an earlier receipt says: slides\/01-\w+\.md line \d+ \("The yard opens at nine on 4 March 2032\."\)\.$/u),
      ]);
      expect((await ao("close", file)).text).toContain("4 March 2032");
    });

    it("is the chart that drew the table a save changed alone", async () => {
      const file = await kilns();
      edit(file, 3, /Raku/u, (l) => l.replace("140", "155"));
      expect(await left(file)).toEqual([
        expect.stringMatching(
          /^slides\/03-\w+\.md line \d+ \(series "Pots"\): it drew the table's figures and no longer does: Raku is 140 in the chart and 155 in slides\/03-\w+\.md line \d+\. Write the same figures in both\.$/u,
        ),
      ]);
    });

    it("is the agenda's line with a slide's old title", async () => {
      const file = await kilns();
      edit(file, 3, / title /u, (l) => l.replace("winter", "spring"));
      expect(await left(file)).toEqual([
        expect.stringMatching(/^slides\/02-\w+\.md line \d+ \("What we fired in winter"\): it was the title of slide 3, which is "What we fired in spring" now\. Write that there\.$/u),
      ]);
    });
  });

  describe("a sum a slide prints that does not work out", () => {
    const LAMP = "slides/02-zzzzzz.md";
    const wrong = /line [56] \("Step 1: 0\.8 ÷ 1,000 = 0\.008 kW"\): 0\.8 ÷ 1,000 makes 0\.0008, not 0\.008\./u;

    it("is named by the save that wrote it, then at each open, and by no save that left it as it was", async () => {
      const file = await kilns();
      writeFileSync(
        join(`${file}.ao`, LAMP),
        '# slide · layout "Title and Content"\ntitle: A lamp\ncontent:\n  • Step 1: 0.8 ÷ 1,000 = 0.008 kW\n  • Step 2: 0.5 × 10 = 5 kWh\n',
      );
      const lines = await left(file);
      expect(lines.filter((l) => l.includes(" makes "))).toEqual([expect.stringMatching(wrong)]);
      expect(lines[0]).toMatch(/Put right the one that is wrong, or, if these figures were given so, leave them and name this in your reply\.$/u);
      expect((await ao("close", file)).text).toContain("0.8 ÷ 1,000 makes 0.0008, not 0.008");
      await ao("close", file);
      const opened = await ao("open", file);
      expect(opened.text.split("\n").at(-1)).toMatch(wrong);
      edit(file, 6, /autumn/u, (l) => l.replace("autumn", "summer"));
      expect((await left(file)).filter((l) => l.includes(" makes "))).toEqual([]);
    });
  });
});

describe("parts of a report no slide holds", () => {
  let data = "";

  beforeEach(() => {
    data = mkdtempSync(join(tmpdir(), "ao-missing-points-"));
  });

  afterEach(() => {
    rmSync(data, { recursive: true, force: true });
    removeCopies();
  });

  const ao = (...args: string[]): Promise<{ exit: number; text: string }> =>
    runAo(args, { PATH: "", CLAUDE_CODE_SESSION_ID: "missing-points", AO_DATA: data });

  const PARTS: Readonly<Record<string, string>> = {
    Members: "The choir had 48 singers in spring and has 63 now, most of them new altos who came after the open rehearsal in the library.",
    "The organ": "Two pedals stick and the bellows leak. The builder asks 5,200 euros and can start after the harvest service at the earliest.",
    "The tour": "Nineteen singers want to go to Lisbon over the long weekend in June. A bus and three nights come to 340 euros a head.",
    Money: "We hold 7,900 euros and spend 610 a month on the hall. The fee has stood at 15 euros a month since the hall was painted.",
    "Methods of counting": "Every rehearsal a list went round and each singer signed it; the lists of the summer were lost and are guessed from photographs.",
  };

  /** The report, saved and open, as the session's first file. */
  async function report(): Promise<string> {
    const file = freeFile("Choir report.docx");
    await ao("new", file);
    const body = join(`${file}.ao`, "body.md");
    const said = Object.entries(PARTS).flatMap(([head, text]) => [`# ${head}`, "", text, ""]);
    writeFileSync(body, `${readFileSync(body, "utf8").trimEnd()}\n\n${said.join("\n")}`);
    const saved = await ao("save", file);
    expect(saved, saved.text).toMatchObject({ exit: 0 });
    return file;
  }

  const slide = (title: string, points: readonly string[], notes = ""): string =>
    ['# slide · layout "Title and Content"', `title: ${title}`, "content:", ...points.map((p) => `  • ${p}`), ...(notes === "" ? [] : [`notes: ${notes}`]), ""].join("\n");

  const SINGERS = slide("We are more than ever", ["63 singers, 48 in spring", "Most are new altos"]);

  const ORGAN = slide("The organ needs its builder", ["Two pedals stick", "The repair costs 5,200 euros"]);

  const MONEY = slide("We can pay for it", ["7,900 euros in hand", "The hall takes 610 a month"]);

  const REST = slide("What we decide tonight", ["Whether the builder comes", "Who asks him"]);

  /** A new deck of these slides, saved; then what its first close hands over and its second. */
  async function closes(slides: readonly string[]): Promise<readonly [string[], number]> {
    const file = freeFile("Choir.pptx");
    await ao("new", file);
    slides.forEach((s, i) => writeFileSync(join(`${file}.ao`, "slides", `0${i + 2}.md`), s));
    const saved = await ao("save", file);
    expect(saved, saved.text).toMatchObject({ exit: 0 });
    const first = (await ao("close", file)).text.split("\n").filter((l) => l.startsWith("- Choir report"));
    return [first, (await ao("close", file)).exit];
  }

  it("names the part no slide and no note stands for, once, and closes the second time", async () => {
    await report();
    expect(await closes([SINGERS, ORGAN, MONEY, REST])).toEqual([
      ['- Choir report.docx, "The tour": no slide and no note says anything of this part of it. Give it its place, on a slide or in the notes, or leave it out on purpose.'],
      0,
    ]);
  });

  it("says nothing of a part one line of the notes speaks of", async () => {
    await report();
    const [said] = await closes([SINGERS, ORGAN, MONEY, slide("What we decide tonight", ["Whether the builder comes"], "Nineteen want to go to Lisbon in June; ask who drives.")]);
    expect(said).toEqual([]);
  });

  it("says nothing of a deck the session was given and brought up to date", async () => {
    await report();
    const file = written("Bridge.pptx", bridgeDeck());
    await ao("open", file);
    reworded(file, { "The north pier has sunk by 35 mm": "63 singers crossed it, 48 in spring", "Lay a new deck for £62,000": "5,200 euros for the organ and 610 a month" });
    await ao("save", file);
    expect((await ao("close", file)).text).not.toContain("Choir report");
  });
});
