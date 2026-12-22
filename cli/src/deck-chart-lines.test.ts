// A chart's lines that a save does not write stay as they were typed, and what they name is not lost.
import { readdirSync, readFileSync, rmSync, writeFileSync } from "node:fs";
import { join } from "node:path";
import { afterEach, describe, expect, it } from "vitest";
import { ao, edit, reread, slidePath } from "./testing/deck-folder.ts";
import { removeCopies, written } from "./testing/files.ts";
import { newDeck, partOf } from "./testing/new-deck.ts";

afterEach(removeCopies);

describe("lines a save does not write", () => {
  /** A deck whose slide 2 holds a column chart with these lists. */
  async function oars(...lists: readonly string[]): Promise<string> {
    const file = written("Oars.pptx", new Uint8Array());
    rmSync(file);
    await ao("new", file);
    const lines = ['# slide · layout "Title and Content"', "title: Oars by month", "content: chart column", ...lists];
    writeFileSync(join(`${file}.ao`, "slides", "01a.md"), `${lines.join("\n")}\n`);
    const s = await ao("save", file);
    expect(s.exit, s.text).toBe(0);
    return file;
  }

  const POINTS = /^ {2}(?:categories|series "[^"]*"): .*$/gmu;

  const pointsIn = (file: string): string[] => (readFileSync(slidePath(file, 2), "utf8").match(POINTS) ?? []).map((l) => l.replace(/ · colour .*/u, ""));

  /** The chart's lists typed anew, whole; then a save. */
  async function typed(file: string, lists: readonly string[]) {
    let k = 0;
    const text = readFileSync(slidePath(file, 2), "utf8").replace(POINTS, () => (k++ === 0 ? lists.join("\n") : "\u0000"));
    writeFileSync(slidePath(file, 2), text.replaceAll("\u0000\n", ""));
    return ao("save", file);
  }

  describe("a chart's lines not written", () => {
    const OARS = ["  categories: May · June", '  series "Oars": 12 · 14', '  series "Rowlocks": 3 · 5'];
    it.each([
      [
        "a category with a value in one series alone",
        ["  categories: May · June · July", '  series "Oars": 12 · 14 · 17', '  series "Rowlocks": 3 · 5'],
        ["  categories: May · June · July", '  series "Oars": 12 · 14 · 17', '  series "Rowlocks": 3 · 5 · 6'],
      ],
      [
        "a series under another name with a value too many",
        ["  categories: May · June", '  series "Oars": 12 · 14', '  series "Thole pins": 3 · 5 · 6'],
        ["  categories: May · June", '  series "Oars": 12 · 14', '  series "Thole pins": 3 · 6'],
      ],
      [
        "a series more with a value too few",
        ["  categories: May · June", '  series "Oars": 12 · 14', '  series "Rowlocks": 4 · 5', '  series "Thole pins": 3'],
        ["  categories: May · June", '  series "Oars": 12 · 14', '  series "Rowlocks": 4 · 5', '  series "Thole pins": 3 · 1'],
      ],
    ])("stay as typed, %s, and are written once mended", async (_, wrong, right) => {
      const file = await oars(...OARS);
      const s = await typed(file, wrong);
      expect(s.exit, s.text).toBe(1);
      expect(s.text).toMatch(/expected one value per category/u);
      expect(pointsIn(file)).toEqual(wrong);
      const mended = await typed(file, right);
      expect(mended.exit, mended.text).toBe(0);
      expect(pointsIn(file)).toEqual(right);
      expect((await ao("save", file)).text).toMatch(/^Nothing to save/u);
    });

    it("stay as typed beside a series deleted with them, whose line is back", async () => {
      const file = await oars(...OARS);
      const s = await typed(file, ["  categories: May · June · July", '  series "Oars": 12 · 14']);
      expect(s.exit, s.text).toBe(1);
      expect(pointsIn(file)).toEqual(["  categories: May · June · July", '  series "Oars": 12 · 14', '  series "Rowlocks": 3 · 5']);
    });

    it("stay as typed in the file of a long chart's points", async () => {
      const months = Array.from({ length: 40 }, (_, i) => `W${i + 1}`);
      const file = await oars(`  categories: ${months.join(" · ")}`, `  series "Oars": ${months.map((_m, i) => i + 3).join(" · ")}`, `  series "Rowlocks": ${months.map((_m, i) => i + 1).join(" · ")}`);
      const path = join(`${file}.ao`, "charts", readdirSync(join(`${file}.ao`, "charts"))[0] ?? "");
      const text = readFileSync(path, "utf8");
      const now = text.replace(/^(\| W7 \|.*\| )\d+ \|$/mu, "$1many |").replace("| W9 | 11 |", "| W9 | 12 |");
      expect(now).toMatch(/^\| W7 \| 9 \| many \|$/mu);
      expect(now).toContain("| W9 | 12 |");
      writeFileSync(path, now);
      const s = await ao("save", file);
      expect(s.exit, s.text).toBe(1);
      expect(readFileSync(path, "utf8")).toBe(now);
    });
  });
});

describe("the chart's own line", () => {
  const HEAD = /^\{[a-z0-9]+\} content · chart, /u;

  /** The line number of the chart's piece line in slide 2's file. */
  const headLine = (file: string): number =>
    readFileSync(slidePath(file, 2), "utf8")
      .split("\n")
      .findIndex((l) => HEAD.test(l)) + 1;

  /** A deck whose second slide holds a column chart titled "Wrens Seen By Week". */
  async function deck(): Promise<string> {
    const file = written("Thicket counts.pptx", new Uint8Array());
    rmSync(file);
    expect((await ao("new", file)).exit).toBe(0);
    const theme = readFileSync(join(`${file}.ao`, "theme.md"), "utf8");
    const layout = /^- "([^"]+)": title, content · /mu.exec(theme)?.[1] ?? "";
    writeFileSync(
      join(`${file}.ao`, "slides/01a.md"),
      [
        `# slide · layout "${layout}"`,
        "title: Thicket counts",
        "content: chart column",
        "  title: Wrens Seen By Week",
        "  categories: Week 1 · Week 2 · Week 3",
        '  series "Wrens": 4 · 9 · 13',
        "",
      ].join("\n"),
    );
    expect((await ao("save", file)).exit).toBe(0);
    expect(readFileSync(slidePath(file, 2), "utf8")).toMatch(
      /^\{[a-z0-9]+\} content · chart, clustered column, "Wrens Seen By Week", 1 series × 3 categories · /mu,
    );
    return file;
  }

  it("writes a chart's title edited in the quotes of its piece line", async () => {
    const file = await deck();
    edit(file, 2, HEAD, (l) => l.replace('"Wrens Seen By Week"', '"Wrens seen by week"'));
    const s = await ao("save", file);
    expect(s.text).not.toMatch(/^Nothing to write/u);
    expect(s.exit).toBe(0);
    expect(await reread(file, 2)).toMatch(/^ {2}title: Wrens seen by week$/mu);
  });

  it("names a chart's kind edited on its piece line, which no save changes", async () => {
    const file = await deck();
    edit(file, 2, HEAD, (l) => l.replace("chart, clustered column,", "chart, line,"));
    const at = `line ${headLine(file)}: not written: `;
    const s = await ao("save", file);
    expect(s.text.split("\n").filter((l) => l.includes(at))).toEqual([
      expect.stringMatching(/make a new chart/u),
    ]);
    expect(s.exit).toBe(1);
    expect(await reread(file, 2)).toMatch(/· chart, clustered column, "Wrens Seen By Week", /u);
  });

  it("names a title written one way in the quotes and another on its `title:` line", async () => {
    const file = await deck();
    edit(file, 2, HEAD, (l) => l.replace('"Wrens Seen By Week"', '"Wrens by week"'));
    edit(file, 2, /^ {2}title: /u, () => "  title: Wrens counted weekly");
    const at = `line ${headLine(file)}: not written: `;
    const s = await ao("save", file);
    expect(s.text.split("\n").filter((l) => l.includes(at))).toEqual([
      expect.stringMatching(/write it once, on its `title:` line/u),
    ]);
    expect(await reread(file, 2)).toMatch(/^ {2}title: Wrens counted weekly$/mu);
  });
});

describe("a chart in the place of a table", () => {
  /** A new deck whose slide 2 holds a table of pots by slipway, saved. */
  async function deckWithTable(): Promise<string> {
    const file = written("Kelp rafts.pptx", new Uint8Array());
    rmSync(file);
    await ao("new", file);
    writeFileSync(
      join(`${file}.ao`, "slides/01a.md"),
      [
        '# slide · layout "Title Only"',
        "title: Pots by slipway",
        "table · x 0.60 y 1.80 w 8.00 h 1.60",
        "  | Slipway | 2034 | 2035 |",
        "  | Lowmere | 10 | 12 |",
        "  | Spratt | 20 | 18 |",
        "  | Cleave | 30 | 33 |",
        "",
      ].join("\n"),
    );
    await ao("save", file);
    return file;
  }

  /** Slide 2's table block replaced by these lines. */
  function tableReplaced(file: string, lines: readonly string[]): void {
    const path = slidePath(file, 2);
    const now = readFileSync(path, "utf8").split("\n");
    const k = now.findIndex((l) => /^\{[a-z0-9]+\} table /u.test(l));
    let end = k + 1;
    while (end < now.length && now[end]?.startsWith("  ")) end++;
    writeFileSync(path, [...now.slice(0, k), ...lines, ...now.slice(end)].join("\n"));
  }

  const tableLines = (file: string): string[] =>
    readFileSync(slidePath(file, 2), "utf8")
      .split("\n")
      .filter((l) => / table 4 × 3 · /u.test(l));

  describe("a chart written in place of a slide's table", () => {
    it("takes a series line that names its colour before the `: `", async () => {
      const file = await deckWithTable();
      tableReplaced(file, [
        "chart column · x 0.60 y 1.80 w 8.00 h 4.00",
        "  categories: Lowmere · Spratt · Cleave",
        '  series "2034" · colour accent3: 10 · 20 · 30',
        '  series "2035" · colour accent5: 12 · 18 · 33',
      ]);
      const saved = await ao("save", file);
      const series = readFileSync(slidePath(file, 2), "utf8")
        .split("\n")
        .filter((l) => l.startsWith("  series "));
      expect({
        refused: saved.text.includes("Not written"),
        table: tableLines(file),
        series,
      }).toEqual({
        refused: false,
        table: [],
        series: [
          '  series "2034": 10 · 20 · 30 · colour accent3',
          '  series "2035": 12 · 18 · 33 · colour accent5',
        ],
      });
    });

    it("not written, leaves the table it replaces undeleted, and says so", async () => {
      const file = await deckWithTable();
      tableReplaced(file, [
        "chart column · x 0.60 y 1.80 w 8.00 h 4.00",
        '  series "2034": 10 · 20 · 30',
      ]);
      const saved = await ao("save", file);
      expect({
        head: saved.text.split("\n")[0],
        deleted: /\bdeleted$/mu.test(saved.text),
        said: /: not written: \{[a-z0-9]+\} table 4 × 3, deleted, is not deleted either, since the chart column written in its place is not written: it is back$/mu.test(
          saved.text,
        ),
        table: tableLines(file).length,
      }).toEqual({
        head: "Not saved: no line of the folder was written to Kelp rafts.pptx by this save; it keeps what the folder's earlier save wrote.",
        deleted: false,
        said: true,
        table: 1,
      });
    });
  });
});

describe("labels beside another chart's", () => {
  const MONTHS = ["Jan", "Feb", "Mar", "Apr", "May", "Jun", "Jul", "Aug", "Sep", "Oct", "Nov", "Dec"];

  const values = (from: number): string => MONTHS.map((_, i) => from + i * 10).join(" · ");

  const MANY = `# slide · layout "Title and Content"\ntitle: Two kilns by month\ncontent: chart column\n  categories: ${MONTHS.join(" · ")}\n  series "East": ${values(200)}\n  series "West": ${values(150)}\n  alt: Two kilns`;

  const few = (title: string): string =>
    `# slide · layout "Title and Content"\ntitle: ${title}\ncontent: chart bar\n  categories: Mugs · Dishes · Jugs\n  series "Sold": 420 · 310 · 90\n  alt: Pots sold`;

  const shape = (xml: string): { axis: boolean; legend: boolean; labels: boolean } => ({
    axis: /<c:valAx>.*?<c:delete val="0"\/>/su.test(xml),
    legend: xml.includes("<c:legend>"),
    labels: xml.includes('<c:showVal val="1"/>'),
  });

  it("a chart of few bars keeps its labels beside one of many bars, in the same save and in a later one", async () => {
    const { file } = await newDeck(MANY, few("What sold"));
    expect(shape(partOf(file, "/ppt/charts/chart1.xml"))).toEqual({ axis: true, legend: true, labels: false });
    expect(shape(partOf(file, "/ppt/charts/chart2.xml"))).toEqual({ axis: false, legend: false, labels: true });
    writeFileSync(join(`${file}.ao`, "slides", "03a.md"), `${few("What sold in the spring")}\n`);
    const s = await ao("save", file);
    expect(s.exit, s.text).toBe(0);
    expect(shape(partOf(file, "/ppt/charts/chart3.xml"))).toEqual({ axis: false, legend: false, labels: true });
  });
});
