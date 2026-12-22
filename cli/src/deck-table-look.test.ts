// A table's lines, marks and sides are what its line says, and a new table reads as a table should: words on the
// left, figures on the right, a total set apart.
import { readFileSync, rmSync, writeFileSync } from "node:fs";
import { join } from "node:path";
import { box, type GPiece } from "@agentic-office/bench/generator/pptx";
import { DEFAULT_LIMITS, openPackage, partXml } from "@agentic-office/service/core";
import type { PartName } from "@agentic-office/types";
import { afterEach, describe, expect, it } from "vitest";
import { ao, edit, reread, slidePath } from "./testing/deck-folder.ts";
import { partsRewritten } from "./testing/decks.ts";
import { removeCopies, written } from "./testing/files.ts";
import { newDeck, slideOf, slideXml } from "./testing/new-deck.ts";
import { deckPart, smallDeck, titleOf } from "./testing/small-deck.ts";
import { bodyRows, rowsPut, stateDeck } from "./testing/state-table.ts";

afterEach(removeCopies);

const LINE = /^\{[a-z0-9]+\} content · table /u;

describe("lines between its cells", () => {
  const ROWS = [
    ["Kite", "Tails"],
    ["Sled", "None"],
    ["Rhomb", "Two"],
  ];

  const table: GPiece = { kind: "table", name: "Table 2", box: box(1, 2, 6, 1.5), rows: ROWS };

  const deck = (): Uint8Array => smallDeck("Kite tails", [{ layout: "Title Only", pieces: [titleOf("Tails"), table] }]);

  const LINE = /^\{\w+\} table /u;

  const TITLE = /^\{\w+\} title /u;

  const lineOf = async (file: string, find = LINE): Promise<string> =>
    (await reread(file, 1)).split("\n").find((l) => find.test(l)) ?? "";

  const cells = (file: string): string[] => deckPart(file, "/ppt/slides/slide1.xml").match(/<a:tc>[^]*?<\/a:tc>/gu) ?? [];

  /** The table's line rewritten by `to`, saved, and read back in a copy opened anew. */
  async function after(to: (line: string) => string, file = written("kite tails.pptx", deck())) {
    expect((await ao("open", file)).exit).toBe(0);
    edit(file, 1, LINE, (l) => {
      expect(to(l)).not.toBe(l);
      return to(l);
    });
    return { ...(await ao("save", file)), file, line: await lineOf(file) };
  }

  const plus = (fact: string) => (l: string): string => `${l} · ${fact}`;

  describe("a table's lines, by its line", () => {
    it("are drawn between its rows alone, in a colour of the theme", async () => {
      const { exit, file, line } = await after(plus("lines 1 pt accent1 between rows"));
      expect(exit).toBe(0);
      expect(line).toContain(" · lines 1 pt accent1 between rows");
      const [first, , , , , last] = cells(file);
      expect(first).toMatch(/<a:lnT [^>]*><a:noFill\/>[^]*<a:lnB [^>]*><a:solidFill><a:schemeClr val="accent1"\/>/u);
      expect(last).toMatch(/<a:lnT [^>]*><a:solidFill>[^]*<a:lnB [^>]*><a:noFill\/>/u);
      expect(first).toMatch(/<a:lnL [^>]*><a:noFill\/>/u);
    });

    it("go with their fact, and leave the table's style its own", async () => {
      const { file, line } = await after(plus("no lines"));
      expect(line).toContain(" · no lines");
      const back = await after((l) => l.replace(" · no lines", ""), file);
      expect(back.text).toContain("lines taken off: its table style's are drawn now");
      expect(back.exit).toBe(0);
      expect(back.line).not.toMatch(/lines/u);
      expect(cells(file).join("")).not.toMatch(/<a:ln[LRTB]\b/u);
    });
  });

  it("a table ruled by hand in two looks shows both, and one look typed takes their place", async () => {
    const two = partsRewritten(
      deck(),
      (d) => d.slides.map((s) => s.part),
      (xml) => {
        const ln = (side: string, w: number, rgb: string): string =>
          `<a:${side} w="${w}"><a:solidFill><a:srgbClr val="${rgb}"/></a:solidFill></a:${side}>`;
        let n = 0;
        return xml.replaceAll(/<a:tcPr[^>]*?(?:\/>|>)/gu, (m) => {
          n += 1;
          const own = n <= 2 ? ln("lnB", 25400, "1F4E79") : ln("lnB", 6350, "BFBFBF");
          return m.endsWith("/>") ? `${m.slice(0, -2)}>${own}</a:tcPr>` : `${m}${own}`;
        });
      },
    );
    const file = written("kite tails.pptx", two);
    expect(await lineOf(file)).toContain(" · lines 2 pt 1F4E79, 0.5 pt BFBFBF");
    const { exit, line } = await after((l) => l.replace(/lines 2 pt 1F4E79, 0.5 pt BFBFBF/u, "lines 0.5 pt BFBFBF"), file);
    expect(exit).toBe(0);
    expect(line).toContain(" · lines 0.5 pt BFBFBF");
  });

  it("a new table is ruled as its line says", async () => {
    const file = written("kite tails.pptx", smallDeck("Kite tails", [{ layout: "Title Only", pieces: [titleOf("Tails")] }]));
    expect((await ao("open", file)).exit).toBe(0);
    edit(file, 1, TITLE, (l) => `${l}\ntable · lines 0.5 pt BFBFBF between rows\n  | Kite | Tails |\n  | Sled | None |`);
    const { exit } = await ao("save", file);
    expect(exit).toBe(0);
    expect(await lineOf(file)).toContain(" · lines 0.5 pt BFBFBF between rows");
  });
});

describe("header, total and end columns", () => {
  /** A deck whose slide 2 holds a table with the flags given, in a style whose every edge band has bold words. */
  async function deck(flags: string): Promise<string> {
    const file = written("Gantry.pptx", new Uint8Array());
    rmSync(file);
    expect((await ao("new", file)).exit).toBe(0);
    const layout = /^- "([^"]+)": title, content · /mu.exec(readFileSync(join(`${file}.ao`, "theme.md"), "utf8"))?.[1] ?? "";
    const rows = ["lift | may | june | both", "north mast | 4 | 7 | 11", "tail winch | 2 | 9 | 11", "sum | 6 | 16 | 22"].map((r) => `  | ${r} |`);
    writeFileSync(join(`${file}.ao`, "slides/01a.md"), [`# slide · layout "${layout}"`, "title: lifts by month", "content:", "  table", ...rows, ""].join("\n"));
    expect((await ao("save", file)).exit).toBe(0);
    await ao("close", file);
    const bold = ["lastCol", "firstCol", "lastRow"].map((b) => `<a:${b}><a:tcTxStyle b="on"/><a:tcStyle/></a:${b}>`).join("");
    const marked = partsRewritten(
      readFileSync(file),
      (d) => [...(d.slides[1] === undefined ? [] : [d.slides[1].part]), "/ppt/tableStyles.xml" as PartName],
      (xml) => xml.replace(/<a:tblPr\b[^>]*>/u, `<a:tblPr${flags}>`).replace("<a:firstRow>", `${bold}<a:firstRow>`),
    );
    writeFileSync(file, marked);
    expect((await ao("open", file)).exit).toBe(0);
    return file;
  }

  /** The saved table's start tag of properties, then each row's words; its style alone draws them bold. */
  function table(file: string): string[] {
    const opened = openPackage(new Uint8Array(readFileSync(file)), DEFAULT_LIMITS, ["presentation"]);
    const read = opened.ok ? partXml(opened.doc, "/ppt/slides/slide2.xml") : null;
    const xml = read?.ok === true ? read.xml.text : "";
    expect(xml).not.toMatch(/<a:rPr\b[^>]* b="/u);
    const rows = [...xml.matchAll(/<a:tr\b.*?<\/a:tr>/gsu)].map((r) => [...r[0].matchAll(/<a:t>([^<]*)<\/a:t>/gu)].map((t) => t[1] ?? "").join(" | "));
    return [/<a:tblPr\b[^>]*>/u.exec(xml)?.[0] ?? "", ...rows];
  }

  /** A save that writes every line, after which there is nothing more to save. */
  async function saved(file: string): Promise<string> {
    const s = await ao("save", file);
    expect(s.text).not.toMatch(/not written/iu);
    expect(s.exit).toBe(0);
    expect((await ao("save", file)).text).toMatch(/^Nothing to save/u);
    return s.text;
  }

  describe("a table whose style bolds the words of its marked rows and columns", () => {
    it("loses its header row's mark once its line says so", async () => {
      const file = await deck(' bandRow="1" firstRow="1"');
      rowsPut(file, 2, LINE, (l) => [l.replace(" · table style", " · no header row marked · table style")]);
      await saved(file);
      expect(table(file)[0]).toBe('<a:tblPr bandRow="1">');
    });

    it("loses its marked last column, and takes one before its marked first", async () => {
      const file = await deck(' firstCol="1" lastCol="1"');
      rowsPut(file, 2, /^ {2}\| \{/u, (l) => [l.replace(/ \{[a-z0-9]+\} [^|{}]+\|$/u, "")]);
      await saved(file);
      expect(table(file).slice(1)).toEqual(["lift | may | june", "north mast | 4 | 7", "tail winch | 2 | 9", "sum | 6 | 16"]);
      let k = 0;
      rowsPut(file, 2, /^ {2}\| \{/u, (l) => [l.replace(/^ {2}\|/u, `  | ${["no", "1", "2", "3"][k++] ?? ""} |`)]);
      await saved(file);
      expect(table(file).slice(1)).toEqual(["no | lift | may | june", "1 | north mast | 4 | 7", "2 | tail winch | 2 | 9", "3 | sum | 6 | 16"]);
    });
  });
});

describe("facts typed beside it", () => {
  const LIFTS = ["ref | lift | state", "g-4 | north mast | halted", "g-2 | long jib | slow", "g-1 | slew ring | fine"];

  const deck = (): Promise<string> => stateDeck([LIFTS], { halted: "C0392B" });

  const WIDE = "widths 3.00, 6.00, 3.13 in";

  const lineOf = (file: string): string => readFileSync(slidePath(file, 2), "utf8").split("\n").find((l) => LINE.test(l)) ?? "";

  /** A save that writes all of `n` changes, after which there is nothing more to save. */
  async function saved(file: string, n: number): Promise<string> {
    const s = await ao("save", file);
    expect(s.text).toMatch(new RegExp(`^Saved Gantry\\.pptx: ${n} changes? written\\.$`, "mu"));
    expect((await ao("save", file)).text).toMatch(/^Nothing to save/u);
    return s.text;
  }

  describe("a table's facts", () => {
    it("are taken from lines of their own under its rows, indented or not, and the receipt says so", async () => {
      const file = await deck();
      rowsPut(file, 2, /\} g-1 \|/u, (l) => [l, `  ${WIDE}`, "cell fills: row 3 F6B26B"]);
      const text = await saved(file, 2);
      expect(text).toMatch(/line \d+: `cell fills row 3 F6B26B` is read as a fact of \{[a-z0-9]+\} content, not as words on the slide$/mu);
      expect(lineOf(file)).toContain(WIDE);
      expect(bodyRows(file, 2).slice(0, 2)).toEqual(["g-4 | north mast | halted C0392B", "g-2 F6B26B | long jib F6B26B | slow F6B26B"]);
    });

    it("are taken beside one of their kind the line has, and before its box", async () => {
      const file = await deck();
      edit(file, 2, LINE, (l) => `${l.replace(" · x ", " · no header row marked · x ")} · ${WIDE} · cell fills row 3 F6B26B`);
      await saved(file, 3);
      expect(lineOf(file)).toMatch(new RegExp(` · no header row marked · .* · ${WIDE} · `, "u"));
      expect(bodyRows(file, 2).slice(0, 2)).toEqual(["g-4 | north mast | halted C0392B", "g-2 F6B26B | long jib F6B26B | slow F6B26B"]);
    });
  });
});

describe("words left and figures right", () => {
  const slide = (title: string, rows: readonly string[]): string =>
    ['# slide · layout "Title and Content"', `title: ${title}`, "content:", ...rows.map((r) => `  | ${r} |`)].join("\n");

  /** The words of slide n's table cells that are aligned right, in order. */
  const rightIn = (file: string, n: number): string[] =>
    [...slideXml(file, n).matchAll(/<a:tc>[\s\S]*?<\/a:tc>/gu)]
      .filter(([c]) => /<a:pPr[^>]* algn="r"/u.test(c))
      .map(([c]) => [...c.matchAll(/<a:t>([^<]*)<\/a:t>/gu)].map((m) => m[1]).join(""));

  const WORDS = ["Kiln | Fired by | Fault", "Low kiln | Gas | Door sticks", "Old kiln | Wood | Needs two people"];

  describe("a new table after one that opens with a column of figures", () => {
    it("has its words on the left and only its figures on the right", async () => {
      const { file } = await newDeck(
        slide("Pots by batch", ["Batch | Pots", "12 | 140", "13 | 155"]),
        slide("Three kilns", WORDS),
        slide("What they burn", ["Kiln | Bags | Note", "Low kiln | 14 | Cheap", "Old kiln | 30 | Local"]),
      );
      expect({ first: rightIn(file, 2), words: rightIn(file, 3), mixed: rightIn(file, 4) }).toEqual({
        first: ["Batch", "Pots", "12", "140", "13", "155"],
        words: [],
        mixed: ["Bags", "14", "30"],
      });
    });

    it("has a first column of years on the left, and the figures of the table after it on the right", async () => {
      const { file } = await newDeck(
        slide("Pots by year", ["Year | Pots", "2031 | 140", "2032 | 155"]),
        slide("What they burn", ["Kiln | Bags | Note", "Low kiln | 14 | Cheap", "Old kiln | 30 | Local"]),
      );
      expect({ years: rightIn(file, 2), next: rightIn(file, 3) }).toEqual({
        years: ["Pots", "140", "155"],
        next: ["Bags", "14", "30"],
      });
    });

    it("has figures that share a unit on the right, their header with them, and those of several units on the left", async () => {
      const { file } = await newDeck(
        slide("What they burn", [
          "Kiln | Power | Clay | Firing | Shelf | Lit",
          "Low kiln | 80 kW | 1 crate | 3 days | 12a | 3 May",
          "Old kiln | 120 kW | 40 crates | 2 weeks | 14a | 9 May",
        ]),
      );
      expect(rightIn(file, 2)).toEqual(["Power", "Clay", "80 kW", "1 crate", "120 kW", "40 crates"]);
    });
  });
});

describe("a total", () => {
  const table = (...rows: readonly string[]): string => `content: table\n${rows.map((r) => `  | ${r} |`).join("\n")}`;

  const slide = (...rows: readonly string[]): string => `# slide · layout "Title and Content"\ntitle: Hay by field\n${table(...rows)}`;

  /** Whether the last row of slide n's table is set apart as its total. */
  const apart = (file: string, n: number): boolean =>
    slideOf(file, n).slide.pieces.find((p) => p.table != null)?.table?.flags.lastRow === true;

  describe("the last row of a new table", () => {
    it.each([
      ["whose shares make a hundred", ["Field | Share", "Long acre | 33%", "Mill field | 33%", "The rest | 33%", "The farm | 100%"]],
    ])("%s is set apart", async (_, rows) => {
      const { file } = await newDeck(slide(...rows));
      expect(apart(file, 2)).toBe(true);
    });

    it.each([
      ["named by a year", ["Year | Bales", "2029 | 40", "2030 | 60", "2031 | 100"]],
    ])("%s is a row like the others", async (_, rows) => {
      const { file } = await newDeck(slide(...rows));
      expect(apart(file, 2)).toBe(false);
    });
  });
});

describe("typed as Markdown has it", () => {
  /** The words of each row of slide n's one table. */
  function rowsOf(file: string, n: number): string[] {
    const all = slideOf(file, n).slide.pieces.flatMap((p) => (p.table == null ? [] : [p.table]));
    expect(all).toHaveLength(1);
    return (all[0]?.rows ?? []).map((r) =>
      r.cells.map((c) => (c.text?.paragraphs ?? []).map((x) => x.runs.map((q) => ("text" in q ? q.text : "")).join("")).join("/")).join(" | "),
    );
  }

  const ROWS = ["Quay | Depth", "North | 2.1 m", "South | 3.4 m"];

  const typed = (rule: string, first = "table"): string =>
    `${first}\n${["| Quay | Depth |", rule, "| North | 2.1 m |", "| South | 3.4 m |"].map((l) => `  ${l}`).join("\n")}`;

  it.each([
    ["a placeholder", '# slide · layout "Title and Content"\ntitle: Quays\n', "|:------|------:|", "content: table"],
  ])("makes a table typed with a rule under its head on %s of its rows alone", async (_, head, rule, first) => {
    const { file, saved } = await newDeck(`${head}${typed(rule, first)}`);
    expect(saved).not.toMatch(/ot written/u);
    expect(rowsOf(file, 2)).toEqual(ROWS);
  });

  it("keeps a row of single dashes", async () => {
    const { file } = await newDeck(`# slide · layout "Title Only"\ntitle: Quays\n${typed("| - | - |")}`);
    expect(rowsOf(file, 2)).toEqual([ROWS[0], "- | -", ...ROWS.slice(1)]);
  });
});
