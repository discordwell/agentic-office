// The size on a piece's line is that of all its words, and with it deleted they go back to the size their place gives
// them.
import { readFileSync, rmSync, writeFileSync } from "node:fs";
import { join } from "node:path";
import { box, type GPiece } from "@agentic-office/bench/generator/pptx";
import { DEFAULT_LIMITS, openPackage, partXml } from "@agentic-office/service/core";
import { afterEach, describe, expect, it } from "vitest";
import { ao, edit, reread, slidePath } from "./testing/deck-folder.ts";
import { generatedDeck, partsRewritten } from "./testing/decks.ts";
import { removeCopies, written } from "./testing/files.ts";
import { boxOf, contentOf, deckPart, smallDeck, titleOf } from "./testing/small-deck.ts";

afterEach(removeCopies);

describe("words of several sizes", () => {
  const EMU = 914400;

  type Run = readonly [words: string, pt: number | null];

  const para = (...runs: readonly Run[]): string =>
    `<a:p>${runs.map(([w, pt]) => `<a:r><a:rPr lang="en-US"${pt === null ? "" : ` sz="${pt * 100}"`}/><a:t>${w}</a:t></a:r>`).join("")}</a:p>`;

  /** Slide 1 of a generated deck with this shape too. */
  const shapeOn = (shape: string): Uint8Array =>
    partsRewritten(
      generatedDeck("briefing.6"),
      (d) => [d.slides[0]?.part].filter((p) => p !== undefined),
      (xml) => xml.replace("</p:spTree>", `${shape}</p:spTree>`),
    );

  /** Slide 1 with one text box of these paragraphs. */
  const boxOn = (...paras: readonly string[]): Uint8Array =>
    shapeOn(
      `<p:sp><p:nvSpPr><p:cNvPr id="971" name="desk note"/><p:cNvSpPr txBox="1"/><p:nvPr/></p:nvSpPr><p:spPr><a:xfrm><a:off x="${EMU}" y="${4 * EMU}"/><a:ext cx="${5 * EMU}" cy="${2.5 * EMU}"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom></p:spPr><p:txBody><a:bodyPr wrap="square"/><a:lstStyle/>${paras.join("")}</p:txBody></p:sp>`,
    );

  const LINE = /^\{[a-z0-9]+\} text box · x 1\.00 y 4\.00 /u;

  const boxLine = (file: string): string =>
    readFileSync(slidePath(file, 1), "utf8")
      .split("\n")
      .find((l) => LINE.test(l)) ?? "";

  const sizeShown = (file: string): string => / · (text [^·]*? pt)\b/u.exec(boxLine(file))?.[1] ?? "none";

  /** Each run of the box with its size in the file: "Stamp desk 21". */
  function runs(file: string): string[] {
    const opened = openPackage(new Uint8Array(readFileSync(file)), DEFAULT_LIMITS, ["presentation"]);
    const read = opened.ok ? partXml(opened.doc, "/ppt/slides/slide1.xml") : null;
    const xml = read?.ok === true ? (read.xml.text.split('name="desk note"')[1] ?? "") : "";
    return [...xml.matchAll(/<a:r>.*?<a:t>([^<]*)<\/a:t><\/a:r>/gu)].map(
      (m) => `${m[1] ?? ""} ${/ sz="(\d+)"/u.exec(m[0])?.[1] ?? "none"}`,
    );
  }

  async function sized(file: string, size: string): Promise<{ exit: number; text: string }> {
    edit(file, 1, LINE, (l) => l.replace(/ · text [^·]*? pt\b/u, ` · ${size}`));
    return ao("save", file);
  }

  const HEADED = [
    para(["Stamp desk", 24]),
    para(["Bring the card and the parcel slip", 18]),
    para(["Ask for the green form", 18]),
  ];

  it("keeps a heading larger than the lines under it when the piece takes one new size, and says the sizes", async () => {
    const file = written("parcel desk.pptx", boxOn(...HEADED));
    expect((await ao("open", file)).exit).toBe(0);
    expect(sizeShown(file)).toBe("text 18–24 pt");
    const saved = await sized(file, "text 16 pt");
    expect(saved.text).toMatch(/\{\w+\} text 18–24 pt → 16–21 pt, .*`text 16–16 pt` gives all its words one size/u);
    expect({ exit: saved.exit, shown: sizeShown(file), runs: runs(file) }).toEqual({
      exit: 0,
      shown: "text 16–21 pt",
      runs: ["Stamp desk 2100", "Bring the card and the parcel slip 1600", "Ask for the green form 1600"],
    });
  });

  it("counts the size words take from their place, and the sizes within one line", async () => {
    // A text box's words that state no size are drawn at 18 pt.
    const file = written("parcel desk.pptx", boxOn(para(["42", 40], [" of 60 parcels came back dry", null])));
    expect((await ao("open", file)).exit).toBe(0);
    expect(sizeShown(file)).toBe("text 18–40 pt");
    await sized(file, "text 14 pt");
    expect(runs(file)).toEqual(["42 3100", " of 60 parcels came back dry 1400"]);
  });

  const TABLE = / table \d+ × 2 /u;

  const cell = (words: string, pt: number): string =>
    `<a:tc><a:txBody><a:bodyPr/><a:lstStyle/>${para([words, pt])}</a:txBody><a:tcPr/></a:tc>`;

  const row = (pt: number, ...cells: readonly string[]): string =>
    `<a:tr h="370840">${cells.map((c) => cell(c, pt)).join("")}</a:tr>`;

  /** A table of two columns from `y` inches down, its header at 16 pt over rows at 12 pt. */
  const grid = (y: number, ...rows: readonly string[]): string =>
    `<p:graphicFrame><p:nvGraphicFramePr><p:cNvPr id="971" name="desk note"/><p:cNvGraphicFramePr/><p:nvPr/></p:nvGraphicFramePr><p:xfrm><a:off x="${EMU}" y="${y * EMU}"/><a:ext cx="${4 * EMU}" cy="${(rows.length + 1) * 370840}"/></p:xfrm><a:graphic><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/table"><a:tbl><a:tblPr firstRow="1"/><a:tblGrid><a:gridCol w="${2 * EMU}"/><a:gridCol w="${2 * EMU}"/></a:tblGrid>${row(16, "Shelf", "Parcels")}${rows.join("")}</a:tbl></a:graphicData></a:graphic></p:graphicFrame>`;

  it("names a range for a table of two sizes past the slide's foot, and it is inside at it", async () => {
    const rows = Array.from({ length: 9 }, (_, k) => row(14, `Bay ${k + 1}`, `${7 * (k + 1)}`));
    const file = written("parcel desk.pptx", shapeOn(grid(4, ...rows)));
    expect((await ao("open", file)).exit).toBe(0);
    const flag = /⚑ the table's foot runs .* past the slide's foot, .*: write `(text (\d+)–(\d+) pt)` for `text 14–16 pt`/u;
    const named = flag.exec(readFileSync(slidePath(file, 1), "utf8"));
    expect(Number(named?.[2])).toBeLessThan(Number(named?.[3]));
    edit(file, 1, TABLE, (l) => l.replace("text 14–16 pt", named?.[1] ?? ""));
    expect((await ao("save", file)).exit).toBe(0);
    const now = readFileSync(slidePath(file, 1), "utf8");
    expect(now).toContain(` · ${named?.[1] ?? "none"} · `);
    expect(now).not.toMatch(/the table's foot runs/u);
  });

  const DESKS = ["Stamp desk", "Map room", "Night rack", "Repair bench"];

  it("names a range for an overflowing body of several sizes, and its words fit at it", async () => {
    const file = written("parcel desk.pptx", new Uint8Array());
    rmSync(file);
    expect((await ao("new", file)).exit).toBe(0);
    const theme = readFileSync(join(`${file}.ao`, "theme.md"), "utf8");
    const layout = /^- "([^"]+)": title, content · /mu.exec(theme)?.[1] ?? "";
    const items = DESKS.flatMap((d) => [`  • ${d}`, "    • open until the last parcel is in", "    • closed on fair days"]);
    writeFileSync(
      join(`${file}.ao`, "slides/01a.md"),
      [`# slide · layout "${layout}"`, "title: Parcels and shelves", "content:", ...items, ""].join("\n"),
    );
    expect((await ao("save", file)).exit).toBe(0);
    const path = slidePath(file, 2);
    const flag = /⚑ overflows by .*add `· (text (\d+)–(\d+) pt)` to the end/u.exec(readFileSync(path, "utf8"));
    expect(Number(flag?.[2])).toBeLessThan(Number(flag?.[3]));
    edit(file, 2, / content · /u, (l) => `${l} · ${flag?.[1] ?? ""}`);
    expect((await ao("save", file)).exit).toBe(0);
    const now = readFileSync(slidePath(file, 2), "utf8");
    expect(now).toMatch(new RegExp(` content · .* · fits, .* · ${flag?.[1] ?? "none"}\\b`, "u"));
    expect(now).not.toMatch(/overflow/u);
  });
});

describe("a field and a line break", () => {
  /** A new deck whose second slide holds a text box at 11 pt, its one paragraph two lines with a break between. */
  async function hoistDeck(name: string): Promise<string> {
    const file = written(name, new Uint8Array());
    rmSync(file);
    expect((await ao("new", file)).exit).toBe(0);
    const theme = readFileSync(join(`${file}.ao`, "theme.md"), "utf8");
    const layout = /^- "([^"]+)": title · /mu.exec(theme)?.[1] ?? "";
    writeFileSync(
      join(`${file}.ao`, "slides/01a.md"),
      `# slide · layout "${layout}"\ntitle: Hoist checks\ntext box · x 1.00 y 2.00 w 3.00 h 1.20 · text 11 pt\n  Winch greased in spring↵Hook next\n`,
    );
    expect((await ao("save", file)).exit).toBe(0);
    return file;
  }

  /** The piece's line of slide 2 set to `size`, saved: the lines not written, the line after, and the close's exit. */
  async function sized(file: string, piece: RegExp, size: string) {
    const path = slidePath(file, 2);
    writeFileSync(
      path,
      readFileSync(path, "utf8").replace(piece, (l) => l.replace(/text \d+ pt/u, size)),
    );
    const saved = await ao("save", file);
    return {
      refused: saved.text.split("\n").filter((l) => /not written/iu.test(l)),
      line: readFileSync(path, "utf8").match(piece)?.[0] ?? "",
      closed: (await ao("close", file)).exit,
    };
  }

  it("writes a size on a slide number", async () => {
    const file = await hoistDeck("Hoist checks.pptx");
    const number = /^\{[a-z0-9]+\} slide number · .* · text \d+ pt: .*$/mu;
    expect(readFileSync(slidePath(file, 2), "utf8")).toMatch(number);
    const got = await sized(file, number, "text 14 pt");
    expect({ ...got, line: / · text 14 pt: /u.test(got.line) }).toEqual({
      refused: [],
      line: true,
      closed: 0,
    });
  });

  it("writes a size on a box whose line break and paragraph end have their own size", async () => {
    const made = await hoistDeck("Hoist checks first.pptx");
    expect((await ao("close", made)).exit).toBe(0);
    // As PowerPoint writes them: the break and the paragraph's end each state the words' size.
    const bytes = partsRewritten(
      new Uint8Array(readFileSync(made)),
      (d) => (d.slides[1] === undefined ? [] : [d.slides[1].part]),
      (xml) =>
        xml.replace(
          /<a:br(?:\/>|>.*?<\/a:br>)(.*?Hook next<\/a:t><\/a:r>)(?:<a:endParaRPr[^>]*\/>)?<\/a:p>/u,
          '<a:br><a:rPr lang="en-US" sz="1100"/></a:br>$1<a:endParaRPr lang="en-US" sz="1100"/></a:p>',
        ),
    );
    const file = written("Hoist checks again.pptx", bytes);
    expect((await ao("open", file)).exit).toBe(0);
    const box = /^\{[a-z0-9]+\} text box · .* · text \d+ pt.*$/mu;
    expect(readFileSync(slidePath(file, 2), "utf8").match(box)?.[0]).toMatch(/ · text 11 pt\b/u);
    const got = await sized(file, box, "text 16 pt");
    expect({ ...got, line: / · text 16 pt\b/u.test(got.line) }).toEqual({
      refused: [],
      line: true,
      closed: 0,
    });
  });
});

describe("back to the layout's", () => {
  const GEORGIA = { font: "Georgia" };

  const lines = ["Tails go on last", "Two spools tangle at once"];

  /** Slide 1: a title of 24 pt; slide 2: a content of 15 pt in Georgia; slide 3: a text box so. */
  const deck = (): Uint8Array =>
    smallDeck("Kite notes", [
      { layout: "Title Only", pieces: [titleOf("Kite notes", { size: 24 })] },
      { layout: "Title and Content", pieces: [titleOf("Spools"), contentOf(lines, { size: 15, ...GEORGIA })] },
      { layout: "Title Only", pieces: [titleOf("Knots"), boxOf("Note 2", 2, "Fly at dusk", { size: 15, ...GEORGIA })] },
    ]);

  /** The first line of slide `n` that `find` matches, rewritten by `to`, saved and read back in a copy opened anew. */
  async function after(bytes: Uint8Array, n: number, find: RegExp, to: (line: string) => string) {
    const file = written("kite notes.pptx", bytes);
    expect((await ao("open", file)).exit).toBe(0);
    edit(file, n, find, (l) => {
      expect(to(l)).not.toBe(l);
      return to(l);
    });
    const said = await ao("save", file);
    return { ...said, file, line: (await reread(file, n)).split("\n").find((l) => find.test(l)) ?? "" };
  }

  const less = (fact: RegExp) => (l: string): string => l.replace(fact, "");

  const SIZE = / · text \d+ pt/u;

  const FONT = / · font Georgia(?: \([^)]*\))?/u;

  const TITLE = /^\{\w+\} title /u;

  const CONTENT = /^\{\w+\} content /u;

  const NOTE = /^\{\w+\} text box .*Fly at dusk/u;

  describe("a placeholder's own look taken off its line gives its layout's back", () => {
    it("a size and a typeface in one save", async () => {
      const { exit, line } = await after(deck(), 2, CONTENT, (l) => less(FONT)(less(SIZE)(l)));
      expect(exit).toBe(0);
      expect(line).not.toMatch(SIZE);
      expect(line).not.toMatch(FONT);
    });

    it("a size its own list style gives too", async () => {
      const listed = partsRewritten(
        deck(),
        (d) => [d.slides[1]?.part].filter((p) => p !== undefined),
        (xml) =>
          xml.replaceAll("<a:lstStyle/>", '<a:lstStyle><a:lvl1pPr><a:defRPr sz="1500"/></a:lvl1pPr></a:lstStyle>'),
      );
      const { exit, file } = await after(listed, 2, CONTENT, less(SIZE));
      expect(exit).toBe(0);
      expect(deckPart(file, "/ppt/slides/slide2.xml").split("Tails go")[0]).not.toMatch(/name="Content 2"[^]*sz="1500"/u);
    });
  });

  describe("a text box, which no layout gives a size", () => {
    it("keeps its size, which the receipt says", async () => {
      const { exit, text, line } = await after(deck(), 3, NOTE, less(SIZE));
      expect(text).toMatch(/stays text 15 pt: a deleted size sets none/u);
      expect(exit).toBe(1);
      expect(line).toMatch(SIZE);
    });
  });

  it("takes the layout's own size typed on a title, whose line then states none", async () => {
    const given = Number(/its layout's (\d+) pt/u.exec((await after(deck(), 1, TITLE, less(SIZE))).text)?.[1]);
    const { exit, text, line } = await after(deck(), 1, TITLE, (l) => l.replace(SIZE, ` · text ${given} pt`));
    expect(text).toContain(`text set to ${given} pt, the size its layout gives it, so its line states none`);
    expect(exit).toBe(0);
    expect(line).not.toMatch(SIZE);
  });
});

describe("a new box beside a poster's line", () => {
  const poster = (text: string): GPiece => ({
    kind: "shape",
    name: "TextBox 7",
    textBox: true,
    box: box(1, 2, 10, 2),
    body: { paras: [{ runs: [{ text, size: 110, color: { rgb: "B03A2E" } }] }] },
  });

  /** Slide 3 of a deck whose first `n` slides have a poster line, with `line` added: the new words' size in points. */
  async function sizeOf(n: number, line: string): Promise<number> {
    const slides = ["1914", "1921", "1937"].map((year, i) => ({ layout: "Title Only" as const, pieces: [titleOf(`Quay ${i + 1}`), ...(i < n ? [poster(year)] : [])] }));
    const file = written("Quays.pptx", smallDeck("Quays", slides));
    await ao("open", file);
    const path = slidePath(file, 3);
    writeFileSync(path, readFileSync(path, "utf8").replace(/^notes/mu, `${line}\nnotes`));
    const saved = await ao("save", file);
    expect(saved.exit, saved.text).toBe(0);
    const run = /<a:rPr([^>]*)>(?:(?!<a:t>).)*<a:t>Built of oak/su.exec(deckPart(file, "ppt/slides/slide3.xml"))?.[1] ?? "";
    return Number(/sz="(\d+)"/u.exec(run)?.[1] ?? 1800) / 100;
  }

  it.each([
    ["three slides", 3],
  ])("a poster line's size on %s is not a new box's", async (_, n) => {
    expect(await sizeOf(n, "text box · x 0.92 y 6.10 w 6.00 h 0.40: Built of oak")).toBe(18);
  });

  it("a box as tall as the poster lines takes their size", async () => {
    expect(await sizeOf(3, "text box · x 0.92 y 4.20 w 11.00 h 2.10: Built of oak")).toBe(110);
  });
});
