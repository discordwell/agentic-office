// Each series of a chart keeps its own look and points when others are taken out, put in, renamed or rolled on by a
// month, and in a copy on another slide.
import { readFileSync, rmSync, writeFileSync } from "node:fs";
import { join } from "node:path";
import { cellText } from "@agentic-office/service/ao/xlsx";
import { DEFAULT_LIMITS, openPackage, packageParts, partBytes } from "@agentic-office/service/core";
import { afterEach, describe, expect, it } from "vitest";
import { cacheFormats, chartXmlOf, labelFormats, withChartXml } from "./testing/chart-xml.ts";
import { ao, edit, slidePath } from "./testing/deck-folder.ts";
import { removeCopies, written } from "./testing/files.ts";
import { partTexts } from "./testing/like-deck.ts";
import { newDeck } from "./testing/new-deck.ts";
import { modelOf } from "@agentic-office/service/folder/xlsx";

afterEach(removeCopies);

describe("series taken out, put in and renamed", () => {
  const PEAT = '  series "Peat": 4 · 7 · 9 · colour 7A1F2B';

  const SILT = '  series "Silt": 2 · 5 · 6 · colour accent5';

  const MARL = '  series "Marl": 3 · 1 · 8 · colour 1D6B45';

  const SHOW =
    '<c:showLegendKey val="0"/><c:showVal val="1"/><c:showCatName val="0"/><c:showSerName val="0"/><c:showPercent val="0"/><c:showBubbleSize val="0"/>';

  const LABELS = `<c:dLbls><c:dLbl><c:idx val="0"/><c:dLblPos val="inEnd"/>${SHOW}</c:dLbl>${SHOW}</c:dLbls>`;

  /**
   * A deck whose second slide has a chart of three series, each with a look no line shows: a point of its own colour
   * (0A0A01, 0A0A02, 0A0A03), a dash of its own on its outline, and its values written at its points, the first's above.
   */
  async function charted(): Promise<string> {
    const lines = ["content: chart column", "  categories: May · June · July", PEAT, SILT, MARL, "  alt: Depths"];
    const slide = ['# slide · layout "Title and Content"', "title: Depths by month", ...lines].join("\n");
    const { file: plain } = await newDeck(slide);
    const dashes = ["dash", "dot", "lgDash"];
    let k = 0;
    const looked = withChartXml(new Uint8Array(readFileSync(plain)), (xml) =>
      xml.replace(/<c:dLbls>.*?<\/c:dLbls>/gsu, "").replace(/(<c:ser>.*?<c:spPr>.*?)(<\/c:spPr>)(<c:invertIfNegative [^>]*>)?/gsu, (_, a: string, b: string, c = "") => {
        const ln = `<a:ln><a:prstDash val="${dashes[k++] ?? ""}"/></a:ln>`;
        const point = `<c:dPt><c:idx val="1"/><c:spPr><a:solidFill><a:srgbClr val="0A0A0${k}"/></a:solidFill></c:spPr></c:dPt>`;
        return `${a.replace(/<a:ln\b.*?<\/a:ln>/su, "")}${ln}${b}${String(c)}${point}${LABELS}`;
      }),
    );
    const file = written("Bog looked.pptx", looked);
    expect((await ao("open", file)).exit).toBe(0);
    return file;
  }

  /** The chart's series in the order the part holds them: name, colour, dash, second point's colour, values. */
  const sers = (file: string): string[] =>
    [...chartXmlOf(file).matchAll(/<c:ser>.*?<\/c:ser>/gsu)].map(([s], i) => {
      const one = (re: RegExp): string => re.exec(s)?.[1] ?? "-";
      expect(one(/<c:order val="(\d+)"/u)).toBe(String(i));
      const values = [...one(/<c:val>(.*?)<\/c:val>/su).matchAll(/<c:v>([^<]*)/gu)].map((m) => m[1]);
      const look = [/<c:spPr>.*?val="([^"]*)"/su, /<a:prstDash val="([^"]*)"/u, /<c:dPt>.*?Clr val="([^"]*)"/su];
      return [one(/<c:tx>.*?<c:v>([^<]*)/su), ...look.map(one), values.join(" ")].join(" · ");
    });

  const PEATS = "Peat · 7A1F2B · dash · 0A0A01 · 4 7 9";

  const SILTS = "Silt · accent5 · dot · 0A0A02 · 2 5 6";

  const MARLS = "Marl · 1D6B45 · lgDash · 0A0A03 · 3 1 8";

  /** The rows of the chart's own workbook. */
  function rows(file: string): string[] {
    const opened = openPackage(new Uint8Array(readFileSync(file)), DEFAULT_LIMITS, ["presentation"]);
    if (!opened.ok) throw new Error(opened.refusal.reason);
    const part = packageParts(opened.doc).find((p) => p.name.endsWith(".xlsx"))?.name;
    const bytes = part === undefined ? undefined : partBytes(opened.doc, part);
    if (bytes?.ok !== true) throw new Error("the chart has no workbook");
    const m = modelOf(bytes.bytes);
    if (typeof m === "string") throw new Error(m);
    return [1, 2, 3, 4].map((row) =>
      [1, 2, 3, 4, 5]
        .map((col) => m.model.sheets[0]?.cells.get(row, col))
        .map((c) => (c === undefined ? "" : cellText(c, m.model)))
        .join(" ")
        .trim(),
    );
  }

  /** The slide's series lines rewritten by `to`, then a save that writes all of it, and a second with nothing left. */
  async function saved(file: string, to: (lines: string[]) => string[], count = 3): Promise<string> {
    const path = slidePath(file, 2);
    const lines = readFileSync(path, "utf8").split("\n");
    const at = lines.findIndex((l) => l.startsWith("  series "));
    const had = lines.filter((l) => l.startsWith("  series "));
    expect(had).toHaveLength(count);
    lines.splice(at, had.length, ...to(had));
    writeFileSync(path, lines.join("\n"));
    const s = await ao("save", file);
    expect(s.exit, s.text).toBe(0);
    expect((await ao("save", file)).text).toMatch(/^Nothing to save/u);
    return s.text;
  }

  describe("a chart's series lines", () => {
    it("leave the others their colours, points and dashes when the first is deleted", async () => {
      const file = await charted();
      expect(sers(file)).toEqual([PEATS, SILTS, MARLS]);
      expect(await saved(file, (l) => l.slice(1))).toContain('series "Peat" removed');
      expect(sers(file)).toEqual([SILTS, MARLS]);
      expect(rows(file)).toEqual(["Silt Marl", "May 2 3", "June 5 1", "July 6 8"]);
    });

    it("put a new series where its line stands, and keep the look of one renamed beside it", async () => {
      const file = await charted();
      await saved(file, ([p = "", s = "", m = ""]) => [p, '  series "Loam": 5 · 5 · 5 · colour accent2', s, m]);
      const [first, loam, ...rest] = sers(file);
      expect([first, ...rest]).toEqual([PEATS, SILTS, MARLS]);
      expect(loam).toMatch(/^Loam · accent2 · .* · - · 5 5 5$/u);
      expect(rows(file)[0]).toBe("Peat Loam Silt Marl");
    });

    it("write the values of a new series too where every other writes its own, in the format the save sets", async () => {
      const file = await charted();
      const slide = slidePath(file, 2);
      const text = readFileSync(slide, "utf8").replace(/^ {2}number format: .*\n/mu, "");
      writeFileSync(slide, text.replace(/^ {2}alt: /mu, "  number format: 0.0\n$&"));
      await saved(file, (l) => [...l, '  series "Loam": 5 · 5 · 5']);
      const labels = [...chartXmlOf(file).matchAll(/<c:dLbls>.*?<\/c:dLbls>/gsu)].map((m) => m[0]);
      expect(labels).toHaveLength(4);
      expect(labels.map((l) => /formatCode="0\.0"/u.test(l))).toEqual([true, true, true, true]);
      expect(labels.map((l) => l.includes("<c:dLbl>"))).toEqual([true, true, true, false]);
    });

    const LOAMS = expect.stringMatching(/^Loam · .* · 5 5 5$/u) as string;

    it.each<[string, (lines: string[]) => string[], string[]]>([
      ["one is deleted", (l) => l.slice(1), [SILTS, MARLS]],
      ["they change places", ([p = "", s = "", m = ""]) => [m, p, s], [MARLS, PEATS, SILTS]],
      ["a value of one changes", ([p = "", ...rest]) => [p.replace("4 · 7 · 9", "4 · 7 · 8"), ...rest], [PEATS.replace("9", "8"), SILTS, MARLS]],
      ["one is put on", (l) => [...l, '  series "Loam": 5 · 5 · 5'], [PEATS, SILTS, MARLS, LOAMS]],
      ["they are drawn in another number format", (l) => l, [PEATS, SILTS, MARLS]],
    ])("keep every value of a chart that states no categories when %s", async (what, to, now) => {
      const file = written("Bog bare.pptx", withChartXml(new Uint8Array(readFileSync(await charted())), (xml) => xml.replace(/<c:cat>.*?<\/c:cat>/gsu, "")));
      await ao("open", file);
      if (what.endsWith("format")) edit(file, 2, /^ {2}number format: /u, () => "  number format: 0.0");
      await saved(file, to);
      expect(sers(file)).toEqual(now);
      expect(chartXmlOf(file)).not.toContain("<c:cat>");
      expect(rows(file).map((r) => r.replace(/^(?:May|June|July) /u, "").split(" ").length)).toEqual([1, 2, 3, 4].map(() => now.length));
    });

    const LEVELS =
      '<c:cat><c:multiLvlStrRef><c:f>Sheet1!$A$2:$A$4</c:f><c:multiLvlStrCache><c:ptCount val="3"/><c:lvl><c:pt idx="0"><c:v>May</c:v></c:pt><c:pt idx="1"><c:v>June</c:v></c:pt><c:pt idx="2"><c:v>July</c:v></c:pt></c:lvl><c:lvl><c:pt idx="0"><c:v>Wet</c:v></c:pt><c:pt idx="2"><c:v>Dry</c:v></c:pt></c:lvl></c:multiLvlStrCache></c:multiLvlStrRef></c:cat>';

    it.each<[string, (xml: string) => string]>([
      ["two are of one text", (xml) => xml.replaceAll("<c:v>June</c:v>", "<c:v>May</c:v>")],
      ["the first series states one too few", (xml) => xml.replace(/<c:ptCount val="3"\/>((?:(?!<\/c:cat>).)*)<c:pt idx="2"><c:v>July<\/c:v><\/c:pt>/su, '<c:ptCount val="2"/>$1')],
      ["they stand on two levels", (xml) => xml.replace(/<c:cat>.*?<\/c:cat>/gsu, LEVELS)],
    ])("leave each other series its own values, and the categories as they are, where %s", async (_, odd) => {
      const file = written("Bog odd.pptx", withChartXml(new Uint8Array(readFileSync(await charted())), odd));
      const cats = (): string[] => [...chartXmlOf(file).matchAll(/<c:cat>.*?<\/c:cat>/gsu)].map((m) => m[0]);
      const [, silt, marl] = cats();
      await ao("open", file);
      await saved(file, ([, s = "", m = ""]) => [m.replace("3 · 1 · 8", "3 · 2 · 8"), s, '  series "Loam": 5 · 5 · 5']);
      expect(sers(file)).toEqual([MARLS.replace("3 1 8", "3 2 8"), SILTS, LOAMS]);
      expect(cats().slice(0, 2)).toEqual([marl, silt]);
      expect(rows(file)).toEqual(["Marl Silt Loam", "May 3 2 5", "June 2 5 5", "July 8 6 5"]);
    });

    it.each<[string, (xml: string) => string, string]>([
      ["two have one name", (xml) => xml.replace("<c:v>Silt</c:v>", "<c:v>Peat</c:v>"), "Peat"],
      ["none has a name", (xml) => xml.replace(/<c:tx>.*?<\/c:tx>/gsu, ""), "-"],
    ])("write a changed value into its own series alone, and take out the one deleted, where %s", async (_, odd, name) => {
      const file = written("Bog alike.pptx", withChartXml(new Uint8Array(readFileSync(await charted())), odd));
      const [peat, silt, marl] = [PEATS, SILTS, MARLS].map((s, i) => (name === "-" || i === 1 ? s.replace(/^\w+/u, name) : s));
      await ao("open", file);
      await saved(file, ([p = "", ...rest]) => [p.replace("4 · 7 · 9", "4 · 7 · 8"), ...rest]);
      expect(sers(file)).toEqual([peat?.replace("4 7 9", "4 7 8"), silt, marl]);
      expect(rows(file).slice(1)).toEqual(["May 4 2 3", "June 7 5 1", "July 8 6 8"]);
      await saved(file, (l) => l.slice(1));
      expect(sers(file)).toEqual([silt, marl]);
      expect(rows(file).slice(1)).toEqual(["May 2 3", "June 5 1", "July 6 8"]);
    });

    it("colour the one of two series of one name whose line says so", async () => {
      const file = written("Bog alike.pptx", withChartXml(new Uint8Array(readFileSync(await charted())), (xml) => xml.replace("<c:v>Silt</c:v>", "<c:v>Peat</c:v>")));
      await ao("open", file);
      await saved(file, ([p = "", s = "", m = ""]) => [p, s.replace("accent5", "accent2"), m]);
      expect(sers(file)).toEqual([PEATS, SILTS.replace("Silt", "Peat").replace("accent5", "accent2"), MARLS]);
    });

    it("leave a point that is no number, and a cell that holds another number than its point, as they are", async () => {
      const odd = (xml: string): string => xml.replace("<c:v>5</c:v>", "<c:v>#N/A</c:v>").replace("<c:v>8</c:v>", "<c:v>88</c:v>");
      const file = written("Bog cells.pptx", withChartXml(new Uint8Array(readFileSync(await charted())), odd));
      const [silt, marl] = [SILTS.replace("2 5 6", "2 #N/A 6"), MARLS.replace("3 1 8", "3 1 88")];
      await ao("open", file);
      await saved(file, ([p = "", ...rest]) => [p.replace("4 · 7 · 9", "4 · 7 · 8"), ...rest]);
      expect(sers(file)).toEqual([PEATS.replace("4 7 9", "4 7 8"), silt, marl]);
      expect(rows(file).slice(1)).toEqual(["May 4 2 3", "June 7 5 1", "July 8 6 8"]);
      await saved(file, (l) => l.slice(1));
      expect(sers(file)).toEqual([silt, marl]);
      expect(rows(file).slice(1)).toEqual(["May 2 3", "June 5 1", "July 6 8"]);
    });

    it("write each series to its own column of the workbook, over none that the chart does not read", async () => {
      // The chart reads columns B and D: Silt, in column C, is none of its series.
      const file = written("Bog apart.pptx", withChartXml(new Uint8Array(readFileSync(await charted())), (xml) => xml.replace(/<c:ser>(?:(?!<\/c:ser>).)*Silt.*?<\/c:ser>/su, "")));
      await ao("open", file);
      const series = (to: (lines: string[]) => string[]): Promise<string> => saved(file, to, 2);
      await series(([p = "", m = ""]) => [p.replace("4 · 7 · 9", "4 · 7 · 8"), m]);
      expect(rows(file)).toEqual(["Peat Silt Marl", "May 4 2 3", "June 7 5 1", "July 8 6 8"]);
      await series(([p = "", m = ""]) => [m, p, '  series "Loam": 5 · 5 · 5']);
      expect(rows(file)).toEqual(["Marl Silt Peat Loam", "May 3 2 4 5", "June 1 5 7 5", "July 8 6 8 5"]);
      expect(sers(file)).toEqual([MARLS, PEATS.replace("4 7 9", "4 7 8"), LOAMS]);
    });
  });
});

describe("a series put on", () => {
  /** A chart of the first series on a slide of a new deck, given the second by the next save. */
  async function putOn(first: string, second: string) {
    const file = written("Jars.pptx", new Uint8Array());
    rmSync(file);
    await ao("new", file);
    const chart = ["chart column · x 0.90 y 1.90 w 7.00 h 4.20", "  title: Jars", "  categories: Q1 | Q2 | Q3", `  series "Oars": ${first}`];
    writeFileSync(join(`${file}.ao`, "slides/01a.md"), ['# slide · layout "Title Only"', "title: Jars", ...chart, ""].join("\n"));
    expect((await ao("save", file)).exit).toBe(0);
    edit(file, 2, /^ {2}series "Oars"/u, (l) => `${l}\n  series "Jars": ${second}`);
    const { exit, text } = await ao("save", file);
    expect(exit, text).toBe(0);
    const lines = [...readFileSync(slidePath(file, 2), "utf8").matchAll(/^ {2}series "[^"]*": (.*?) · colour .*$/gmu)];
    const xml = chartXmlOf(file);
    return { drawn: lines.map((m) => m[1]), said: text.includes("otherwise than written"), values: cacheFormats(xml), labels: labelFormats(xml) };
  }

  it.each([
    ["12 | 14 | 11", "40% | 35% | 25%", ["#,##0", "0%"]],
    ["12 | 14 | 11", "40.5% | 35.0% | 24.5%", ["#,##0", "0.0%"]],
  ])("%s, then %s", async (first, second, codes) => {
    expect(await putOn(first, second)).toEqual({
      drawn: [first, second].map((v) => v.replaceAll(" | ", " · ")),
      said: false,
      values: codes,
      labels: codes.map((c) => `${c}|0`),
    });
  });
});

describe("a chart rolled on by a month", () => {
  const MONTHS: Readonly<Record<string, readonly [values: string, colour: string]>> = {
    April: ["10 · 20", "C9C2B5"],
    May: ["11 · 21", "8A7F6D"],
    June: ["12 · 22", "233D4D"],
  };

  const line = (name: string, colour: string | null, values = MONTHS[name]?.[0] ?? ""): string =>
    `  series "${name}": ${values}${colour === null ? "" : ` · colour ${colour}`}`;

  /** A deck whose chart draws `names`, each with a dash of its own on its outline, and the last alone with its values. */
  async function charted(names: readonly string[], values: Readonly<Record<string, string>> = {}, format = ""): Promise<string> {
    const series = names.map((n) => line(n, MONTHS[n]?.[1] ?? null, values[n]));
    const slide = ['# slide · layout "Title and Content"', "title: Jars by quay", "content: chart column", "  categories: Goole · Leith", ...series, ...(format === "" ? [] : [`  number format: ${format}`]), "  alt: Jars"];
    const { file: plain } = await newDeck(slide.join("\n"));
    let k = 0;
    const looked = withChartXml(new Uint8Array(readFileSync(plain)), (xml) =>
      xml.replace(/<c:ser>.*?<\/c:ser>/gsu, (ser) => {
        k++;
        const dashed = ser.replace(/(<c:spPr>.*?)(<a:ln\b.*?<\/a:ln>)?(<\/c:spPr>)/su, (_, a: string, _ln, b: string) => `${a}<a:ln><a:prstDash val="${["dash", "dot", "lgDash"][k - 1] ?? ""}"/></a:ln>${b}`);
        return k === names.length ? dashed : dashed.replace(/<c:dLbls>.*?<\/c:dLbls>/su, "");
      }),
    );
    const file = written("Jars looked.pptx", looked);
    expect((await ao("open", file)).exit).toBe(0);
    return file;
  }

  /** The chart's series in the order it draws them: name, colour, dash, whether its values are written, values. */
  const drawn = (file: string): string[] =>
    [...chartXmlOf(file).matchAll(/<c:ser>.*?<\/c:ser>/gsu)].map(([s]) => {
      const one = (re: RegExp): string => re.exec(s)?.[1] ?? "-";
      const values = [...one(/<c:val>(.*?)<\/c:val>/su).matchAll(/<c:v>([^<]*)/gu)].map((m) => m[1]).join(" ");
      const labelled = /<c:showVal val="1"\/>/u.test(s) ? "labelled" : "plain";
      return [one(/<c:tx>.*?<c:v>([^<]*)/su), one(/<c:spPr>.*?val="([^"]*)"/su), one(/<a:prstDash val="([^"]*)"/u), labelled, values].join(" · ");
    });

  /** The chart's series lines as `lines`, saved; a second save finds nothing left. */
  async function saved(file: string, lines: readonly string[]): Promise<string> {
    const path = slidePath(file, 2);
    const text = readFileSync(path, "utf8").split("\n");
    const at = text.findIndex((l) => l.startsWith("  series "));
    const had = text.filter((l) => l.startsWith("  series ")).length;
    text.splice(at, had, ...lines);
    writeFileSync(path, text.join("\n"));
    const s = await ao("save", file);
    expect(s.exit, s.text).toBe(0);
    expect((await ao("save", file)).text).toMatch(/^Nothing to save/u);
    return s.text;
  }

  const NAMES = "the look of each series that stays goes with its name";

  describe("a deck chart whose series names all move on", () => {
    it("does so where the lines that stay were moved up whole and the new one names no colour, and says so", async () => {
      const file = await charted(["April", "May"]);
      const said = await saved(file, [line("May", "8A7F6D"), line("June", null)]);
      expect(drawn(file)).toEqual(["May · C9C2B5 · dash · plain · 11 21", "June · 8A7F6D · dot · labelled · 12 22"]);
      expect(said).toMatch(/"May" is drawn in C9C2B5, its place's colour, and not in the 8A7F6D that came with its line/u);
    });
  });

  describe("a deck chart whose other series stay", () => {
    it("does so when one in the middle is taken out and another added, the first at its place", async () => {
      const file = await charted(["April", "May", "June"]);
      const said = await saved(file, [line("April", "C9C2B5"), line("June", "233D4D"), line("July", "1D6B45", "13 · 23")]);
      expect(drawn(file).slice(0, 2)).toEqual(["April · C9C2B5 · dash · plain · 10 20", "June · 233D4D · lgDash · labelled · 12 22"]);
      expect(said).toContain(NAMES);
    });
  });
});

describe("a chart on another slide", () => {
  /** A deck whose slide 2 holds a chart with round corners, which no line of the folder shows, and slide 3 a title alone. */
  async function plots(): Promise<string> {
    const file = written("Plots.pptx", new Uint8Array());
    rmSync(file);
    await ao("new", file);
    const chart = ["chart column · x 0.60 y 1.85 w 6.00 h 3.00", "  title: Leeks by bed", "  categories: Hedge · Wall", '  series "Leeks": 41 · 16', "  alt: Leeks by bed"];
    const slides = { "01a.md": ["title: Leek rows", ...chart], "01b.md": ["title: Bean rows"] };
    for (const [f, lines] of Object.entries(slides))
      writeFileSync(join(`${file}.ao`, "slides", f), `${['# slide · layout "Title Only"', ...lines].join("\n")}\n`);
    const s = await ao("save", file);
    expect(s.exit, s.text).toBe(0);
    await ao("close", file);
    const round = (xml: string): string => xml.replace(/<c:roundedCorners [^>]*>/u, "").replace("<c:chart>", '<c:roundedCorners val="1"/><c:chart>');
    writeFileSync(file, withChartXml(readFileSync(file), round));
    expect((await ao("open", file)).exit).toBe(0);
    return file;
  }

  /** Slide 2's chart's lines, taken out of its file where `gone`, `as` they are to read. */
  function chartOf(file: string, gone: boolean, as: (line: string) => string): string[] {
    const from = slidePath(file, 2);
    const all = readFileSync(from, "utf8").split("\n");
    const at = all.findIndex((l) => /^\{\w+\} chart, /u.test(l));
    const end = all.findIndex((l, i) => i > at && !l.startsWith("  "));
    if (gone) writeFileSync(from, [...all.slice(0, at), ...all.slice(end)].join("\n"));
    return all.slice(at, end).filter((l) => !/^\s*⚑/u.test(l)).map(as);
  }

  /** The lines on slide 3, or on a new slide after it. */
  function put(file: string, on: "standing" | "new", lines: readonly string[]): number {
    const to = slidePath(file, 3);
    if (on === "standing") writeFileSync(to, readFileSync(to, "utf8").replace(/^notes \{/mu, () => `${lines.join("\n")}\nnotes {`));
    else writeFileSync(join(`${file}.ao`, "slides", "03a.md"), ['# slide · layout "Title Only"', "title: Again", ...lines, ""].join("\n"));
    return on === "standing" ? 3 : 4;
  }

  /** A slide's charts: each one's part, its text, and whether its workbook is there. */
  function chartsOn(file: string, slide: number): { part: string; xml: string; book: boolean }[] {
    const parts = partTexts(file);
    const target = (rels: string, folder: string): string[] =>
      [...(parts.get(rels) ?? "").matchAll(/Target="\.\.\/([^"]+)"/gu)].flatMap(([, t]) => (t?.startsWith(folder) === true ? [t.slice(folder.length)] : []));
    return target(`/ppt/slides/_rels/slide${slide}.xml.rels`, "charts/").map((name) => ({
      part: name,
      xml: parts.get(`/ppt/charts/${name}`) ?? "",
      book: target(`/ppt/charts/_rels/${name}.rels`, "embeddings/").some((b) => parts.has(`/ppt/embeddings/${b}`)),
    }));
  }

  const bare = (l: string): string => l.replace(/\{\w+\} ?/gu, "");

  it("copies a chart whose lines stand twice on its own slide, in parts of its own", async () => {
    const file = await plots();
    const [was] = chartsOn(file, 2);
    const lines = chartOf(file, false, (l) => l.replace(" x 0.60 ", " x 6.80 "));
    const own = slidePath(file, 2);
    writeFileSync(own, readFileSync(own, "utf8").replace(/^notes \{/mu, () => `${lines.join("\n")}\nnotes {`));
    const s = await ao("save", file);
    expect(s.exit, s.text).toBe(0);
    const now = chartsOn(file, 2);
    expect(new Set(now.map((c) => c.part)).size).toBe(2);
    expect(now.map((c) => c.xml)).toEqual([was?.xml, was?.xml]);
    expect((await ao("save", file)).text).toMatch(/^Nothing to/u);
  });

  it("writes what the copy's lines change to the copy alone", async () => {
    const file = await plots();
    const [was] = chartsOn(file, 2);
    const n = put(file, "standing", chartOf(file, false, (l) => l.replace("Hedge · Wall", "Hedge · Pond").replace("41 · 16", "41 · 23")));
    const s = await ao("save", file);
    expect(s.exit, s.text).toBe(0);
    expect(chartsOn(file, 2)).toEqual([was]);
    const [copy] = chartsOn(file, n);
    expect(copy?.xml).toMatch(/<c:v>Pond<\/c:v>/u);
    expect(copy?.xml).toMatch(/<c:v>23<\/c:v>/u);
    expect(copy?.xml).toContain('<c:roundedCorners val="1"/>');
  });

  it("makes a new chart of lines with other numbers and names, typed as the folder shows a chart", async () => {
    const file = await plots();
    const lines = chartOf(file, false, (l) => bare(l).replace("Hedge · Wall", "May · June").replace(/"Leeks"/u, '"Beans"').replace("41 · 16", "7 · 9").replace(/Leeks by bed/gu, "Beans by month")).filter((l) => /^chart|title:|categories|series|alt/u.test(l));
    const n = put(file, "new", lines);
    const s = await ao("save", file);
    expect(s.exit, s.text).toBe(0);
    const [made] = chartsOn(file, n);
    expect(made?.xml).toMatch(/<c:v>Beans<\/c:v>/u);
    expect(s.text).toMatch(/: a column chart added$/mu);
    expect(s.text).not.toContain("a copy of");
  });
});
