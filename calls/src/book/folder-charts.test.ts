// The lines of charts.md: charts of each kind made and read back, one changed part by part, the look a new one takes, and what no chart draws.
import { expect, test } from "vitest";
import { partsOf } from "../testing/book.ts";
import { folderSaved, type FolderSaved } from "../testing/folder.ts";
import { made, rows, withPart, type Typed } from "../testing/sheets.ts";

const MONTHS = made({ Hires: [["Month", "Hours", "Fee", "Rate"], ...rows(2, 7, (r) => [`Week ${r}`, r * 3, { v: r * 10, s: { numFmt: "$#,##0" } }, r / 10]), ["All", { f: "SUM(B2:B7)", v: 81 }]] }, (s) => {
  s.chart = { title: "Hours", from: [6, 1], to: [12, 15], series: [{ name: "Hires!$B$1", cat: "Hires!$A$2:$A$7", val: "Hires!$B$2:$B$7" }], cache: [{ cat: ["Week 2"], val: [6] }], fill: "4472C4" };
});
const HOURS = 'chart 1: column "Hours" · at G2:L15 · categories Hires!A2:A7 · series Hires!B2:B7 named Hires!B1 · gridlines none';
const PLACE = "at G18:M32", LABELS = "categories A2:A7", FEES = "series C2:C7 named C1";
const FULL = `${PLACE} · categories Hires!A2:A7`, FULL_FEES = "series Hires!C2:C7 named Hires!C1";
const charts = (r: FolderSaved): string[] => r.lines("charts.md").slice(1);
const added = (line: string, file = MONTHS): Promise<FolderSaved> => folderSaved(file, { "charts.md": (l) => [...l, `chart: ${line}`] });
const chartXml = (file: Uint8Array, words: string): string => [...partsOf(file)].find(([name, x]) => /charts\/chart\d+\.xml$/u.test(name) && x.includes(`>${words}<`))?.[1] ?? "";

test("a chart of each kind is made by its line and reads back as it was asked, its axis in the format of its figures", async () => {
  const both = "series B2:B7 named B1", BOTH = "series Hires!B2:B7 named Hires!B1", none = "gridlines none";
  const cases: readonly (readonly [string, string])[] = [
    [`column "Fees" · ${PLACE} · ${LABELS} · ${FEES}`, `column "Fees" · ${FULL} · ${FULL_FEES} · values as $#,##0 · ${none}`],
    [`bar "Fees" · ${PLACE} · ${LABELS} · ${FEES} · first at bottom · data labels`, `bar "Fees" · ${FULL} · ${FULL_FEES} · data labels · values as $#,##0 · ${none} · first at bottom`],
    [`line "Both" · ${PLACE} · ${LABELS} · ${both}, colour C0504D · ${FEES}, on second axis · axes "Month" / "Hours" / "Dollars" · legend top · values as #,##0 · value axis 0 to 100 · labels low · alt "Both rise"`, `line "Both" · ${FULL} · ${BOTH}, colour C0504D · ${FULL_FEES}, on second axis · axes "Month" / "Hours" / "Dollars" · values as #,##0 · value axis 0 to 100 · ${none} · legend top · labels low · alt "Both rise"`],
    [`pie "Share" · ${PLACE} · ${LABELS} · ${both}`, `pie "Share" · ${FULL} · ${BOTH} · legend right`],
    [`scatter "Fee by hour" · ${PLACE} · categories B2:B7 · ${FEES}`, `scatter "Fee by hour" · ${PLACE} · categories Hires!B2:B7 · ${FULL_FEES} · values as $#,##0 · ${none}`],
    [`area "Stack" · ${PLACE} · ${LABELS} · ${both} · ${FEES} · stacked`, `area "Stack" · ${FULL} · ${BOTH} · ${FULL_FEES} · ${none} · legend bottom · stacked`],
    [`column "Mixed" · ${PLACE} · ${LABELS} · ${FEES} · series D2:D7 named D1, as line, on second axis`, `column "Mixed" · ${FULL} · ${FULL_FEES} · series Hires!D2:D7 named Hires!D1, as line, on second axis · values as $#,##0 · ${none} · legend bottom`],
  ];
  for (const [line, shown] of cases) expect(charts(await added(line))).toEqual([HOURS, `chart 2: ${shown}`]);
});

test("a chart of whole columns draws the list's rows without its heading and its total, and one with no place gets a free one", async () => {
  const [, line = ""] = charts(await added('column "Typed" · categories A:A · series B:B named B1'));
  expect(line).toContain("· categories Hires!A2:A7 · series Hires!B2:B7 named Hires!B1 ·");
  const [, top] = /at [A-Z]+(\d+):/u.exec(line) ?? [];
  expect(Number(top)).toBeGreaterThan(15);
});

test("one part of a chart's line changed changes that part, a bar stands up or lies down, and it goes with its line", async () => {
  const changed = (from: string, to: string): Promise<FolderSaved> => folderSaved(MONTHS, { "charts.md": (l) => l.map((x) => (x === HOURS ? x.replace(from, to) : x)) });
  const cases: readonly (readonly [string, string, string?])[] = [
    ['"Hours"', '"Hours rowed"'], ["G2:L15", "A20:F34"], ["B2:B7 named Hires!B1", "D2:D7 named Hires!D1"], ["named Hires!B1", "named Hires!B1 · series Hires!D2:D7 named Hires!D1"], [" · gridlines none", ""],
    [" · gridlines none", " · data labels · value axis 0 to 50 · gridlines none · legend bottom"], ["column", "bar", " · first at top"],
  ];
  for (const [from, to, more = ""] of cases) expect(charts(await changed(from, to))).toEqual([`${HOURS.replace(from, to)}${more}`]);
  expect(charts(await folderSaved(MONTHS, { "charts.md": (l) => l.filter((x) => x !== HOURS) }))).toEqual([]);
  const xml = chartXml((await changed('"Hours"', '"Hours rowed"')).file, "Hours rowed");
  expect(xml).toBe(chartXml(MONTHS, "Hours").replace(">Hours<", ">Hours rowed<"));
  const pie = await changed("column", "pie");
  expect([charts(pie), pie.not.length]).toEqual([[HOURS], 1]);
});

test("a chart of another kind, of no cells, of another sheet's or of words for figures is refused", async () => {
  const bad = [
    `doughnut "x" · ${PLACE} · ${LABELS} · ${FEES}`, `column "x" · ${PLACE} · ${LABELS} · ${FEES} · sparkly`, `column "x" · ${PLACE} · ${LABELS} · series Nope!B2:B9`, `scatter "x" · ${PLACE} · ${LABELS} · ${FEES}`,
    `pie "x" · ${PLACE} · ${LABELS} · ${FEES} · stacked`, `column "x" · ${PLACE}`, `column "x" · ${PLACE} · ${LABELS} · ${FEES} · first at top`,
  ];
  for (const line of bad) {
    const r = await added(line);
    expect([line, charts(r), r.not.length]).toEqual([line, [HOURS], 1]);
  }
});

test("a new chart takes the look of the one beside it, its title's, its colours and its lines, and only what that one states", async () => {
  const dressed = withPart(MONTHS, "/xl/charts/chart1.xml", (x) =>
    x.replaceAll("4472C4", "9E2A2B").replace("<a:p><a:r><a:t>", '<a:p><a:pPr><a:defRPr sz="1600" b="1"><a:solidFill><a:srgbClr val="1A1A1A"/></a:solidFill><a:latin typeface="Georgia"/></a:defRPr></a:pPr><a:r><a:t>').replace("<c:chart>", '<c:roundedCorners val="0"/><c:chart>').replaceAll("<c:crossAx ", '<c:majorTickMark val="out"/><c:minorTickMark val="none"/><c:tickLblPos val="nextTo"/><c:crossAx '),
  );
  const line = `column "Fees" · ${PLACE} · ${LABELS} · ${FEES} · series D2:D7 named D1`;
  const look = (xml: string): unknown[] => {
    const title = /<c:title>.*?<\/c:title>/su.exec(xml)?.[0] ?? "";
    return [/\bsz="(\d+)"/u.exec(title)?.[1], /\bb="(\d)"/u.exec(title)?.[1], /srgbClr val="(\w+)"/u.exec(title)?.[1], /typeface="([^"]*)"/u.exec(title)?.[1], [...xml.matchAll(/<c:majorTickMark val="(\w+)"/gu)].map((m) => m[1]).join(), xml.includes("<c:majorGridlines")];
  };
  const fills = (xml: string): (string | undefined)[] => [...xml.matchAll(/<c:ser>.*?<\/c:ser>/gsu)].map(([ser]) => /<c:spPr><a:solidFill><a:\w+ val="(\w+)"/u.exec(ser)?.[1]);
  const xml = chartXml((await added(line, dressed)).file, "Fees");
  expect([look(xml), fills(xml)[0], fills(xml)[1] === "9E2A2B"]).toEqual([["1600", "1", "1A1A1A", "Georgia", "out,out", false], "9E2A2B", false]);
  expect(look(chartXml((await added(line)).file, "Fees")).slice(0, 4)).toEqual([undefined, undefined, undefined, undefined]);
  const alone = await folderSaved(made({ Hires: [["Month", "Fee"], ["May", 4], ["June", 5]] }), { "charts.md": (l) => [...l.filter((x) => x !== "(no charts)"), "## Hires", 'chart: column "Fees" · at D2:J16 · categories A2:A3 · series B2:B3 named B1'] });
  expect(look(chartXml(alone.file, "Fees"))).toEqual(["1400", "0", "595959", undefined, "none,none", true]);
});

test("the axis of a chart over days is one of days in the cells' format, and hours of one day each keep a place of their own", async () => {
  const at = (v: number, numFmt: string): Typed => ({ v, s: { numFmt } });
  const file = made({ Log: [["Day", "Hour", "Boats"], ...rows(2, 5, (r) => [at(46480 + r, "d mmm"), at(46480 + r / 24, "yyyy-mm-dd hh:mm"), r])] });
  const drawn = async (from: string): Promise<string> => chartXml((await folderSaved(file, { "charts.md": (l) => [...l.filter((x) => x !== "(no charts)"), "## Log", `chart: column "Out" · at E2:K16 · categories ${from}2:${from}5 · series C2:C5 named C1`] })).file, "Out");
  const axis = (xml: string): unknown => [/<c:(catAx|dateAx)>/u.exec(xml)?.[1], /<c:(?:catAx|dateAx)>.*?<c:numFmt formatCode="([^"]*)"/su.exec(xml)?.[1], /<c:auto val="(\d)"/u.exec(xml)?.[1]];
  // With auto 1 Excel makes the axis one of days.
  expect([axis(await drawn("A")), axis(await drawn("B"))]).toEqual([["catAx", "d mmm", "1"], ["catAx", "yyyy-mm-dd hh:mm", "0"]]);
  // A chart that stands and gets hours for its days would have all its points on one day.
  const days = await folderSaved(file, { "charts.md": (l) => [...l.filter((x) => x !== "(no charts)"), "## Log", 'chart: column "Out" · at E2:K16 · categories A2:A5 · series C2:C5 named C1'] });
  const hours = await folderSaved(days.file, { "charts.md": (l) => l.map((x) => x.replace("Log!A2:A5", "Log!B2:B5")) });
  expect([hours.not, /<c:auto val="(\d)"/u.exec(chartXml(hours.file, "Out"))?.[1]]).toEqual([[], "0"]);
});

test("a chart is drawn over what the same save works out: a scatter whose x values are formulas typed with it", async () => {
  const r = await folderSaved(MONTHS, { "sheets/Hires.md": (l) => [...l, "F2:F7: =B2*2"], "charts.md": (l) => [...l, `chart: scatter "Fee by hour" · ${PLACE} · categories F2:F7 · ${FEES}`] });
  expect([r.not, r.result("F7"), charts(r).length]).toEqual([[], 42, 2]);
  const drawn = /<c:xVal>.*?<\/c:xVal>/su.exec(chartXml(r.file, "Fee by hour"))?.[0] ?? "";
  expect([...drawn.matchAll(/<c:v>([^<]*)</gu)].map((m) => Number(m[1]))).toEqual([12, 18, 24, 30, 36, 42]);
});
