// ao check on the charts of a workbook that something else than ao wrote: one that draws nothing, one drawn over cells, a
// text box or another chart, one whose axes and legend Excel draws otherwise than meant; and silence where a person sees
// nothing wrong, or where the chart was so before.
import { afterEach, describe, expect, it } from "vitest";
import { writeXlsx, XSheet, type XCell } from "@agentic-office/bench/generator/xlsx";
import { runAo } from "./cli.ts";
import { storedPoints, withChartXml, withPart } from "./testing/chart-xml.ts";
import { copied, removeCopies, written } from "./testing/files.ts";

afterEach(removeCopies);

type Edit = (bytes: Uint8Array) => Uint8Array;
interface Jars {
  /** What stands in the column of jars, by row from 2. */
  readonly sold?: readonly (XCell | null)[];
  readonly at?: readonly [readonly [number, number], readonly [number, number]];
  readonly values?: string;
  readonly more?: (s: XSheet) => void;
  readonly edits?: readonly Edit[];
}

/** Sheet "Jars": what a stall sold of three jams, with a chart of it from E1. */
function jars({ sold = [{ v: 14 }, { v: 9 }, { v: 21 }], at = [[4, 0], [11, 14]], values = "Jars!$B$2:$B$4", more, edits = [] }: Jars = {}): string {
  const s = new XSheet("Jars");
  s.cols.push({ min: 1, max: 4, width: 14 });
  s.line(1, 1, [{ v: "Jam" }, { v: "Sold" }]);
  ["Damson", "Quince", "Medlar"].forEach((v, i) => s.line(i + 2, 1, [{ v }, sold[i] ?? null]));
  more?.(s);
  s.chart = { title: "Jars sold", from: [...at[0]], to: [...at[1]], series: [{ name: "Jars!$B$1", cat: "Jars!$A$2:$A$4", val: values }], cache: [{ cat: ["Damson", "Quince", "Medlar"], val: [14, 9, 21] }] };
  return written("Jars.xlsx", edits.reduce((b, edit) => edit(b), writeXlsx({ title: "Jars", sheets: [s], names: [], date1904: false })));
}

/** The lines on charts, of a check alone or against the workbook as it was. */
async function said(now: string, old: string | null = null): Promise<string[]> {
  const { text } = await runAo(["check", now, ...(old === null ? [] : ["--against", old])], { PATH: "" });
  return text.split("\n").filter((l) => /^- .*\bcharts? /u.test(l));
}

const CHART = '- sheet "Jars", chart 1 "Jars sold": ';
/** The chart's frame as openpyxl anchors it: at one cell, with a size of its own, `w` and `h` in points. */
const sized = (w: number, h: number): Edit => (b) =>
  withPart(b, "/xl/drawings/drawing1.xml", (x) =>
    x.replaceAll("twoCellAnchor", "oneCellAnchor").replace(/<xdr:to>.*?<\/xdr:to>/su, `<xdr:ext cx="${w * 12_700}" cy="${h * 12_700}"/>`).replace(/ editAs="\w+"/u, ""),
  );
const program = (application: string, version: string): Edit => (b) =>
  withPart(b, "/docProps/app.xml", (x) => x.replace(/<Application>.*?<\/Application>/u, `<Application>${application}</Application><AppVersion>${version}</AppVersion>`));
/** The chart with no figure stored in its part, as openpyxl writes it. */
const unstored: Edit = (b) => withChartXml(b, (x) => x.replace(/<c:(num|str)Cache>.*?<\/c:\1Cache>/gsu, ""));
/** The chart with nothing said of whether its axes are shown and its title lies over the plot. */
const unsaid: Edit = (b) => withChartXml(b, (x) => x.replace(/<c:delete val="0"\/>/gu, "").replace(/<c:overlay val="0"\/>/gu, ""));

describe("ao check of a workbook's chart that draws nothing", () => {
  it("names the cells it reads as gone, empty, words or hidden", async () => {
    expect(await said(jars({ values: "Stall!$B$2:$B$4" }))).toEqual([`${CHART}it draws nothing: Stall!B2:B4 is no longer there. Point it at the cells that hold its figures.`]);
    expect(await said(jars({ values: "Jars!#REF!" }))).toEqual([`${CHART}it draws nothing: Jars!#REF! is no longer there. Point it at the cells that hold its figures.`]);
    expect(await said(jars({ values: "Jars!$C$2:$C$4" }))).toEqual([`${CHART}it draws nothing: Jars!C2:C4 is empty. Point it at the cells that hold its figures.`]);
    expect(await said(jars({ values: "Jars!$A$2:$A$4" }))).toEqual([`${CHART}it draws nothing: Jars!A2:A4 holds words, not numbers ("Damson"). Point it at the cells that hold its figures.`]);
    expect(await said(jars({ sold: [{ v: "14 jars" }, { v: "9 jars" }, { v: "21 jars" }] }))).toEqual([
      `${CHART}it draws nothing: Jars!B2:B4 holds words, not numbers ("14 jars"). Store them as numbers, the unit in the heading or the number format.`,
    ]);
    const hidden = jars({ more: (s) => s.cols.splice(0, 1, { min: 1, max: 1, width: 14 }, { min: 2, max: 2, width: 14, hidden: true }) });
    expect(await said(hidden)).toEqual([`${CHART}it draws nothing: Jars!B2:B4 stands in hidden rows or columns, which a chart leaves out. Show them, or keep those figures on a sheet that is hidden whole.`]);
  });

  it("tells a chart whose title is empty by where it stands", async () => {
    const untitled: Edit = (b) => withChartXml(b, (x) => x.replace("<a:t>Jars sold</a:t>", "<a:t></a:t>"));
    expect(await said(jars({ values: "Stall!$B$2:$B$4", edits: [untitled] }))).toEqual([expect.stringMatching(/^- sheet "Jars", chart 1 at [A-Z]+\d+: it draws nothing/u)]);
  });

  it("is silent where a figure is there or may come: some cells empty, a formula with no value stored, a name", async () => {
    expect(await said(jars({ sold: [{ v: 14 }, null, { v: "none" }], edits: [unstored] }))).toEqual([]);
    expect(await said(jars({ sold: [{ f: "7+7" }, { f: "3*3" }, { f: "20+1" }] }))).toEqual([]);
    expect(await said(jars({ values: "Jars.xlsx!Sold" }))).toEqual([]);
  });

  it("is silent where it drew nothing before", async () => {
    const empty = { values: "Jars!$C$2:$C$4" };
    expect(await said(jars({ ...empty, more: (s) => s.put(6, 1, { v: "Counted on Sunday" }) }), jars(empty))).toEqual([]);
    expect(await said(jars(empty), jars())).toHaveLength(1);
  });
});

describe("ao check of a workbook's chart drawn over something", () => {
  it("counts the cells under a frame that has one corner and a size, and names a free place", async () => {
    const over = jars({ at: [[0, 1], [5, 9]], edits: [sized(300, 150)], more: (s) => s.put(7, 2, { f: "SUM(B2:B4)" }) });
    expect(await said(over)).toEqual([`${CHART}it is drawn over 7 filled cells in A2:B7, its own figures among them. Move it clear of them: at D2 nothing stands.`]);
  });

  it("is silent of a frame whose edge touches a filled cell, and of one that lay so before", async () => {
    expect(await said(jars({ at: [[2, 0], [9, 14]], edits: [sized(300, 150)] }))).toEqual([]);
    const over = { at: [[0, 1], [5, 9]], edits: [sized(300, 150)] } as const;
    expect(await said(jars({ ...over, more: (s) => s.put(20, 1, { v: "Counted on Sunday" }) }), jars(over))).toEqual([]);
  });

  it("names cells filled under a chart that stood clear of them", async () => {
    const rows = (s: XSheet): void => ["Sloe", "Rowanberry"].forEach((v, i) => s.line(i + 7, 1, [{ v }, { v: 5 + i }]));
    const under = { at: [[0, 6], [5, 16]] } as const;
    expect(await said(jars({ ...under, more: rows }), jars(under))).toEqual([`${CHART}it is drawn over 4 filled cells in A7:B8. Move it clear of them: at A10 nothing stands.`]);
  });

  it("names a place under all else where a long text would run on under it beside the cells, and says nothing of it there", async () => {
    const more = (s: XSheet): void => s.put(7, 1, { v: "The jars that were given away on Sunday are not counted in any of these figures, nor those kept for the show." });
    expect(await said(jars({ at: [[0, 6], [3, 16]], more }))).toEqual([`${CHART}it is drawn over 1 filled cell in A7. Move it clear of them: at A9 nothing stands.`]);
    expect(await said(jars({ at: [[0, 8], [3, 18]], more }))).toEqual([]);
  });

  it("names a text that runs on under it, and none that ends before it, is wrapped or did so before", async () => {
    const LONG = "The jars that were given away on Sunday are not counted in these figures.";
    const note = (v: string, row = 6, wrap = false) => (s: XSheet): void => s.put(row, 1, { v, ...(wrap ? { s: { wrap: true } } : {}) });
    const under = (cells: string, them: string): string => `${CHART}the ${cells} on under it. Wrap ${them} in the cells left of the chart, merged and with the row high enough, or move the chart clear of ${them}.`;
    const now = jars({ more: note(LONG) });
    expect(await said(now)).toEqual([under('text in A6 ("The jars that were given away on Sunday are not…") runs', "it")]);
    expect(await said(now, jars())).toHaveLength(1);
    expect(await said(jars({ more: (s) => [6, 8].forEach((row) => note(LONG, row)(s)) }))).toEqual([under("texts in A6 and A8 run", "them")]);
    expect(await said(jars({ more: note("The jars that were given away are not counted.") }))).toEqual([]);
    expect(await said(jars({ more: note(LONG, 17) }))).toEqual([]);
    expect(await said(jars({ more: note(LONG, 6, true) }))).toEqual([]);
    expect(await said(jars({ more: (s) => [note(LONG), note("Counted on Sunday", 20)].forEach((put) => put(s)) }), now)).toEqual([]);
  });

  it("names a text box it hides, and not one that lies on it", async () => {
    const box = '<xdr:twoCellAnchor><xdr:from><xdr:col>5</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>2</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:from><xdr:to><xdr:col>8</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>5</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:to><xdr:sp macro="" textlink=""><xdr:nvSpPr><xdr:cNvPr id="9" name="Note"/><xdr:cNvSpPr txBox="1"/></xdr:nvSpPr><xdr:spPr><a:prstGeom prst="rect"><a:avLst/></a:prstGeom></xdr:spPr><xdr:txBody><a:bodyPr/><a:p><a:r><a:t>Sold at the gate</a:t></a:r></a:p></xdr:txBody></xdr:sp><xdr:clientData/></xdr:twoCellAnchor>';
    const put = (first: boolean): Edit => (b) => withPart(b, "/xl/drawings/drawing1.xml", (x) => (first ? x.replace(/<xdr:twoCellAnchor/u, `${box}<xdr:twoCellAnchor`) : x.replace("</xdr:wsDr>", `${box}</xdr:wsDr>`)));
    expect(await said(jars({ edits: [put(true)] }))).toEqual([`${CHART}it is drawn over the text box "Sold at the gate". Move it clear of them: at J1 nothing stands.`]);
    expect(await said(jars({ edits: [put(false)] }))).toEqual([]);
  });
});

describe("ao check of a workbook's chart that leaves its axes unsaid", () => {
  const SEEN = "Excel draws it with no axes, so nobody can read its scale or what each mark stands for, and lays its title over the plot.";
  const SET = "Set `delete = False` on its x_axis and its y_axis and `overlay = False` on its title, which the file leaves unsaid";

  it("says how Excel draws it where the file is openpyxl's", async () => {
    expect(await said(jars({ edits: [unsaid, program("Microsoft Excel Compatible / Openpyxl 3.1.5", "3.1")] }))).toEqual([
      `${CHART}${SEEN} ${SET}. In the saved file set them on the chart in \`ws._charts\` and leave it there: \`add_chart\` once more makes it 15 by 7.5 cm.`,
    ]);
  });

  it("does not speak of the size where the chart has the one openpyxl gives", async () => {
    const own = [sized(425.2, 212.6), unsaid, program("compatible / openpyxl 3.1.5", "3.1")];
    expect(await said(jars({ at: [[0, 5], [5, 9]], edits: own }))).toEqual([`${CHART}${SEEN} ${SET}.`]);
  });

  it("is silent of another program's file, of one that says no program, and where the axes are said", async () => {
    expect(await said(jars({ edits: [unsaid, program("Microsoft Excel", "12.0000")] }))).toEqual([]);
    expect(await said(jars({ edits: [unsaid, program("Microsoft Excel", "16.0300")] }))).toEqual([]);
    expect(await said(jars({ edits: [unsaid] }))).toEqual([]);
    expect(await said(jars({ edits: [program("Microsoft Excel Compatible / Openpyxl 3.1.5", "3.1")] }))).toEqual([]);
  });
});

describe("ao check of a workbook's chart whose stored figures are old", () => {
  const OLD = `${CHART}it stores 9 for "Quince" where B3 holds 12: Excel draws the cells, a preview or a phone what is stored. Run ao check on it with --values, which stores what the cells hold.`;

  it("names the first figure that differs, and says nothing where none is stored or a formula has no value", async () => {
    expect(await said(jars({ sold: [{ v: 14 }, { v: 12 }, { v: 21 }] }), jars())).toEqual([OLD]);
    expect(await said(jars({ sold: [{ v: 14 }, { f: "6+6" }, { v: 21 }] }), jars())).toEqual([]);
    expect(await said(jars({ sold: [{ v: 14 }, { v: 12 }, { v: 21 }], edits: [unstored] }), jars())).toEqual([]);
  });

  it("names the point by what its cell shows, where the chart stores a date as a bare number", async () => {
    const more = (s: XSheet): void => void s.line(3, 1, [{ v: 46_113, s: { numFmt: "mmm yyyy" } }, { v: 12 }]);
    const bare: Edit = (b) => withChartXml(b, (x) => x.replace("<c:v>Quince</c:v>", "<c:v>46113</c:v>"));
    expect(await said(jars({ more, edits: [bare] }), jars())).toEqual([OLD.replace("Quince", "Apr 2026")]);
  });

  it("stores them with --values, whether or not a formula is stored too", async () => {
    const [now, old] = [jars({ sold: [{ v: 14 }, { v: 12 }, { v: 21 }] }), jars()];
    const { text } = await runAo(["check", now, "--against", old, "--values"], { PATH: "" });
    expect(text).toMatch(/^Stored the figures a chart draws\./u);
    expect(storedPoints(now, "Jars")).toEqual([["Damson", "Quince", "Medlar"], ["14", "12", "21"]]);
    expect(await said(now, old)).toEqual([]);
    const summed = jars({ sold: [{ v: 14 }, { f: "6+6" }, { v: 21 }] });
    const both = await runAo(["check", summed, "--against", old, "--values"], { PATH: "" });
    expect(both.text).toMatch(/^Stored the value of 1 formula and the figures a chart draws/u);
    expect(storedPoints(summed, "Jars")[1]).toEqual(["14", "12", "21"]);
  });
});

describe("ao check of a workbook's chart that reads its table one row off", () => {
  const labels = (from: string): Edit => (b) => withChartXml(b, (x) => x.replace("$A$2:$A$4", from));
  const [TOP, ALL] = ["$A$1:$A$4", "Jars!$B$1:$B$4"];

  it("names labels that begin at the heading, or values that do, with whose value stands under whose name", async () => {
    expect(await said(jars({ edits: [unstored, labels(TOP)] }))).toEqual([
      `${CHART}its labels stand one place off its values: the value of "Damson" (B2) stands under "Jam". Read its labels from A2:A4, without the heading.`,
    ]);
    expect(await said(jars({ values: ALL, edits: [unstored] }))).toEqual([
      `${CHART}its labels stand one place off its values: the value of "Damson" (B2) stands under "Quince". Read its values from B2:B4, without the heading.`,
    ]);
  });

  it("names a heading taken for the first value", async () => {
    expect(await said(jars({ values: ALL, edits: [unstored, labels(TOP)] }))).toEqual([
      `${CHART}it takes the heading "Sold" (B1) for its first value, a place with nothing in it. Read its values from B2:B4 and its labels from A2:A4.`,
    ]);
  });

  it("names a first figure taken for the series' name, but not where the headings are figures or stand in two rows", async () => {
    const byFigure: Edit = (b) => withChartXml(b, (x) => x.replace("Jars!$B$1<", "Jars!$B$2<"));
    const [now, FROM] = [{ values: "Jars!$B$3:$B$4" }, labels("$A$3:$A$4")];
    expect(await said(jars({ ...now, edits: [unstored, byFigure, FROM] }))).toEqual([
      `${CHART}it takes the figure 14 (B2) for its series' name and does not draw it. Name the series by B1, and read its values from B2:B4 and its labels from A2:A4.`,
    ]);
    const twoRows = (s: XSheet): void => s.put(1, 1, { v: "" });
    expect(await said(jars({ ...now, more: twoRows, edits: [unstored, byFigure, FROM] }))).toEqual([]);
  });

  it("is silent where the first cell is a figure that is missing, and where words stand among the figures", async () => {
    expect(await said(jars({ sold: [{ v: "none left" }, { v: 9 }, { v: 21 }], edits: [unstored] }))).toEqual([]);
    expect(await said(jars({ sold: [{ v: 14 }, { v: "none left" }, { v: 21 }], values: ALL, edits: [unstored, labels(TOP)] }))).toEqual([]);
  });
});

it("ao check names the names along an axis of a workbook's chart that print on bars below zero", async () => {
  const sold = [{ v: 14 }, { v: -9 }, { v: 21 }];
  const low: Edit = (b) => withChartXml(b, (x) => x.replace(/(<c:catAx>.*?)(<c:crossAx )/su, '$1<c:tickLblPos val="low"/>$2'));
  expect(await said(jars({ sold, edits: [unstored] }), jars())).toEqual([
    `${CHART}the name "Quince" along its axis prints on its bar, which goes below zero. Put the axis's names at the low end of the scale (openpyxl: \`chart.x_axis.tickLblPos = "low"\`).`,
  ]);
  expect(await said(jars({ sold, edits: [unstored, low] }))).toEqual([]);
});

describe("ao check of a workbook's chart whose scale was given its ends", () => {
  /** The value axis of its chart, which begins and ends where it is told. */
  const scale = (ends: string): Edit => (b) => withChartXml(b, (x) => x.replace(/(<c:valAx>.*?)<\/c:scaling>/su, `$1${ends}</c:scaling>`));
  const [TO_20, TO_25, FROM_10] = ['<c:max val="20"/>', '<c:max val="25"/>', '<c:min val="10"/>'];

  it("names the figure that a table's new row or value sends past its end, and not one it holds", async () => {
    const old = jars({ edits: [scale(TO_25)] });
    expect(await said(old)).toEqual([]);
    expect(await said(jars({ sold: [{ v: 14 }, { v: 9 }, { v: 38 }], edits: [unstored, scale(TO_25)] }), old)).toEqual([
      `${CHART}its scale ends at 25, and 38 for "Medlar" lies above it, cut off there. Let its scale end above 38, or take the end set by hand off.`,
    ]);
    expect(await said(jars({ sold: [{ v: 31 }, { v: 9 }, { v: 38 }], edits: [unstored, scale(TO_25)] }))).toEqual([
      `${CHART}its scale ends at 25, and 2 of its values lie above it, cut off there, the highest 38 for "Medlar". Let its scale end above 38, or take the end set by hand off.`,
    ]);
  });

  it("says nothing of one far past its end that the title gives, and names one that a title only tells of", async () => {
    const [far, near] = [[{ v: 14 }, { v: 9 }, { v: 380 }], [{ v: 14 }, { v: 9 }, { v: 38 }]];
    const titled = (title: string): Edit => (b) => withChartXml(b, (x) => x.replace(/(<c:title>.*?<a:t>)[^<]*/su, `$1${title}`));
    const lines = async (sold: typeof far, title: string): Promise<string[]> => (await runAo(["check", jars({ sold, edits: [unstored, scale(TO_25), titled(title)] })], { PATH: "" })).text.split("\n").filter((l) => l.includes("its scale ends"));
    expect(await lines(far, "Jars sold (Medlar: 380)")).toEqual([]);
    expect(await lines(far, "Jars by jam")).toHaveLength(1);
    expect(await lines(near, "Medlar sold 38 jars")).toHaveLength(1);
  });

  it("names one below its beginning, and is silent of a hair's breadth and of what was cut off before", async () => {
    expect(await said(jars({ edits: [scale(FROM_10)] }))).toEqual([
      `${CHART}its scale begins at 10, and 9 for "Quince" lies below it, cut off there. Let its scale begin below 9, or take the end set by hand off.`,
    ]);
    expect(await said(jars({ sold: [{ v: 14 }, { v: 9 }, { v: 20.1 }], edits: [unstored, scale(TO_20)] }))).toEqual([]);
    const cut = jars({ edits: [scale('<c:max val="18"/>')] });
    expect(await said(cut)).toHaveLength(1);
    expect(await said(cut, copied(cut, "was.xlsx"))).toEqual([]);
  });
});

describe("ao check of a workbook's chart whose labels print over each other", () => {
  const labelled: Edit = (b) =>
    withChartXml(b, (x) =>
      x.replace(/<c:cat>/u, `<c:dLbls><c:txPr><a:bodyPr/><a:p><a:pPr><a:defRPr sz="1400"/></a:pPr><a:endParaRPr lang="en-GB"/></a:p></c:txPr>${["LegendKey", "Val", "CatName", "SerName", "Percent", "BubbleSize"].map((n) => `<c:show${n} val="${n === "Val" ? 1 : 0}"/>`).join("")}</c:dLbls><c:cat>`),
    );

  it("measures the figures its cells hold, where its own part stores none", async () => {
    const at = (figures: readonly number[], w: number): string => jars({ sold: figures.map((v) => ({ v })), edits: [labelled, unstored, sized(w, 200)] });
    expect(await said(at([1_250_000, 1_249_000, 610_000], 150))).toEqual([expect.stringContaining("the values on its bars print over each other, at 14 pt. ")]);
    expect(await said(at([1_250_000, 1_249_000, 610_000], 400))).toEqual([]);
    expect(await said(at([14, 9, 21], 150))).toEqual([]);
  });
});

describe("ao check of a workbook's chart whose labels leave unsaid what they show", () => {
  const labels = (says: string): Edit => (b) => withChartXml(b, (x) => x.replace(/(<\/c:ser>)(?!.*<\/c:ser>)/su, `$1<c:dLbls>${says}</c:dLbls>`));
  const [VALUE, REST] = ['<c:showVal val="1"/>', ["LegendKey", "CatName", "SerName", "Percent"].map((n) => `<c:show${n} val="0"/>`).join("")];

  it("names what stands beside each value, once, with the settings to say", async () => {
    expect(await said(jars({ edits: [labels(VALUE)] }))).toEqual([
      `${CHART}its labels show the series' name, the category and the legend's key beside each value, as LibreOffice draws what a file leaves unsaid. Set \`showSerName\`, \`showCatName\`, \`showLegendKey\` and \`showPercent\` to False in its data labels.`,
    ]);
    expect(await said(jars({ edits: [labels(`${VALUE}<c:showCatName val="1"/><c:showLegendKey val="0"/>`)] }))).toEqual([
      `${CHART}its labels show the series' name beside each value, as LibreOffice draws what a file leaves unsaid. Set \`showSerName\` and \`showPercent\` to False in its data labels.`,
    ]);
  });

  it("is silent where they say it, where they show nothing, and in a file of Office 2007", async () => {
    expect(await said(jars({ edits: [labels(`${VALUE}${REST}`)] }))).toEqual([]);
    expect(await said(jars({ edits: [labels('<c:showVal val="0"/>')] }))).toEqual([]);
    expect(await said(jars({ edits: [labels(`${VALUE}${REST.replace(/<c:showPercent[^>]*>/u, "")}`)] }))).toEqual([]);
    expect(await said(jars({ edits: [labels(VALUE), program("Microsoft Excel", "12.0000")] }))).toEqual([]);
  });
});
