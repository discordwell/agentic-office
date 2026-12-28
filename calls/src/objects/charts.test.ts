// The figures of a chart as a program reads them and gives others: the page and the workbook in the file hold the same.
import { expect, test } from "vitest";
import { bookPart, CHART, cellsOf, charted, partsChanged, rewrote, type MadeChart } from "../testing/charts.ts";
import { changed, linesOf, named, refused } from "../testing/calls.ts";
import { partOf } from "../testing/word.ts";
import type { Chart, Edit, WordChange } from "../types.ts";

const SEASONS = ["Spring", "Summer", "Autumn"];
const BOATS: MadeChart = {
  title: "Boats",
  categories: SEASONS,
  series: [{ name: "North", values: [120, 180, 90] }, { name: "South", values: [60, 75, null] }],
};
const WORKBOOK = "/word/embeddings/Microsoft_Excel_Worksheet1.xlsx";
const FILE = charted([BOATS]);
const chartsIn = async (file: Uint8Array): Promise<Chart[]> => (await linesOf(file)).flatMap((l) => l.charts);
const only = async (file: Uint8Array): Promise<Chart> => {
  const [one, ...more] = await chartsIn(file);
  if (one === undefined || more.length > 0) throw new Error(`${more.length + 1} charts`);
  return one;
};
type Given = Omit<Extract<Edit, { chart: string; title?: string | null }>, "chart">;
/** The file with its one chart given these. */
const given = async (file: Uint8Array, edit: Given, more = {}) => changed(file, [{ chart: (await only(file)).id, ...edit }], more);
const notGiven = async (file: Uint8Array, edit: object) => (await refused(file, [{ chart: (await only(file)).id, ...edit } as Edit])).refused.map((r) => [r.code, r.said]);
const whats = (changes: readonly { readonly kind: string; readonly edit?: number }[]) => changes.map((c) => [c.kind, c.edit, (c as WordChange).what]);
const PLAIN = { A1: " ", A2: "Spring", A3: "Summer", A4: "Autumn", B1: "North", B2: 120, B3: 180, B4: 90, C1: "South", C2: 60, C3: 75 };

test("a line's charts say their title, kind, categories and figures, under the id of their picture", async () => {
  expect(cellsOf(FILE)).toEqual(PLAIN);
  const lines = await linesOf(FILE);
  expect(lines.map((l) => l.charts.length)).toEqual([0, 1, 0]);
  expect(await only(FILE)).toEqual({ id: lines[1]?.pictures[0]?.id, title: "Boats", kind: "column", categories: SEASONS, series: BOATS.series, readOnly: null });
  const { id } = await only(FILE);
  const r = await changed(FILE, [{ picture: id, width: 150 }, { chart: id, title: "Berths" }]);
  expect(whats(r.changes)).toEqual([["format", 0, 'chart 300 × 200 pt → 150 × 100 pt · chart "Boats": title "Boats" → "Berths"']]);
  expect(r.notes).toMatchObject([{ code: "words_left", words: ["Boats"] }]);
});

test("other figures stand on the page and in the workbook, and nothing else of either is touched", async () => {
  const series = [{ name: "North", values: [135, 180, 90] }, { name: "South", values: [60, 75, 40.5] }];
  const r = await given(FILE, { series });
  expect(await only(r.file)).toMatchObject({ title: "Boats", categories: SEASONS, series });
  expect(cellsOf(r.file)).toEqual({ ...PLAIN, B2: 135, C4: 40.5 });
  expect(whats(r.changes)).toEqual([["format", 0, 'chart "Boats": North Spring 120 → 135 · South Autumn none → 40.5']]);
  expect(r.notes).toEqual([]);
  expect(partsChanged(FILE, r.file)).toEqual([CHART, WORKBOOK]);
  for (const part of ["/xl/styles.xml", "/xl/worksheets/sheet2.xml", "/xl/workbook.xml", "/xl/tables/table1.xml"]) expect(bookPart(r.file, part)).toBe(bookPart(FILE, part));
  expect(bookPart(r.file, "/xl/worksheets/sheet1.xml")).toContain('<c r="C4" s="1"><v>40.5</v></c>');
  const same = await given(r.file, { series, title: "Boats", categories: SEASONS });
  expect([same.file === r.file, same.changes, same.notes.map((n) => n.code)]).toEqual([true, [], ["nothing_to_change"]]);
});

test("a chart takes a category more or fewer, with its ranges and its table", async () => {
  const more = await given(FILE, { categories: [...SEASONS, "Winter"], series: [{ name: "North", values: [120, 180, 90, 30] }, { name: "South", values: [60, 75, null, 10] }] });
  expect(cellsOf(more.file)).toEqual({ ...PLAIN, A5: "Winter", B5: 30, C5: 10 });
  expect(partOf(more.file, CHART)).toContain("<c:f>Sheet1!$C$2:$C$5</c:f>");
  expect(bookPart(more.file, "/xl/tables/table1.xml")).toContain('ref="A1:C5"');
  expect(whats(more.changes)).toEqual([["format", 0, 'chart "Boats": 3 → 4 categories · Winter added']]);
  const back = await given(more.file, { categories: SEASONS, series: BOATS.series });
  expect(cellsOf(back.file)).toEqual(PLAIN);
  expect(await only(back.file)).toMatchObject({ categories: SEASONS, series: BOATS.series });
});

test("a new series takes the look of its neighbours in the next colour of the theme, and one left out goes", async () => {
  const west = { name: "West", values: [1, 2, 3] };
  const more = await given(FILE, { series: [...BOATS.series, west] });
  expect(cellsOf(more.file)).toEqual({ ...PLAIN, D1: "West", D2: 1, D3: 2, D4: 3 });
  expect(bookPart(more.file, "/xl/tables/table1.xml")).toContain('<tableColumn id="4" name="West"/>');
  expect([...partOf(more.file, CHART).matchAll(/schemeClr val="(\w+)"/gu)].map((m) => m[1])).toEqual(["accent1", "accent2", "accent3"]);
  expect(whats(more.changes)).toEqual([["format", 0, 'chart "Boats": West added']]);
  const less = await given(more.file, { series: [{ name: "South", values: [60, 75, null] }, west] });
  expect(cellsOf(less.file)).toEqual({ A1: " ", A2: "Spring", A3: "Summer", A4: "Autumn", B1: "South", B2: 60, B3: 75, C1: "West", C2: 1, C3: 2, C4: 3 });
  // Each keeps the colour it had.
  expect([...partOf(less.file, CHART).matchAll(/schemeClr val="(\w+)"/gu)].map((m) => m[1])).toEqual(["accent2", "accent3"]);
  expect(whats(less.changes)).toEqual([["format", 0, 'chart "Boats": North removed']]);
});

test("other names keep the figures and the looks: a series by its place, categories alone by theirs", async () => {
  const r = await given(FILE, { categories: ["May", "July", "October"], series: [{ name: "Inner", values: [120, 180, 90] }, { name: "South", values: [60, 75, null] }] });
  expect(cellsOf(r.file)).toEqual({ ...PLAIN, A2: "May", A3: "July", A4: "October", B1: "Inner" });
  expect(whats(r.changes)).toEqual([["format", 0, 'chart "Boats": Spring → May · Summer → July · Autumn → October · North → Inner']]);
  const names = await given(FILE, { categories: ["May", "July", "October"] });
  expect(await only(names.file)).toMatchObject({ categories: ["May", "July", "October"], series: BOATS.series });
});

test("a title is made where there is none and taken off, and one that Word words itself stays when a series comes", async () => {
  const bare = charted([{ categories: SEASONS, series: BOATS.series }]);
  expect((await only(bare)).title).toBeNull();
  const made = await given(bare, { title: "Boats & <berths>" });
  expect((await only(made.file)).title).toBe("Boats & <berths>");
  expect(partsChanged(bare, made.file)).toEqual([CHART]);
  const off = await given(made.file, { title: null });
  expect([(await only(off.file)).title, whats(off.changes)]).toEqual([null, [["format", 0, 'chart "Boats & <berths>": title "Boats & <berths>" → none']]]);
  const one = charted([{ title: null, categories: SEASONS, series: BOATS.series.slice(0, 1) }]);
  expect((await only(one)).title).toBe("North");
  const two = await given(one, { series: BOATS.series });
  expect((await only(two.file)).title).toBe("North");
  expect(whats(two.changes)).toEqual([["format", 0, 'chart "North": South added']]);
});

test("Word tracks no change of a chart: a tracked call says so, and leaves nothing to reject", async () => {
  const r = await given(FILE, { series: [{ name: "North", values: [1, 2, 3] }, { name: "South", values: [60, 75, null] }] }, { tracked: true });
  expect(r.changes.map((c) => (c as WordChange).revisions)).toEqual([[]]);
  expect(r.notes.map((n) => n.code)).toEqual(["not_tracked"]);
  expect((await linesOf(r.file)).flatMap((l) => l.pending)).toEqual([]);
});

test("a chart whose workbook is not in the file changes on the page, with a note; one that Word reads anew from outside is refused", async () => {
  const series = [{ name: "North", values: [1, 2, 3] }];
  for (const book of ["none", "linked"] as const) {
    const file = charted([{ ...BOATS, book }]);
    const r = await given(file, { series });
    expect(await only(r.file)).toMatchObject({ series });
    expect(r.notes.map((n) => [n.code, n.said.includes("figures.xlsx")])).toEqual([["chart_no_workbook", book === "linked"]]);
    expect(partsChanged(file, r.file)).toEqual([CHART]);
  }
  const reloaded = charted([{ ...BOATS, book: "reloaded" }]);
  expect((await only(reloaded)).readOnly).toContain("figures.xlsx");
  expect((await notGiven(reloaded, { series })).map(([code]) => code)).toEqual(["chart_not_editable"]);
});

test("a formula gives way to another number and stays for the same one, each with a note, and is counted anew on opening", async () => {
  const file = charted([{ plot: "pieChart", categories: ["Afloat", "Ashore"], series: [{ name: "Boats", values: [0.6, 0.4] }], cells: { B3: "=1-B2|0.4" } }]);
  const other = await given(file, { series: [{ name: "Boats", values: [0.7, 0.3] }] });
  expect(cellsOf(other.file)).toMatchObject({ B2: 0.7, B3: 0.3 });
  expect(other.notes.map((n) => n.code)).toEqual(["chart_formula_replaced"]);
  const same = await given(file, { series: [{ name: "Boats", values: [0.7, 0.4] }] });
  expect(cellsOf(same.file)).toMatchObject({ B2: 0.7, B3: "=1-B2" });
  expect(same.notes.map((n) => n.code)).toEqual(["chart_formula_kept"]);
  expect(bookPart(same.file, "/xl/workbook.xml")).toContain('fullCalcOnLoad="1"');
});

test("a label that somebody typed stays, with a note where its series has other values", async () => {
  const file = charted([{ ...BOATS, series: [{ name: "North", values: [120, 180, 90], label: "120 boats" }, { name: "South", values: [60, 75, null] }] }]);
  const r = await given(file, { series: [{ name: "North", values: [135, 180, 90] }, { name: "South", values: [60, 75, null] }] });
  expect(r.notes.map((n) => [n.code, n.said.includes('"120 boats"')])).toEqual([["chart_labels_left", true]]);
  expect((await given(file, { series: [{ name: "North", values: [120, 180, 90] }, { name: "South", values: [1, 2, 3] }] })).notes).toEqual([]);
});

test("new points move a remark under the figures further down, and are refused where other figures stand", async () => {
  const [categories, series] = [[...SEASONS, "Winter"], [{ name: "North", values: [1, 2, 3, 4] }, { name: "South", values: [5, 6, 7, 8] }]];
  const remark = await given(charted([{ ...BOATS, cells: { B5: "Counted by hand." } }]), { categories, series });
  expect(cellsOf(remark.file)).toMatchObject({ A5: "Winter", B5: 4, C5: 8, B7: "Counted by hand." });
  const [[code, said] = []] = await notGiven(charted([{ ...BOATS, cells: { B5: 390 } }]), { categories, series });
  expect([code, said?.includes('Sheet1!B5 holds "390"')]).toEqual(["chart_not_editable", true]);
});

test("a scatter's points have an x each, which its series share, and no categories", async () => {
  const file = charted([{ plot: "scatterChart", categories: [2, 4, 8], series: [{ name: "Draught", values: [1.1, 1.5, 2] }] }]);
  const draught = { name: "Draught", x: [2, 4, 8], values: [1.1, 1.5, 2] };
  expect(await only(file)).toMatchObject({ kind: "scatter", categories: [], series: [draught], readOnly: null });
  const longer = { ...draught, x: [2, 4, 8, 12], values: [1.1, 1.5, 2, 2.6] };
  const r = await given(file, { series: [longer] });
  expect(cellsOf(r.file)).toMatchObject({ A5: 12, B5: 2.6 });
  expect((await only(r.file)).series).toEqual([longer]);
  expect(whats(r.changes)).toEqual([["format", 0, "chart: Draught 3 → 4 points"]]);
  const two = await given(file, { series: [{ name: "Draught", values: [1.1, 1.5, 3] }, { name: "Beam", values: [3, 4, 5] }] });
  expect((await only(two.file)).series).toEqual([{ ...draught, values: [1.1, 1.5, 3] }, { name: "Beam", x: [2, 4, 8], values: [3, 4, 5] }]);
  expect([...partOf(two.file, CHART).matchAll(/schemeClr val="(\w+)"/gu)].map((m) => m[1])).toEqual(["accent1", "accent2"]);
  expect((await notGiven(file, { categories: ["a", "b", "c"] })).map(([code]) => code)).toEqual(["chart_no_categories"]);
});

test("beside a line a new column stands with the columns, and when these go their axes go too", async () => {
  const file = charted([{ ...BOATS, series: [{ name: "Boats", values: [3, 4, 5] }, { name: "Fees", values: [300, 410, 480], line: true }] }]);
  expect((await only(file)).kind).toBe("column and line");
  // A new one after the columns is a column, on their axis.
  const three = await given(file, { series: [{ name: "Boats", values: [3, 4, 5] }, { name: "Crews", values: [6, 8, 9] }, { name: "Fees", values: [300, 410, 480] }] });
  expect(partOf(three.file, CHART).split("<c:lineChart>").map((plot) => plot.match(/<c:ser>/gu)?.length)).toEqual([2, 1]);
  const r = await given(file, { series: [{ name: "Fees", values: [300, 410, 480] }] });
  expect(await only(r.file)).toMatchObject({ kind: "line", series: [{ name: "Fees", values: [300, 410, 480] }] });
  expect(partOf(r.file, CHART).match(/<c:valAx>/gu)).toHaveLength(1);
});

test("of two charts that read one workbook, the one that changes gets a workbook of its own", async () => {
  const file = charted([BOATS, BOATS], [1, 1]);
  const [first] = await chartsIn(file);
  const series = [{ name: "North", values: [1, 2, 3] }, { name: "South", values: [60, 75, null] }];
  const r = await changed(file, [{ chart: first?.id ?? "", series }]);
  expect((await chartsIn(r.file)).map((c) => c.series)).toEqual([series, BOATS.series]);
  expect(cellsOf(r.file)).toEqual(PLAIN);
  expect(cellsOf(r.file, WORKBOOK.replace("1", "2"))).toMatchObject({ B2: 1, B3: 2, B4: 3 });
});

test("charts that read one workbook, or are drawn from one part, all take what one call gives them", async () => {
  const each = (values: readonly number[]) => BOATS.series.map((s) => ({ ...s, values }));
  const [some, others] = [each([1, 2, 3]), each([7, 8, 9])];
  const shared = charted([BOATS, BOATS], [1, 1]);
  const [a, b] = (await chartsIn(shared)).map((c) => c.id);
  const r = await changed(shared, [{ chart: a ?? "", series: some }, { chart: b ?? "", series: others }]);
  expect((await chartsIn(r.file)).map((c) => c.series)).toEqual([some, others]);
  expect([cellsOf(r.file)["B2"], cellsOf(r.file, WORKBOOK.replace("1", "2"))["B2"]].sort()).toEqual([1, 7]);
  const twice = rewrote(charted([BOATS, BOATS]), (x) => x.replace("charts/chart2.xml", "charts/chart1.xml"), "/word/_rels/document.xml.rels");
  const both = await changed(twice, [{ chart: a ?? "", series: some }, { chart: b ?? "", title: "Ships" }]);
  expect((await chartsIn(both.file)).map((c) => [c.title, c.series])).toEqual([["Ships", some], ["Ships", some]]);
  const clash = await refused(twice, [{ chart: a ?? "", series: some }, { chart: b ?? "", series: others }]);
  expect(clash.refused.map((x) => [x.edit, x.code])).toEqual([[1, "chart_named_twice"]]);
});

test("names of series that a table cannot have as its heads are refused, and written where no table heads them", async () => {
  const under = (...names: readonly string[]) => ({ series: BOATS.series.map((s, i) => ({ ...s, name: names[i] ?? "" })) });
  for (const [names, says] of [[["North", "NORTH"], '"North" and "NORTH" are one'], [["North", ""], "one here is empty"]] as const) {
    expect(await notGiven(FILE, under(...names))).toEqual([["chart_not_editable", expect.stringContaining(says)]]);
    const bare = await given(charted([{ ...BOATS, table: false }]), under(...names));
    expect((await only(bare.file)).series.map((s) => s.name)).toEqual(names);
    expect(cellsOf(bare.file)["C1"]).toBe(names[1] || undefined);
  }
  // The table has a column that the chart does not draw: the head of a series that goes is not left empty.
  const west = { name: "West", values: [1, 2, 3] };
  const wider = rewrote(charted([{ ...BOATS, series: [...BOATS.series, west] }]), (x) => x.replace(/<c:ser><c:idx val="2"\/>.*?<\/c:ser>/u, ""));
  const less = await given(wider, { series: BOATS.series.slice(0, 1) });
  expect(cellsOf(less.file)).toMatchObject({ B1: "North", C1: "Column3", D1: "West" });
  expect(bookPart(less.file, "/xl/tables/table1.xml")).toContain('name="Column3"');
});

/** The chart with a red column and a typed label at Autumn, labels from the cells F2:F4, a trend line and error bars. */
const MARKED = rewrote(charted([{ ...BOATS, cells: { F2: "calm", F3: "busy", F4: "storms" } }]), (x) => {
  const c15 = 'xmlns:c15="http://schemas.microsoft.com/office/drawing/2012/chart"';
  const amounts = [5, 6, 7].map((v, i) => `<c:pt idx="${i}"><c:v>${v}</c:v></c:pt>`).join("");
  const red = '<c:dPt><c:idx val="2"/><c:spPr><a:solidFill><a:srgbClr val="FF0000"/></a:solidFill></c:spPr></c:dPt>';
  const label = '<c:dLbl><c:idx val="2"/><c:tx><c:rich><a:bodyPr/><a:p><a:r><a:t>90 boats</a:t></a:r></a:p></c:rich></c:tx><c:showVal val="1"/></c:dLbl>';
  const labels = `<c:dLbls>${label}<c:showVal val="0"/><c:extLst><c:ext uri="{CE6537A1-D6FC-4f65-9D91-7224C49458BB}" ${c15}><c15:showDataLabelsRange val="1"/></c:ext></c:extLst></c:dLbls>`;
  const trend = '<c:trendline><c:trendlineType val="linear"/></c:trendline>';
  const bars = `<c:errBars><c:errBarType val="plus"/><c:errValType val="cust"/><c:plus><c:numLit><c:ptCount val="3"/>${amounts}</c:numLit></c:plus></c:errBars>`;
  const words = ["calm", "busy", "storms"].map((v, i) => `<c:pt idx="${i}"><c:v>${v}</c:v></c:pt>`).join("");
  const cells = `<c:extLst><c:ext uri="{02D57815-91ED-43cb-92C2-25804820EDAC}" ${c15}><c15:datalabelsRange><c15:f>Sheet1!$F$2:$F$4</c15:f><c15:dlblRangeCache><c:ptCount val="3"/>${words}</c15:dlblRangeCache></c15:datalabelsRange></c:ext></c:extLst>`;
  return x.replace("</c:spPr>", `</c:spPr>${red}${labels}${trend}${bars}`).replace("</c:val></c:ser>", () => `</c:val>${cells}</c:ser>`);
});
/** The places of the red column and of the typed label, and the words that the part holds of the cells. */
const marks = (file: Uint8Array): unknown[] => {
  const xml = partOf(file, CHART);
  const place = (el: string): string | undefined => new RegExp(`<c:${el}><c:idx val="(\\d+)"`, "u").exec(xml)?.[1];
  const words = /<c15:dlblRangeCache>.*?<\/c15:dlblRangeCache>/u.exec(xml)?.[0] ?? "";
  return [place("dPt"), place("dLbl"), [...words.matchAll(/idx="(\d+)"><c:v>(\w+)/gu)].map((m) => `${m[1]} ${m[2]}`)];
};

test("what a chart draws at one category goes with it, and a note names what stays by its place", async () => {
  const turned = await given(MARKED, { categories: SEASONS.toReversed(), series: BOATS.series.map((s) => ({ ...s, values: s.values.toReversed() })) });
  expect(marks(turned.file)).toEqual(["0", "0", ["0 storms", "1 busy", "2 calm"]]);
  expect(cellsOf(turned.file)).toMatchObject({ A2: "Autumn", F2: "storms", F3: "busy", F4: "calm" });
  expect(turned.notes.map((n) => n.code)).toEqual(["chart_by_place"]);
  expect(turned.notes[0]?.said).toMatch(/error bars of "North".*trend line of "North"/u);
  const more = await given(MARKED, { categories: ["Winter", ...SEASONS], series: BOATS.series.map((s) => ({ ...s, values: [10, ...s.values] })) });
  expect(marks(more.file)).toEqual(["3", "3", ["1 calm", "2 busy", "3 storms"]]);
  expect(partOf(more.file, CHART)).toContain("<c15:f>Sheet1!$F$2:$F$5</c15:f>");
  expect(cellsOf(more.file)).toMatchObject({ F3: "calm", F4: "busy", F5: "storms" });
  // The label goes with its category, and is not told of as one that is left.
  const less = await given(MARKED, { categories: SEASONS.slice(0, 2), series: BOATS.series.map((s) => ({ ...s, values: s.values.slice(0, 2) })) });
  expect(marks(less.file)).toEqual([undefined, undefined, ["0 calm", "1 busy"]]);
  expect(less.notes.find((n) => n.code === "chart_labels_left")?.said).not.toContain("90 boats");
  // A formula in the cells of the labels is not moved.
  const counted = rewrote(charted([{ ...BOATS, cells: { F2: "=B2|7", F3: "busy", F4: "storms" } }]), () => partOf(MARKED, CHART));
  const kept = await given(counted, { categories: SEASONS.toReversed(), series: BOATS.series.map((s) => ({ ...s, values: s.values.toReversed() })) });
  expect(marks(kept.file)[2]).toEqual(["0 calm", "1 busy", "2 storms"]);
  expect(kept.notes.find((n) => n.code === "chart_by_place")?.said).toContain('labels of "North"');
});

test("a slice of a pie keeps its colour at another place, and a new one takes one that none has", async () => {
  const slices = ["accent1", "accent2", "accent3"].map((c, i) => `<c:dPt><c:idx val="${i}"/><c:spPr><a:solidFill><a:schemeClr val="${c}"/></a:solidFill></c:spPr></c:dPt>`).join("");
  const pie = rewrote(charted([{ plot: "pieChart", categories: SEASONS, series: [{ name: "Boats", values: [5, 3, 2] }] }]), (x) => x.replace("</c:spPr>", `</c:spPr>${slices}`));
  const r = await given(pie, { categories: ["Winter", "Autumn", "Spring"], series: [{ name: "Boats", values: [4, 2, 5] }] });
  expect([...partOf(r.file, CHART).matchAll(/<c:dPt><c:idx val="(\d)"\/>.*?schemeClr val="(\w+)"/gu)].map((m) => [m[1], m[2]])).toEqual([["0", "accent2"], ["1", "accent3"], ["2", "accent1"]]);
});

test("a new series takes the index and the order of none that a filter hides", async () => {
  const hidden = '<c:extLst><c:ext uri="{02D57815-91ED-43cb-92C2-25804820EDAC}" xmlns:c15="http://schemas.microsoft.com/office/drawing/2012/chart"><c15:filteredBarSeries><c15:ser><c:idx val="2"/><c:order val="2"/></c15:ser></c15:filteredBarSeries></c:ext></c:extLst>';
  const file = rewrote(FILE, (x) => x.replace("</c:barChart>", `${hidden}</c:barChart>`));
  const r = await given(file, { series: [...BOATS.series, { name: "East", values: [1, 2, 3] }] });
  const ids = [...partOf(r.file, CHART).matchAll(/<c:idx val="(\d+)"\/><c:order val="(\d+)"\/>/gu)].map((m) => [m[1], m[2]]);
  expect(ids).toEqual([["0", "0"], ["1", "1"], ["3", "3"], ["2", "2"]]);
});

test("a new category that reads as a number in the format of the others is one, and a note says where all become text", async () => {
  const shares = rewrote(charted([{ ...BOATS, categories: [0.1, 0.2, 0.3] }]), (x) =>
    x.replace(/<c:cat><c:strRef>(.*?)<c:strCache>(.*?)<\/c:strCache><\/c:strRef>/gu, "<c:cat><c:numRef>$1<c:numCache><c:formatCode>0%</c:formatCode>$2</c:numCache></c:numRef>"));
  const more = (name: string) => given(shares, { categories: ["10%", "20%", "30%", name], series: BOATS.series.map((s) => ({ ...s, values: [...s.values, 5] })) });
  const share = await more("40%");
  expect([cellsOf(share.file)["A5"], (await only(share.file)).categories, share.notes]).toEqual([0.4, ["10%", "20%", "30%", "40%"], []]);
  const word = await more("The rest");
  expect(cellsOf(word.file)).toMatchObject({ A2: "10%", A5: "The rest" });
  expect(word.notes.map((n) => n.code)).toEqual(["chart_categories_text"]);
});

test("a title read from a series' cell says what the cell says, and one of two lines keeps them", async () => {
  const linked = '<c:title><c:tx><c:strRef><c:f>Sheet1!$B$1</c:f><c:strCache><c:ptCount val="1"/><c:pt idx="0"><c:v>North</c:v></c:pt></c:strCache></c:strRef></c:tx></c:title>';
  const file = rewrote(FILE, (x) => x.replace(/<c:title>.*?<\/c:title>/u, () => linked));
  const r = await given(file, { series: [{ name: "Inner", values: [120, 180, 90] }, { name: "South", values: [60, 75, null] }] });
  expect([(await only(r.file)).title, cellsOf(r.file)["B1"]]).toEqual(["Inner", "Inner"]);
  const two = await given(FILE, { title: "Boats\nby season" });
  expect(partOf(two.file, CHART)).toContain("<a:t>Boats</a:t></a:r><a:br/><a:r><a:t>by season</a:t>");
  expect((await only(two.file)).title).toBe("Boats\nby season");
});

test("a refusal says what works, and that works when tried", async () => {
  const [north, south] = BOATS.series;
  const file = rewrote(FILE, (x) => x.replace("Sheet1!$B$2:$B$4", "Sheet1!Sales"));
  if (north === undefined || south === undefined) throw new Error("no series");
  expect(await notGiven(file, { series: [{ ...north, values: [1, 2, 3] }, south] })).toEqual([["chart_not_editable", expect.stringMatching(/"North" are read from Sheet1!Sales.*the other series take other values/u)]]);
  const rest = [north, { ...south, values: [1, 2, 3] }];
  expect((await only((await given(file, { series: rest })).file)).series).toEqual(rest);
  const scatter = charted([{ plot: "scatterChart", categories: [2, 4, 8], series: BOATS.series }]);
  const at = (x: readonly (number | null)[], xs: readonly (number | null)[], a: readonly (number | null)[], b: readonly (number | null)[]) => ({ series: [{ name: "North", x, values: a }, { name: "South", x: xs, values: b }] });
  expect(await notGiven(scatter, at([2, 4], [2, 9], [1, 2], [3, 4]))).toEqual([["chart_not_editable", expect.stringContaining("Give every series the same `x`, with null in `values`")]]);
  const shared = at([2, 4, 9], [2, 4, 9], [1, 2, null], [3, null, 4]);
  expect((await only((await given(scatter, shared)).file)).series).toEqual(shared.series);
  expect(await notGiven(scatter, at([2, null], [2, null], [1, 2], [3, 4]))).toEqual([["chart_unread", expect.stringContaining("give every point a number there")]]);
  // What a chart of its kind does not draw is not left out in silence; what `read` gives goes through.
  expect((await notGiven(FILE, { series: BOATS.series.map((s) => ({ ...s, x: [1, 2, 3] })) })).map(([code]) => code)).toEqual(["chart_no_x"]);
  expect((await notGiven(scatter, { series: BOATS.series.map((s) => ({ ...s, sizes: [1, 2, 3] })) })).map(([code]) => code)).toEqual(["chart_no_sizes"]);
  const back = (await only(scatter)).series.map((s) => ({ ...s, values: [7, 8, 9] }));
  expect((await only((await given(scatter, { series: back })).file)).series).toEqual(back);
});

test("what does not fit is refused by its edit, with how many there are and how many are needed", async () => {
  const two = [{ name: "North", values: [1, 2] }];
  expect(await notGiven(FILE, { series: two })).toEqual([
    ["chart_uneven", '"North" has 2 values and the chart 3 categories: give it 3 values, null for none, or give `categories` too, a name for each value.'],
  ]);
  expect(await notGiven(FILE, { categories: ["May", "July"] })).toEqual([
    ["chart_uneven", "The chart has 3 values in each series, and this gives it 2 categories: give `series` too, each with 2 values."],
  ]);
  const codes = async (edit: object): Promise<unknown[]> => (await notGiven(FILE, edit)).map(([code]) => code);
  expect(await codes({ series: [] })).toEqual(["chart_empty"]);
  expect(await codes({ series: [{ name: "North", values: [1, Number.NaN, 3] }] })).toEqual(["chart_unread"]);
  expect(await codes({ kind: "bar" })).toEqual(["edit_unread"]);
  expect(await codes({ title: "\u{1}" })).toEqual(["text_unread"]);
  const { id } = await only(FILE);
  const line = await named(FILE, "Boats\"");
  const refusals = async (edits: readonly Edit[]): Promise<unknown[]> => (await refused(FILE, edits)).refused.map((r) => [r.edit, r.code]);
  expect(await refusals([{ chart: "zzzzzz.1", title: "x" }])).toEqual([[0, "chart_unknown"]]);
  expect(await refusals([{ chart: id, title: "x" }, { chart: id, title: "y" }])).toEqual([[1, "chart_named_twice"]]);
  expect(await refusals([{ remove: line }, { chart: id, title: "x" }])).toEqual([[1, "line_removed"]]);
  const pie = charted([{ plot: "pieChart", categories: SEASONS, series: BOATS.series.slice(0, 1) }]);
  expect((await notGiven(pie, { series: BOATS.series })).map(([code]) => code)).toEqual(["chart_not_editable"]);
});

test("a waterfall is read, and refused with why", async () => {
  const cx = "http://schemas.microsoft.com/office/drawing/2014/chartex";
  const dim = (type: string, kind: string, points: readonly (string | number)[]): string =>
    `<cx:${type} type="${kind}"><cx:lvl ptCount="${points.length}">${points.map((p, i) => `<cx:pt idx="${i}">${p}</cx:pt>`).join("")}</cx:lvl></cx:${type}>`;
  const part = `<cx:chartSpace xmlns:cx="${cx}"><cx:chartData><cx:data id="0">${dim("strDim", "cat", SEASONS)}${dim("numDim", "val", [5, -2, 3])}</cx:data></cx:chartData><cx:chart><cx:plotArea><cx:plotAreaRegion><cx:series layoutId="waterfall"><cx:tx><cx:txData><cx:v>Boats</cx:v></cx:txData></cx:tx><cx:dataId val="0"/></cx:series></cx:plotAreaRegion></cx:plotArea></cx:chart></cx:chartSpace>`;
  const file = charted([part]);
  expect(await only(file)).toMatchObject({ kind: "waterfall", categories: SEASONS, series: [{ name: "Boats", values: [5, -2, 3] }] });
  const said = await notGiven(file, { series: [{ name: "Boats", values: [1, 2, 3] }] });
  expect(said).toEqual([["chart_not_editable", expect.stringContaining("ao reads a waterfall chart and writes none")]]);
  expect((await notGiven(file, { title: "Boats" })).map(([code]) => code)).toEqual(["chart_not_editable"]);
});
