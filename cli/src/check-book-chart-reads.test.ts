// ao check on a new chart of a workbook held against the table it reads: rows left out or too many, bars and lines with no
// name, a title of another column, and figures too small for their scale; nothing of a chart that stood there before.
import { afterEach, expect, it } from "vitest";
import { writeXlsx, XSheet } from "@agentic-office/bench/generator/xlsx";
import { runAo } from "./cli.ts";
import { withChartXml } from "./testing/chart-xml.ts";
import { removeCopies, written } from "./testing/files.ts";

afterEach(removeCopies);

const LOFTS = ["Tern", "Heron", "Osprey", "Curlew"];
const HULLS = [14, 9, 21, 12];
const OARS = [31, 22, 40, 27];
const DUES = [41_200, 28_900, 60_100, 35_800];
const HELD: Readonly<Record<string, readonly number[]>> = { B: [...HULLS, 56], C: [...OARS, 120], D: [...DUES, 166_000] };

interface Draws {
  readonly title?: string;
  readonly cols?: readonly string[];
  /** The rows drawn; the lofts stand in 2 to 5, their total in 6. */
  readonly rows?: readonly [number, number];
  readonly edit?: (xml: string) => string;
  /** One more entry in row 6, where the total stands otherwise. */
  readonly more?: string;
  /** Its hulls. */
  readonly moreHulls?: number;
}
/** Sheet "Lofts": hulls, oars and dues of four lofts with a total under them, and a chart of it where one is asked for. */
function lofts(draws: Draws | null): string {
  const s = new XSheet("Lofts");
  s.cols.push({ min: 1, max: 4, width: 14 });
  s.line(1, 1, [{ v: "Loft" }, { v: "Hulls" }, { v: "Oars" }, { v: "Dues (£)" }]);
  LOFTS.forEach((v, i) => s.line(i + 2, 1, [{ v }, { v: HULLS[i] ?? 0 }, { v: OARS[i] ?? 0 }, { v: DUES[i] ?? 0 }]));
  if (draws?.more === undefined) s.line(6, 1, [{ v: "Total" }, { f: "SUM(B2:B5)", v: 56 }, { f: "SUM(C2:C5)", v: 120 }, { f: "SUM(D2:D5)", v: 166_000 }]);
  else s.line(6, 1, [{ v: draws.more }, { v: draws.moreHulls ?? 7 }, { v: 11 }, { v: 9400 }]);
  if (draws !== null) {
    const { title = "Hulls by loft", cols = ["B"], rows: [from, to] = [2, 5] } = draws;
    s.chart = {
      ...{ title, from: [0, 7], to: [6, 22] },
      series: cols.map((c) => ({ name: `Lofts!$${c}$1`, cat: `Lofts!$A$${from}:$A$${to}`, val: `Lofts!$${c}$${from}:$${c}$${to}` })),
      cache: cols.map((c) => ({ cat: [...LOFTS, "Total"].slice(from - 2, to - 1), val: (HELD[c] ?? []).slice(from - 2, to - 1) })),
    };
  }
  const bytes = writeXlsx({ title: "Lofts", sheets: [s], names: [], date1904: false });
  return written("Lofts.xlsx", draws?.edit === undefined ? bytes : withChartXml(bytes, draws.edit));
}

async function said(now: Draws, old: Draws | null = null): Promise<string[]> {
  const { text } = await runAo(["check", lofts(now), "--against", lofts(old)], { PATH: "" });
  return text.split("\n").filter((l) => /^- .*\bcharts? /u.test(l));
}
const at = (title: string): string => `- sheet "Lofts", chart 1 "${title}": `;
const HULLS_AT = at("Hulls by loft");

it("names the row a new chart leaves out, and the total it draws beside what it adds up", async () => {
  expect(await said({})).toEqual([]);
  expect(await said({ rows: [2, 4] })).toEqual([`${HULLS_AT}it leaves out the last row of its list, "Curlew" (B5). Read its values from B2:B5 and its labels from A2:A5.`]);
  expect(await said({ rows: [2, 6] })).toEqual([`${HULLS_AT}it draws the total of its list, "Total" (B6), as one more bar beside what it adds up. Read its values from B2:B5 and its labels from A2:A5.`]);
  // The list goes on under the row left out, so that is not its last.
  expect(await said({ rows: [2, 4], more: "Other lofts" })).toEqual([]);
  // A person's own chart, which the change left as it was.
  expect(await said({ rows: [2, 4] }, { rows: [2, 4] })).toEqual([]);
});

it("says nothing of a row left out or a total drawn where the title says so, or of a row that would leave the others flat", async () => {
  for (const title of ["Hulls without Curlew", "Hulls by loft (Curlew left out)"]) expect(await said({ title, rows: [2, 4] }), title).toEqual([]);
  expect(await said({ title: "Hulls in Tern, Heron, Osprey and Curlew", rows: [2, 4] })).toHaveLength(1);
  expect(await said({ rows: [2, 5], more: "The new yard", moreHulls: 480 })).toEqual([]);
  expect(await said({ rows: [2, 5], more: "The new yard", moreHulls: 40 })).toHaveLength(1);
  expect(await said({ title: "Hulls by loft and in total", rows: [2, 6] })).toEqual([]);
  expect(await said({ title: "Total hulls by loft", rows: [2, 6] })).toHaveLength(1);
});

/** Sheet "Dues": what three jetties took in each quarter and all of them together, with one more column after the quarters; a chart of the last row. */
function quarters(isDrawn: boolean, head: string, of: (row: number) => { readonly f: string; readonly v: number }): string {
  const s = new XSheet("Dues");
  s.cols.push({ min: 1, max: 6, width: 14 });
  const took = [[410, 520, 640, 300], [220, 260, 310, 150], [90, 130, 170, 60]];
  s.line(1, 1, ["Jetty", "Spring", "Summer", "Autumn", "Winter", head].map((v) => ({ v })));
  took.forEach((row, i) => s.line(i + 2, 1, [{ v: ["North", "South", "East"][i] ?? "" }, ...row.map((v) => ({ v })), of(i + 2)]));
  const all = [720, 910, 1120, 510];
  s.line(5, 1, [{ v: "All jetties" }, ...all.map((v, i) => ({ f: `SUM(${"BCDE"[i] ?? ""}2:${"BCDE"[i] ?? ""}4)`, v })), of(5)]);
  if (isDrawn) s.chart = { title: "Dues by season", from: [0, 7], to: [6, 22], series: [{ name: "Dues!$A$5", cat: "Dues!$B$1:$E$1", val: "Dues!$B$5:$E$5" }], cache: [{ cat: ["Spring", "Summer", "Autumn", "Winter"], val: all }] };
  return written("Dues.xlsx", writeXlsx({ title: "Dues", sheets: [s], names: [], date1904: false }));
}

it("does not ask a chart of the quarters for the column that is reckoned from them", async () => {
  const lines = async (head: string, of: Parameters<typeof quarters>[2]): Promise<string[]> => {
    const { text } = await runAo(["check", quarters(true, head, of), "--against", quarters(false, head, of)], { PATH: "" });
    return text.split("\n").filter((l) => /^- .*\bchart /u.test(l));
  };
  expect(await lines("Year", (r) => ({ f: `SUM(B${r}:E${r})`, v: [1870, 940, 450, 3260][r - 2] ?? 0 }))).toEqual([]);
  expect(await lines("Change", (r) => ({ f: `E${r}-B${r}`, v: [-110, -70, -30, -210][r - 2] ?? 0 }))).toEqual([]);
  // One more season, reckoned as the others are, belongs in it.
  expect(await lines("Regatta", (r) => (r === 5 ? { f: "SUM(F2:F4)", v: 95 } : { f: "30+1", v: 31 }))).toEqual([
    '- sheet "Dues", chart 1 "Dues by season": it leaves out the last column of its list, "Regatta" (F5). Read its values from B5:F5 and its labels from B1:F1.',
  ]);
});

const unnamed = (xml: string): string => xml.replaceAll(/(<c:order val="\d"\/>)<c:tx>.*?<\/c:tx>/gsu, "$1");
const keyed = (xml: string): string => (xml.includes("<c:legend>") ? xml : xml.replace("</c:plotArea>", '</c:plotArea><c:legend><c:legendPos val="b"/><c:overlay val="0"/></c:legend>'));

it("says nothing of a chart of the shares of a column that its title names", async () => {
  const shares = (isDrawn: boolean, form: string): string => {
    const s = new XSheet("Dues");
    s.line(1, 1, ["Loft", "Dues", "Part"].map((v) => ({ v })));
    LOFTS.forEach((v, i) => s.line(i + 2, 1, [{ v }, { v: DUES[i] ?? 0 }, { f: `B${i + 2}/SUM(B$2:B$5)`, v: (DUES[i] ?? 0) / 166_000, s: { numFmt: form } }]));
    if (isDrawn) s.chart = { title: "How the dues divide", from: [0, 7], to: [6, 22], series: [{ name: "Dues!$C$1", cat: "Dues!$A$2:$A$5", val: "Dues!$C$2:$C$5" }], cache: [{ cat: LOFTS, val: DUES.map((d) => d / 166_000) }] };
    return written("Dues.xlsx", writeXlsx({ title: "Dues", sheets: [s], names: [], date1904: false }));
  };
  const titles = async (form: string): Promise<string[]> => (await runAo(["check", shares(true, form), "--against", shares(false, form)], { PATH: "" })).text.split("\n").filter((l) => l.includes("its title says"));
  expect(await titles("0%")).toEqual([]);
  expect(await titles("0.00")).toHaveLength(1);
});

it("names a new chart whose bars, or whose series, have no names", async () => {
  expect(await said({ edit: (x) => x.replaceAll(/<c:cat>.*?<\/c:cat>/gsu, "") })).toEqual([
    `${HULLS_AT}it has no names along its axis: 1, 2, 3, … stand there, not "Tern", "Heron", …. Read its labels from A2:A5 (openpyxl: \`chart.set_categories\`).`,
  ]);
  const both = { title: "Hulls and oars by loft", cols: ["B", "C"] };
  expect(await said({ ...both, edit: (x) => keyed(unnamed(x)) })).toEqual([`${at(both.title)}its key says "Series1" and "Series2", as those series have no name. Name them by B1 ("Hulls") and C1 ("Oars").`]);
});

it("names a new chart whose title says another column than it draws, and one of its columns that lies flat beside another", async () => {
  expect(await said({ title: "Oars by loft" })).toEqual([`${at("Oars by loft")}its title says "Oars", and it draws "Hulls" (B2:B5). Read its values from C2:C5, or say in its title what it draws.`]);
  expect(await said({ title: "Boats per loft, by oars" })).toEqual([]);
  expect(await said({ title: "Oars in each half of the year", cols: ["B", "D"] })).not.toContainEqual(expect.stringContaining("its title says"));
  const both = "Hulls and dues by loft";
  expect(await said({ title: both, cols: ["B", "D"] })).toEqual([
    `${at(both)}"Hulls" goes to 21 and "Dues (£)" to 60,100 on one scale, so "Hulls" lies flat on the axis. Draw "Hulls" against a second axis, or in a chart of its own.`,
  ]);
  expect(await said({ title: "Hulls and oars by loft", cols: ["B", "C"] })).toEqual([]);
});
