// A new workbook chart beside a chart the file holds takes that chart's frame: its corners, round where the chart
// states none as Excel draws them, and its border, a line of its own or none.
import { readFileSync, writeFileSync } from "node:fs";
import { join } from "node:path";
import { afterEach, describe, expect, it } from "vitest";
import { DEFAULT_LIMITS, openPackage, packageParts, partXml } from "@agentic-office/service/core";
import { writeXlsx, XSheet } from "@agentic-office/bench/generator/xlsx";
import { runAo } from "./cli.ts";
import { withChartXml } from "./testing/chart-xml.ts";
import { removeCopies, written } from "./testing/files.ts";

afterEach(removeCopies);

/** Sheet "Hives": honey from three hives, with a column chart over E1:J14 as the generator writes it. */
function hives(): Uint8Array {
  const s = new XSheet("Hives");
  s.line(1, 1, [{ v: "Hive" }, { v: "Honey" }]);
  const rows: [string, number][] = [
    ["Clover", 18],
    ["Heather", 11],
    ["Lime", 25],
  ];
  rows.forEach(([h, kg], i) => s.line(i + 2, 1, [{ v: h }, { v: kg }]));
  s.chart = {
    title: "Honey by hive",
    from: [4, 0],
    to: [10, 14],
    series: [{ name: "Hives!$B$1", cat: "Hives!$A$2:$A$4", val: "Hives!$B$2:$B$4" }],
    cache: [{ cat: rows.map((r) => r[0]), val: rows.map((r) => r[1]) }],
    fill: "4472C4",
  };
  return writeXlsx({ title: "Hives", sheets: [s], names: [], date1904: false });
}

/** The chart with square corners and a border of its own, `ln` its line. */
const framed =
  (ln: string) =>
  (xml: string): string =>
    xml
      .replace("<c:chart>", '<c:roundedCorners val="0"/><c:chart>')
      .replace("</c:chart></c:chartSpace>", `</c:chart><c:spPr>${ln}</c:spPr></c:chartSpace>`);

/** A new chart, "Honey again", added under the old one and saved: its corners and its border line. */
async function frameOf(file: string): Promise<{ rounded: string; line: string }> {
  await runAo(["open", file], { PATH: "" });
  const path = join(`${file}.ao`, "charts.md");
  const line =
    'chart: column "Honey again" · at A17:H31 · categories A2:A4 · series B2:B4 named B1';
  writeFileSync(path, `${readFileSync(path, "utf8").trimEnd()}\n${line}\n`);
  const save = await runAo(["save", file], { PATH: "" });
  const o = openPackage(new Uint8Array(readFileSync(file)), DEFAULT_LIMITS, ["spreadsheet"]);
  if (!o.ok) throw new Error("the workbook does not open");
  const made = packageParts(o.doc)
    .flatMap((p) => {
      const x = /^\/xl\/charts\/chart\d+\.xml$/u.test(p.name) ? partXml(o.doc, p.name) : undefined;
      return x?.ok === true ? [x.xml.text] : [];
    })
    .find((t) => t.includes("Honey again"));
  if (made === undefined) throw new Error(`no new chart: ${save.text}`);
  return {
    rounded: /<c:roundedCorners val="(\d)"\/>/u.exec(made)?.[1] ?? "none",
    line: /<\/c:chart><c:spPr>.*?(<a:ln\b[^>]*\/>|<a:ln\b.*?<\/a:ln>)/su.exec(made)?.[1] ?? "none",
  };
}

describe("a new chart beside a chart that states no corners", () => {
  it("draws its corners round, as Excel draws that chart's", async () => {
    const file = written("Hives.xlsx", hives());
    expect((await frameOf(file)).rounded).toBe("1");
  });
});

describe("a new chart beside a chart with square corners and a border of its own", () => {
  it("takes the square corners and that border", async () => {
    const ln = '<a:ln w="19050"><a:solidFill><a:srgbClr val="7F7F7F"/></a:solidFill></a:ln>';
    const file = written("Hives.xlsx", withChartXml(hives(), framed(ln)));
    expect(await frameOf(file)).toEqual({ rounded: "0", line: ln });
  });

  it("takes a border of none as none", async () => {
    const file = written("Hives.xlsx", withChartXml(hives(), framed("<a:ln><a:noFill/></a:ln>")));
    expect((await frameOf(file)).line).toBe("<a:ln><a:noFill/></a:ln>");
  });
});
