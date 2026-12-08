// A workbook chart's `values as` part, on charts as Excel writes them: the values' own code in their cells and caches,
// a fixed code on the value axis or on the data labels, or none. Excel draws an axis or labels linked to their source
// in the cells' code, and fixed ones in their own (ECMA-376 Part 1, c:numFmt sourceLinked).
import { readFileSync, writeFileSync } from "node:fs";
import { join } from "node:path";
import { afterEach, describe, expect, it } from "vitest";
import { writeXlsx, XSheet } from "@agentic-office/bench/generator/xlsx";
import { runAo } from "./cli.ts";
import { axisFormat, chartXmlOf, labelFormats, withChartXml } from "./testing/chart-xml.ts";
import { removeCopies, written } from "./testing/files.ts";

afterEach(removeCopies);

const NO_RENDERER = { PATH: "" };
const chartsPath = (file: string): string => join(`${file}.ao`, "charts.md");
const VALUES_AS = / · values as (.+?)(?: · |$)/u;

interface Look {
  /** The cells' code, which their cache repeats and a linked axis carries. */
  readonly cells?: string;
  readonly axis?: string;
  readonly labels?: string;
}

/** Sheet "Sales": four months' sales, in `cells` where given. */
function salesSheet(cells: string | undefined): XSheet {
  const s = new XSheet("Sales");
  s.line(1, 1, [{ v: "Month" }, { v: "Sales" }]);
  const sales = [1200.5, 1350.25, 990, 1420.75];
  sales.forEach((v, i) =>
    s.line(i + 2, 1, [
      { v: `M${i + 1}` },
      cells === undefined ? { v } : { v, s: { numFmt: cells } },
    ]),
  );
  return s;
}

/** A workbook of one column chart of Sales, its caches, value axis and labels as Excel writes them for `look`. */
function bookWith(look: Look, chart = true): string {
  const s = salesSheet(look.cells);
  if (chart)
    s.chart = {
      title: "Sales by month",
      from: [3, 1],
      to: [10, 12],
      series: [{ name: "Sales!$B$1", cat: "Sales!$A$2:$A$5", val: "Sales!$B$2:$B$5" }],
      cache: [{ cat: ["M1", "M2", "M3", "M4"], val: [1200.5, 1350.25, 990, 1420.75] }],
      fill: "4472C4",
    };
  const bytes = writeXlsx({ title: "Sales", sheets: [s], names: [], date1904: false });
  if (!chart || (look.cells === undefined && look.axis === undefined && look.labels === undefined))
    return written("Sales.xlsx", bytes);
  const own = look.cells ?? "General";
  const axis = `<c:numFmt formatCode="${look.axis ?? own}" sourceLinked="${look.axis === undefined ? 1 : 0}"/>`;
  const labels =
    look.labels === undefined
      ? ""
      : `<c:dLbls><c:numFmt formatCode="${look.labels}" sourceLinked="0"/><c:spPr><a:noFill/><a:ln><a:noFill/></a:ln></c:spPr><c:dLblPos val="outEnd"/><c:showLegendKey val="0"/><c:showVal val="1"/><c:showCatName val="0"/><c:showSerName val="0"/><c:showPercent val="0"/><c:showBubbleSize val="0"/></c:dLbls>`;
  return written(
    "Sales.xlsx",
    withChartXml(bytes, (xml) =>
      xml
        .replace(
          "<c:formatCode>General</c:formatCode>",
          () => `<c:formatCode>${own}</c:formatCode>`,
        )
        .replace(
          '<c:axPos val="l"/>',
          (m) =>
            `${m}<c:majorGridlines/>${axis}<c:majorTickMark val="none"/><c:minorTickMark val="none"/><c:tickLblPos val="nextTo"/>`,
        )
        .replace("<c:cat>", (m) => `${labels}${m}`),
    ),
  );
}

/** Chart 1's line in charts.md. */
const chartLine = (file: string): string =>
  /^chart 1: .*$/mu.exec(readFileSync(chartsPath(file), "utf8"))?.[0] ?? "";

describe("a workbook chart's `values as`", () => {
  it("shows the code its value axis draws in, else its data labels, else its values' own", async () => {
    const shown = async (look: Look): Promise<string | null> => {
      const file = bookWith(look);
      await runAo(["open", file], NO_RENDERER);
      return VALUES_AS.exec(chartLine(file))?.[1] ?? null;
    };
    expect({
      none: await shown({}),
      cells: await shown({ cells: "#,##0.0" }),
      axis: await shown({ axis: "$#,##0" }),
      labels: await shown({ labels: "#,##0.00" }),
    }).toEqual({ none: null, cells: "#,##0.0", axis: "$#,##0", labels: "#,##0.00" });
  });

  it("sets a changed code on the value axis and the data labels", async () => {
    const file = bookWith({ axis: "#,##0", labels: "#,##0.00" });
    await runAo(["open", file], NO_RENDERER);
    const text = readFileSync(chartsPath(file), "utf8");
    const set = (l: string): string =>
      `${l.replace(/ · values as [^·]*/u, "")} · values as $#,##0.0`;
    writeFileSync(chartsPath(file), text.replace(/^chart 1: .*$/mu, set));
    const saved = await runAo(["save", file], NO_RENDERER);
    const xml = chartXmlOf(file);
    expect({
      exit: saved.exit,
      axis: axisFormat(xml),
      labels: labelFormats(xml),
      line: VALUES_AS.exec(chartLine(file))?.[1],
    }).toEqual({ exit: 0, axis: "$#,##0.0|0", labels: ["$#,##0.0|0"], line: "$#,##0.0" });
  });

  it("shows on a new chart's line the code it was made with", async () => {
    const file = bookWith({}, false);
    await runAo(["open", file], NO_RENDERER);
    const was = readFileSync(chartsPath(file), "utf8").trimEnd();
    const line =
      'chart: column "Sales by month" · at D2:K16 · categories A2:A5 · series B2:B5 named B1 · values as #,##0';
    writeFileSync(chartsPath(file), `${was}\n## Sales\n${line}\n`);
    const saved = await runAo(["save", file], NO_RENDERER);
    expect({
      exit: saved.exit,
      axis: axisFormat(chartXmlOf(file)),
      line: VALUES_AS.exec(chartLine(file))?.[1],
    }).toEqual({ exit: 0, axis: "#,##0|0", line: "#,##0" });
  });
});
