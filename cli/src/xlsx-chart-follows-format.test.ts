// A workbook's chart follows the number format of its cells at every save that changes it: the code kept beside its
// values, its value axis and its labels where those are linked to the cells (ECMA-376 c:numFmt sourceLinked), so a viewer
// that draws from what the chart keeps labels 50% and not 0.5. A code its line gives the axis stays.
import { readFileSync, writeFileSync } from "node:fs";
import { join } from "node:path";
import { afterEach, describe, expect, it } from "vitest";
import { XSheet } from "@agentic-office/bench/generator/xlsx";
import { runAo } from "./cli.ts";
import { bookFile } from "./testing/books.ts";
import { chartXmlOf } from "./testing/chart-xml.ts";
import { removeCopies } from "./testing/files.ts";

afterEach(removeCopies);

const NO_RENDERER = { PATH: "" };
const part = (file: string, name: string): string => join(`${file}.ao`, name);
const edit = (path: string, by: (s: string) => string): void => writeFileSync(path, by(readFileSync(path, "utf8")));

async function save(file: string): Promise<void> {
  const s = await runAo(["save", file], NO_RENDERER);
  expect(s.exit, s.text).toBe(0);
}

/** Sheet "Ponds": three ponds, the litres of each and, still empty, how full it is, with a chart of the two. */
async function ponds(also = ""): Promise<string> {
  const s = new XSheet("Ponds");
  s.line(1, 1, [{ v: "Pond" }, { v: "Litres" }, { v: "Full" }]);
  ["Upper", "Mill", "Lower"].forEach((p, i) => s.line(i + 2, 1, [{ v: p }, { v: 400 + 90 * i }]));
  const file = bookFile("Ponds.xlsx", [s]);
  expect((await runAo(["open", file], NO_RENDERER)).exit).toBe(0);
  const line = `chart: column "Ponds" · at E2:L18 · categories A2:A4 · series B2:B4 named B1 · series C2:C4 named C1, as line, on second axis${also}`;
  edit(part(file, "charts.md"), (t) => t.replace("(no charts)", `## Ponds\n${line}`));
  await save(file);
  return file;
}

const SHEET = "sheets/Ponds.md";
const filled = (file: string): void => edit(part(file, SHEET), (t) => `${t.trimEnd()}\nC2: 50%\nC3: 55%\nC4: 80%\n`);

/** The codes the chart holds: each series' beside its values, each value axis's and each series' labels'. */
function codes(file: string): { values: string[]; axes: string[]; labels: string[] } {
  const xml = chartXmlOf(file);
  const all = (re: RegExp): string[] => [...xml.matchAll(re)].map((m) => m[1] ?? "");
  return {
    values: all(/<c:val><c:numRef>.*?<c:formatCode>([^<]*)/gsu),
    axes: all(/<c:valAx>.*?<c:numFmt formatCode="([^"]*)"/gsu),
    labels: all(/<c:dLbls>.*?<c:numFmt formatCode="([^"]*)" sourceLinked="1"/gsu),
  };
}

describe("a workbook's chart, when its cells take another number format", () => {
  it("draws shares typed into cells that held nothing when it was made in per cent", async () => {
    const file = await ponds();
    expect(codes(file)).toMatchObject({ values: ["General", "General"], axes: ["General", "General"] });
    filled(file);
    await save(file);
    expect(codes(file)).toMatchObject({ values: ["General", "0%"], axes: ["General", "0%"] });
  });

  it("follows a format changed alone, and one taken off", async () => {
    const file = await ponds();
    filled(file);
    await save(file);
    edit(part(file, "format.md"), (t) => `${t.trimEnd()}\nB2:B4: number #,##0.0\nC2:C4: number 0.00\n`);
    await save(file);
    expect(codes(file)).toMatchObject({ values: ["#,##0.0", "0.00"], axes: ["#,##0.0", "0.00"] });
    edit(part(file, "format.md"), (t) => `${t.trimEnd()}\nC2:C4: number General\n`);
    await save(file);
    expect(codes(file)).toMatchObject({ values: ["#,##0.0", "General"], axes: ["#,##0.0", "General"] });
  });

  it("keeps the code its line gives the axis and the labels, and has both follow once that is taken off", async () => {
    const file = await ponds(" · data labels · values as #,##0");
    const tens = async (code: string): Promise<void> => {
      edit(part(file, "format.md"), (t) => `${t.trimEnd()}\nB2:B4: number ${code}\n`);
      await save(file);
    };
    await tens("0.0");
    expect(codes(file).values[0]).toBe("0.0");
    expect(codes(file).axes[0]).toBe("#,##0");
    expect(readFileSync(part(file, "charts.md"), "utf8")).toContain("values as #,##0");
    edit(part(file, "charts.md"), (t) => t.replace(" · values as #,##0", ""));
    await save(file);
    await tens("0.00");
    expect(codes(file).axes[0]).toBe("0.00");
    expect(codes(file).labels[0]).toBe("0.00");
  });
});
