// A workbook's chart whose figures are text draws no bar: the drawing of a workbook's session says so from the page, the
// chart's title over its category labels and nothing in a colour between them, whether the labels are read one by one
// or, as far apart as words of a line drawn out to both edges, as one line. Seen through a converter that answers with
// the page LibreOffice draws of such a chart.
import { readFileSync, writeFileSync } from "node:fs";
import { dirname, join } from "node:path";
import type { OfficeConverter } from "@agentic-office/contracts/render";
import { pathsOf, readHost } from "@agentic-office/host/state";
import { afterEach, describe, expect, it } from "vitest";
import { runAo } from "./cli.ts";
import { limitOf } from "./limit.ts";
import { aoPorts } from "./ports.ts";
import { removeCopies, written } from "./testing/files.ts";
import { textPdf } from "./testing/page-files.ts";
import { openSheetTurn } from "./xlsx/engine.ts";

afterEach(removeCopies);

const EMPTY = 'the chart "Boats a month" shows no bar, line or area on this page';

/** A workbook with a column chart of boats a month, its figures typed as text. */
async function book(months: readonly string[]): Promise<string> {
  const file = join(dirname(written("seed.txt", new Uint8Array())), "Boats.xlsx");
  expect((await runAo(["new", file], { PATH: "" })).exit).toBe(0);
  const rows = months.flatMap((m, i) => [`A${i + 2}: ${m}`, `B${i + 2}: '${12 + i}`]);
  writeFileSync(join(`${file}.ao`, "sheets/Sheet1.md"), `${["A1: Month", "B1: Boats", ...rows].join("\n")}\n`);
  const charts = join(`${file}.ao`, "charts.md");
  const last = months.length + 1;
  const line = `chart: column "Boats a month" · at A8:H24 · categories A2:A${last} · series B2:B${last} named B1`;
  writeFileSync(charts, `${readFileSync(charts, "utf8").replace("(no charts)", "").trimEnd()}\n## Sheet1\n${line}\n`);
  const saved = await runAo(["save", file], { PATH: "" });
  expect(saved.exit, saved.text).toBe(0);
  return file;
}

const at = (x: number, y: number, size: number, text: string): string => `BT /F1 ${size} Tf ${x} ${y} Td (${text}) Tj ET`;

/** The page as LibreOffice draws it: the title, the value axis's figures, the labels at `places`, and `marks`. */
const page = (months: readonly string[], places: readonly number[], marks: string): Uint8Array =>
  textPdf([
    {
      lines: ["Month Boats"],
      draw: [
        "0.85 G 51 431 390 226 re S 0 g",
        at(165, 625, 14, "Boats a month"),
        ...["0", "2", "4", "6"].map((n, i) => at(64, 441 + 52 * i, 12, n)),
        ...months.map((m, i) => at(places[i] ?? 0, 431, 12, m)),
        marks,
      ].join("\n"),
    },
  ]);

const MONTHS = ["May", "June", "July", "August"];
const EVEN = [107, 195, 286, 366];
const UNEVEN = [107, 180, 300, 366];

/** What the drawing says of its pages, where the converter answers with this page. */
async function drawn(months: readonly string[], places: readonly number[], marks = ""): Promise<string> {
  const p = pathsOf(await book(months));
  const host = readHost(p);
  if (host === null) throw new Error("the workbook's folder is not open");
  const pdf = page(months, places, marks);
  const converter: OfficeConverter = { convert: (_, target) => Promise.resolve({ ok: true, target, pdf }) };
  const limit = limitOf({});
  const ports = aoPorts({}, null, limit, converter);
  try {
    const turn = openSheetTurn(p, host, ports, limit);
    const said = await turn.s.docRender({ doc: host.file }, turn.call(), { images: false });
    if (!("output" in said)) throw new Error(JSON.stringify(said));
    return said.output.notes.map((n) => n.text).join("\n");
  } finally {
    await ports.close();
  }
}

describe("the drawing of a workbook's column chart", () => {
  it.each([
    ["one by one", MONTHS, UNEVEN],
    ["as one line", MONTHS, EVEN],
    ["as one line, some the start of others", ["Oar", "Oars", "Oarlock", "Oarsman"], [107, 187, 273, 374]],
  ] as const)("names it where it draws no bar, its labels read %s", async (_, months, places) => {
    expect(await drawn(months, places)).toContain(EMPTY);
  });

  it("says nothing of it where a bar is drawn over its labels", async () => {
    expect(await drawn(MONTHS, EVEN, "0.27 0.45 0.77 rg 107 443 24 120 re f")).not.toContain("shows no bar");
  });

  it("takes no line of other words for its labels", async () => {
    expect(await drawn(["May", "June", "July", "of August"], EVEN.slice(0, 1), at(64, 400, 12, "In May June was full"))).not.toContain("shows no bar");
  });
});
