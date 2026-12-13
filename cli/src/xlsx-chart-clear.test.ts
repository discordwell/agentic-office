// A new chart sits clear: a chart line with no `at` goes where it covers no chart and no filled cell, and a save that
// places a chart over another chart or over filled cells names what it covers with a ⚑ in its receipt.
import { readFileSync, writeFileSync } from "node:fs";
import { join } from "node:path";
import { afterEach, describe, expect, it } from "vitest";
import { DEFAULT_LIMITS, openPackage, packageParts, partXml } from "@agentic-office/service/core";
import { writeXlsx, XSheet } from "@agentic-office/bench/generator/xlsx";
import { runAo } from "./cli.ts";
import { removeCopies, written } from "./testing/files.ts";

afterEach(removeCopies);

const NO_RENDERER = { PATH: "" };

/** Sheet "Kettles": kettles cast in copper and steel by three foundries (A1:C4), with a chart over E1:J14. */
function kettles(): Uint8Array {
  const s = new XSheet("Kettles");
  s.line(1, 1, [{ v: "Foundry" }, { v: "Copper" }, { v: "Steel" }]);
  const rows: [string, number, number][] = [
    ["Quarry", 40, 25],
    ["Mill", 32, 41],
    ["Ridge", 18, 22],
  ];
  rows.forEach(([f, c, st], i) => s.line(i + 2, 1, [{ v: f }, { v: c }, { v: st }]));
  s.chart = {
    title: "Copper kettles",
    from: [4, 0],
    to: [10, 14],
    series: [{ name: "Kettles!$B$1", cat: "Kettles!$A$2:$A$4", val: "Kettles!$B$2:$B$4" }],
    cache: [{ cat: rows.map((r) => r[0]), val: rows.map((r) => r[1]) }],
    fill: "4472C4",
  };
  return writeXlsx({ title: "Kettles", sheets: [s], names: [], date1904: false });
}

/** The chart line added to charts.md and saved: the receipt. */
async function added(file: string, line: string): Promise<string> {
  await runAo(["open", file], NO_RENDERER);
  const path = join(`${file}.ao`, "charts.md");
  writeFileSync(path, `${readFileSync(path, "utf8").trimEnd()}\n${line}\n`);
  return (await runAo(["save", file], NO_RENDERER)).text;
}

interface Frame {
  readonly left: number;
  readonly top: number;
  /** The column and row whose top left corner its frame ends at, from 0. */
  readonly right: number;
  readonly bottom: number;
}

/** Each chart frame of the sheet's drawing, from 0, its end corner exclusive. */
function frames(file: string): Frame[] {
  const opened = openPackage(new Uint8Array(readFileSync(file)), DEFAULT_LIMITS, ["spreadsheet"]);
  if (!opened.ok) throw new Error("the workbook does not open");
  const drawing = packageParts(opened.doc).find((p) =>
    /^\/xl\/drawings\/drawing\d+\.xml$/u.test(p.name),
  );
  const x = drawing === undefined ? undefined : partXml(opened.doc, drawing.name);
  if (x?.ok !== true) throw new Error("no drawing");
  const corner = (s: string): [number, number] => [
    Number(/<xdr:col>(\d+)<\/xdr:col>/u.exec(s)?.[1]),
    Number(/<xdr:row>(\d+)<\/xdr:row>/u.exec(s)?.[1]),
  ];
  return [...x.xml.text.matchAll(/<xdr:from>(.*?)<\/xdr:from><xdr:to>(.*?)<\/xdr:to>/gsu)].map(
    (m) => {
      const [left, top] = corner(m[1] ?? "");
      const [right, bottom] = corner(m[2] ?? "");
      return { left, top, right, bottom };
    },
  );
}

const apart = (a: Frame, b: Frame): boolean =>
  a.left >= b.right || b.left >= a.right || a.top >= b.bottom || b.top >= a.bottom;

describe("a chart line with no place", () => {
  it("goes where it covers neither the sheet's chart nor its table", async () => {
    const file = written("Kettles.xlsx", kettles());
    const receipt = await added(
      file,
      'chart: column "Steel kettles" · categories A2:A4 · series C2:C4 named C1',
    );
    const [old, made] = frames(file);
    if (old === undefined || made === undefined) throw new Error(`no new chart: ${receipt}`);
    const table = { left: 0, top: 0, right: 3, bottom: 4 };
    expect({ chart: apart(made, old), table: apart(made, table) }).toEqual({
      chart: true,
      table: true,
    });
    expect(receipt).not.toMatch(/⚑/u);
  });
});

describe("a chart placed over another chart or over filled cells", () => {
  it("is named with what it covers", async () => {
    const file = written("Kettles.xlsx", kettles());
    const receipt = await added(
      file,
      'chart: column "Steel kettles" · at E12:L26 · categories A2:A4 · series C2:C4 named C1',
    );
    expect(receipt).toMatch(
      /^- ⚑ Kettles chart 2 "Steel kettles" at E12:L26 lies over chart 1 "Copper kettles"[,:]/mu,
    );
  });

  it("names the filled cells it covers", async () => {
    const file = written("Kettles.xlsx", kettles());
    const receipt = await added(
      file,
      'chart: column "Steel kettles" · at B3:D18 · categories A2:A4 · series C2:C4 named C1',
    );
    expect(receipt).toMatch(
      /^- ⚑ Kettles chart 2 "Steel kettles" at B3:D18 lies over 4 filled cells in B3:C4[,:]/mu,
    );
    expect(receipt).not.toMatch(/lies over chart 1/u);
  });
});
