// The FY27 stormwater fixture: the committed file is what its table builds, and its cells hold the totals, counts
// and rows it is designed to hold. Every expected value below is written from that design, not read from the table.
import { readFileSync } from "node:fs";
import { describe, expect, it } from "vitest";
import { buildFy27, fy27Parts } from "./fy27-stormwater.build.ts";

interface Cell {
  readonly f: string | null;
  readonly v: string | null;
  readonly s: boolean;
}
function cellsOf(xml: string, strings: readonly string[]): Map<string, Cell> {
  const out = new Map<string, Cell>();
  for (const m of xml.matchAll(/<c r="([A-Z]+\d+)"([^>]*?)(?:\/>|>(.*?)<\/c>)/gu)) {
    const attrs = m[2] ?? "";
    const body = m[3] ?? "";
    const f = /<f[^>]*>(.*?)<\/f>|<f [^>]*\/>/u.exec(body);
    const raw = /<v>(.*?)<\/v>/u.exec(body)?.[1] ?? null;
    const shared = attrs.includes('t="s"');
    const v = shared && raw !== null ? (strings[Number(raw)] ?? null) : raw;
    out.set(m[1] ?? "", { f: f === null ? null : (f[1] ?? "(shared)"), v, s: shared });
  }
  return out;
}

const { parts } = fy27Parts();
const strings = [...(parts.get("xl/sharedStrings.xml") ?? "").matchAll(/<t>(.*?)<\/t>/gu)].map(
  (m) => (m[1] ?? "").replaceAll("&amp;", "&"),
);
const lines = cellsOf(parts.get("xl/worksheets/sheet1.xml") ?? "", strings);
const rates = cellsOf(parts.get("xl/worksheets/sheet2.xml") ?? "", strings);
const num = (c: Map<string, Cell>, at: string): number => Number(c.get(at)?.v);
const column = (letter: string): Cell[] =>
  Array.from({ length: 207 }, (_, i) => lines.get(`${letter}${i + 5}`)).filter(
    (c) => c !== undefined,
  );

describe("fy27-stormwater.xlsx", () => {
  it("is the file its table builds", () => {
    const committed = readFileSync(new URL("./fy27-stormwater.xlsx", import.meta.url));
    expect(Buffer.compare(committed, Buffer.from(buildFy27()))).toBe(0);
  });

  it("holds its column totals", () => {
    const sum = (letter: string) =>
      column(letter).reduce((n, c) => n + (c.v === null ? 0 : Number(c.v)), 0);
    expect([sum("C"), sum("D")]).toEqual([4_812_300, 5_104_950]);
    expect([num(lines, "C212"), num(lines, "D212"), num(lines, "E212")]).toEqual([
      4_812_300, 5_104_950, 292_650,
    ]);
    expect((num(lines, "F212") * 100).toFixed(1)).toBe("6.1");
    expect([lines.get("C212")?.f, lines.get("D212")?.f, lines.get("F212")?.f]).toEqual([
      "SUM(C5:C211)",
      "SUM(D5:D211)",
      "E212/C212",
    ]);
    expect(num(lines, "H2")).toBe(207);
    expect(num(rates, "B11")).toBe(1);
  });

  it("holds its counts, its two gaps and its one typed percentage", () => {
    const funds = column("A").map((c) => c.v);
    const count = (f: string) => funds.filter((x) => x === f).length;
    expect([count("General"), count("Water"), count("Sewer"), count("Storm")]).toEqual([
      61, 48, 52, 46,
    ]);
    expect(new Set(column("B").map((c) => c.v)).size).toBe(207);
    expect(column("D").filter((c) => c.v !== null)).toHaveLength(205);
    expect([lines.get("D88")?.v, lines.get("D141")?.v]).toEqual([null, null]);
    expect([lines.get("F87")?.f, lines.get("F87")?.v]).toEqual([null, "0.042"]);
    const formulas = [...lines.values(), ...rates.values()].filter((c) => c.f !== null);
    expect(formulas).toHaveLength(419);
    expect([...lines.values()].filter((c) => c.v !== null)).toHaveLength(1_255);
    const storm = column("A").flatMap((c, i) => (c.v === "Storm" ? [i + 5] : []));
    expect(Math.max(...storm)).toBe(186);
    expect(lines.get("B186")?.v).toBe("Bioswale upkeep");
    expect(column("B").filter((c) => c.v?.includes("Old Mill") === true)).toHaveLength(2);
  });

  it("holds rows 5 to 9 and 84 to 90 and the rates as written", () => {
    const rows: readonly (readonly [number, string, string, number, number | null])[] = [
      [5, "General", "Street sweeping", 412_300, 431_000],
      [6, "Water", "Hydrant flushing", 88_000, 91_500],
      [7, "Water", "Main breaks, emergency", 240_000, 252_000],
      [8, "Sewer", "Lift station power", 61_750, 64_200],
      [9, "Storm", "Inlet cleaning", 55_000, 58_300],
      [84, "Sewer", "Manhole lining", 120_000, 126_000],
      [85, "Sewer", "Odor control", 18_400, 19_000],
      [86, "Sewer", "Flow monitoring", 33_000, 34_650],
      [87, "Sewer", "Inflow study", 50_000, 52_100],
      [88, "Sewer", "Grease outreach", 12_000, null],
      [89, "Storm", "Outfall repair", 74_000, 77_700],
      [90, "Storm", "Culvert survey", 21_500, 22_575],
    ];
    for (const [r, fund, line, c, d] of rows)
      expect([
        lines.get(`A${r}`)?.v,
        lines.get(`B${r}`)?.v,
        num(lines, `C${r}`),
        d === null ? null : num(lines, `D${r}`),
      ]).toEqual([fund, line, c, d]);
    expect([num(rates, "C4"), num(rates, "C5")]).toEqual([6.5, 0.03]);
    expect([7, 8, 9, 10].map((r) => [rates.get(`A${r}`)?.v, num(rates, `B${r}`)])).toEqual([
      ["General", 0.4],
      ["Water", 0.25],
      ["Sewer", 0.2],
      ["Storm", 0.15],
    ]);
  });

  it("holds exactly 15 parts, with the note, the chart and the two names", () => {
    expect(parts.size).toBe(15);
    expect(parts.get("xl/comments1.xml")).toContain('ref="B140"');
    expect(parts.get("xl/charts/chart1.xml")).toContain("Rates!$A$7:$A$10");
    expect(parts.get("xl/charts/chart1.xml")).toContain("Rates!$B$7:$B$10");
    expect(parts.get("xl/workbook.xml")).toContain(
      '<definedName name="BaseFee">Rates!$C$4</definedName>',
    );
    expect(parts.get("xl/workbook.xml")).toContain(
      '<definedName name="FundList">Rates!$A$7:$A$10</definedName>',
    );
  });
});
