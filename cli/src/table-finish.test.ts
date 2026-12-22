// A table ao writes looks finished. Its columns of figures are right-aligned, the header cell too, so the digits line
// up; a table only edited, or cut and pasted, keeps its cells' own alignment. With no table and no table style of the
// document's to follow, its header row repeats on each page and is shaded light in the document's own colour, a
// neutral grey where it has none, and its cells have room above and below their text; a document's own table style
// wins.
import { rmSync } from "node:fs";
import { afterEach, describe, expect, it } from "vitest";
import { runAo } from "./cli.ts";
import { bodyLines, editBody, inserted, removeCopies, written } from "./testing/files.ts";
import { editStyles, mainXml, withStyles, wordFile } from "./testing/word.ts";

afterEach(removeCopies);

const para = (text: string, style?: string): string =>
  `<w:p>${style === undefined ? "" : `<w:pPr><w:pStyle w:val="${style}"/></w:pPr>`}<w:r><w:t xml:space="preserve">${text}</w:t></w:r></w:p>`;
const cell = (text: string, jc?: string): string =>
  `<w:tc><w:tcPr><w:tcW w:w="3000" w:type="dxa"/></w:tcPr><w:p>${jc === undefined ? "" : `<w:pPr><w:jc w:val="${jc}"/></w:pPr>`}<w:r><w:t>${text}</w:t></w:r></w:p></w:tc>`;
/** A table of these rows, its first a header row; `jc` aligns the cells of these columns, from 0. */
const table = (
  rows: readonly (readonly string[])[],
  jc: ReadonlyMap<number, string> = new Map(),
  style = "",
): string =>
  `<w:tbl><w:tblPr>${style === "" ? "" : `<w:tblStyle w:val="${style}"/>`}<w:tblW w:w="0" w:type="auto"/></w:tblPr><w:tblGrid>${'<w:gridCol w:w="3000"/>'.repeat(rows[0]?.length ?? 0)}</w:tblGrid>${rows
    .map(
      (r, i) =>
        `<w:tr>${i === 0 ? "<w:trPr><w:tblHeader/></w:trPr>" : ""}${r.map((t, k) => cell(t, jc.get(k))).join("")}</w:tr>`,
    )
    .join("")}</w:tbl>`;

/** The file's tables: each a list of rows, each row its cells' markup. */
function tablesOf(file: string): string[][][] {
  const tables = [...mainXml(file).matchAll(/<w:tbl>[\s\S]*?<\/w:tbl>/gu)].map((m) => m[0]);
  return tables.map((t) =>
    [...t.matchAll(/<w:tr\b[\s\S]*?<\/w:tr>/gu)].map((r) =>
      [...r[0].matchAll(/<w:tc>[\s\S]*?<\/w:tc>/gu)].map((c) => c[0]),
    ),
  );
}
/** Whether each column's cells, row by row, are right-aligned. */
const rightIn = (rows: readonly (readonly string[])[]): boolean[][] =>
  rows.map((r) => r.map((c) => /<w:jc w:val="(right|end)"\/>/u.test(c)));
const fillOf = (c: string): string | null =>
  /<w:shd [^>]*w:fill="([0-9A-Fa-f]{6})"/u.exec(c)?.[1] ?? null;
const channels = (hex: string): number[] =>
  [0, 2, 4].map((k) => Number.parseInt(hex.slice(k, k + 2), 16));

async function saved(file: string, edit: (lines: string[]) => string[]): Promise<void> {
  expect((await runAo(["open", file], {})).exit).toBe(0);
  editBody(file, edit);
  const out = await runAo(["save", file], {});
  expect(out.exit, out.text).toBe(0);
}

const FIGURES = [
  "| Fair | Ground | Stalls | Takings | Opens |",
  "| Kite day | Upper common | 14 | £2,310 | 10:00 am |",
  "| Apple market | Mill yard | 9 | £18,075.50 | 9:30 am |",
  "| Kite festival | Top field | 120 | (£640) | 6:00 pm |",
  "| Total |  | 143 | £19,745.50 |  |",
];

describe("a table ao writes", () => {
  it("right-aligns its columns of figures, header cells too, and leaves words, times and blanks as they are", async () => {
    const file = wordFile("Fairs.docx", [para("The fairs this year."), para("Thanks.")].join(""));
    await saved(file, inserted("The fairs this year.", ...FIGURES));
    const [rows = []] = tablesOf(file);
    expect(rightIn(rows)).toEqual(
      Array.from({ length: 5 }, () => [false, false, true, true, false]),
    );
  });

  it("right-aligns a column of amounts with words in one's place, and no column of numbers among names", async () => {
    const file = wordFile("Boat costs.docx", [para("What the boats cost."), para("Thanks.")].join(""));
    await saved(
      file,
      inserted(
        "What the boats cost.",
        "| Work | Cost | Berth |",
        "| New sails | £1,310 | 4 |",
        "| Varnish | £95 | 12 |",
        "| Rope | Covered by grant | Slipway |",
      ),
    );
    const [rows = []] = tablesOf(file);
    expect(rightIn(rows)).toEqual(Array.from({ length: 4 }, () => [false, true, false]));
  });

  it("with nothing of the document's to follow, has a header row that repeats, shaded a light neutral grey, and room in its cells", async () => {
    const file = wordFile("Rota.docx", [para("Who is on when."), para("Thanks.")].join(""));
    await saved(
      file,
      inserted("Who is on when.", "| Day | Lead |", "| Monday | Talia |", "| Friday | Elias |"),
    );
    const [rows = []] = tablesOf(file);
    const fills = (rows[0] ?? []).map(fillOf);
    const grey = channels(fills[0] ?? "FFFFFF");
    expect({
      repeats: /<w:tblHeader\/>/u.test(/<w:tr\b[\s\S]*?<\/w:tr>/u.exec(mainXml(file))?.[0] ?? ""),
      shaded: fills.every((f) => f !== null && f === fills[0]),
      neutral: new Set(grey).size === 1,
      light: grey.every((v) => v >= 0xc0 && v < 0xff),
      bodyPlain: rows
        .slice(1)
        .flat()
        .every((c) => fillOf(c) === null),
    }).toEqual({ repeats: true, shaded: true, neutral: true, light: true, bodyPlain: true });
    const margins = /<w:tblCellMar>([\s\S]*?)<\/w:tblCellMar>/u.exec(mainXml(file))?.[1] ?? "";
    const side = (s: string): number =>
      Number(new RegExp(`<w:${s} w:w="(\\d+)"`, "u").exec(margins)?.[1] ?? 0);
    expect([side("top") > 0, side("bottom") > 0]).toEqual([true, true]);
  });

  it("shades its header row light in the colour of the document's headings", async () => {
    const file = wordFile(
      "Report.docx",
      [para("Results", "Heading1"), para("The scores."), para("Thanks.")].join(""),
    );
    editStyles(file, (xml) =>
      xml.replace(
        /(<w:style [^>]*w:styleId="Heading1"[\s\S]*?<w:rPr>)/u,
        '$1<w:color w:val="1F4E79"/>',
      ),
    );
    expect(mainXml(file, "/word/styles.xml")).toContain("1F4E79");
    await saved(
      file,
      inserted("The scores.", "| Team | Score |", "| Reds | 31 |", "| Blues | 28 |"),
    );
    const [rows = []] = tablesOf(file);
    const [r, g, b] = channels(fillOf(rows[0]?.[0] ?? "") ?? "000000");
    expect({
      light: [r, g, b].every((v) => (v ?? 0) >= 0xc0),
      navy: (b ?? 0) > (g ?? 0) && (g ?? 0) > (r ?? 0),
    }).toEqual({ light: true, navy: true });
  });

  it("takes the document's own table style, and no shade or room of its own", async () => {
    const file = wordFile(
      "Ledger.docx",
      [
        para("Before."),
        table(
          [
            ["Item", "Note"],
            ["Rope", "Spare"],
          ],
          new Map(),
          "HouseTable",
        ),
        para("After."),
      ].join(""),
    );
    withStyles(
      file,
      '<w:style w:type="table" w:customStyle="1" w:styleId="HouseTable"><w:name w:val="House Table"/><w:tblPr><w:tblBorders><w:top w:val="single" w:sz="8" w:space="0" w:color="333333"/></w:tblBorders></w:tblPr></w:style>',
    );
    await saved(file, inserted("After.", "| Tool | Count |", "| Saw | 2 |", "| Rake | 5 |"));
    const xml = /<w:tbl>[\s\S]*?<\/w:tbl>/gu;
    const added = [...mainXml(file).matchAll(xml)].map((m) => m[0])[1] ?? "";
    expect({
      style: /<w:tblStyle w:val="HouseTable"\/>/u.test(added),
      shade: /<w:shd /u.test(added),
      room: /<w:tblCellMar>/u.test(added),
    }).toEqual({ style: true, shade: false, room: false });
  });

  it("whose header cells the model shades adds no shade of its own to that row, and its receipt says what they hold", async () => {
    const file = wordFile("Rota.docx", [para("Who is on."), para("Where."), para("End.")].join(""));
    expect((await runAo(["open", file], {})).exit).toBe(0);
    editBody(file, (lines) =>
      inserted(
        "Where.",
        "| [shaded FFC000] Room | Seats |",
        "| Hall | 120 |",
        "| Annex | 40 |",
      )(
        inserted(
          "Who is on.",
          "| [shaded 1F3864] Day | [shaded 1F3864] Lead |",
          "| Monday | Talia |",
          "| Friday | Elias |",
        )(lines),
      ),
    );
    const out = await runAo(["save", file], {});
    expect(out.exit, out.text).toBe(0);
    const [who = [], where = []] = tablesOf(file);
    expect({
      who: (who[0] ?? []).map(fillOf),
      where: (where[0] ?? []).map(fillOf),
      said: [...out.text.matchAll(/header row is shaded (\w+)/gu)].map((m) => m[1]),
    }).toEqual({ who: ["1F3864", "1F3864"], where: ["FFC000", null], said: ["1F3864"] });
  });

  it("counts as figures only quantities: a leading zero, years, section numbers and a code's header keep a column as identifiers", async () => {
    const file = wordFile("Branches.docx", [para("Our branches."), para("Thanks.")].join(""));
    await saved(
      file,
      inserted(
        "Our branches.",
        "| Branch | Area | Season | Para | Ref | Members | Share |",
        "| North | 02134 | 2025 | 2.9 | 120 | 1,200 | 12% |",
        "| South | 90210 | 2026 | 2.10 | 121 | 35 | 7.5% |",
        "| East | 10115 | 2027 | 10.3 | 122 | 410 | 100% |",
      ),
    );
    const [rows = []] = tablesOf(file);
    expect(rightIn(rows)).toEqual(
      Array.from({ length: 4 }, () => [false, false, false, false, false, true, true]),
    );
  });

  it("shades its header row grey where the headings' colour would not show on white paper", async () => {
    const file = wordFile(
      "Report.docx",
      [para("Results", "Heading1"), para("The scores."), para("Thanks.")].join(""),
    );
    // White words on a dark band, as a banner heading is set.
    editStyles(file, (xml) =>
      xml.replace(
        /(<w:style [^>]*w:styleId="Heading1"[\s\S]*?<w:keepLines\/>)([\s\S]*?<w:rPr><w:b\/>)/u,
        '$1<w:shd w:val="clear" w:color="auto" w:fill="1F3864"/>$2<w:color w:val="FFFFFF"/>',
      ),
    );
    expect(mainXml(file, "/word/styles.xml")).toContain('<w:color w:val="FFFFFF"/>');
    await saved(
      file,
      inserted("The scores.", "| Team | Score |", "| Reds | 31 |", "| Blues | 28 |"),
    );
    const [rows = []] = tablesOf(file);
    const fill = channels(fillOf(rows[0]?.[0] ?? "") ?? "FFFFFF");
    const lum = (v: number): number => {
      const c = v / 255;
      return c <= 0.03928 ? c / 12.92 : ((c + 0.055) / 1.055) ** 2.4;
    };
    const [r = 255, g = 255, b = 255] = fill;
    const black = (0.2126 * lum(r) + 0.7152 * lum(g) + 0.0722 * lum(b) + 0.05) / 0.05;
    expect({
      grey: new Set(fill).size === 1,
      shows: fill.every((v) => v < 0xff),
      readable: black >= 4.5,
    }).toEqual({ grey: true, shows: true, readable: true });
  });

  it("takes a table style the template defines and no table uses yet, and no shade, room or alignment of its own", async () => {
    const file = wordFile("Report.docx", [para("Costs follow."), para("End.")].join(""));
    withStyles(
      file,
      '<w:style w:type="table" w:customStyle="1" w:styleId="HouseGrid"><w:name w:val="House Grid"/><w:basedOn w:val="TableNormal"/><w:tblPr><w:tblBorders><w:top w:val="single" w:sz="8" w:space="0" w:color="1F3864"/><w:bottom w:val="single" w:sz="8" w:space="0" w:color="1F3864"/></w:tblBorders></w:tblPr></w:style>',
    );
    await saved(
      file,
      inserted(
        "Costs follow.",
        "| Item | Units | Cost |",
        "| Paint | 12 | £96.00 |",
        "| Brushes | 4 | £18.40 |",
      ),
    );
    const added = /<w:tbl>[\s\S]*?<\/w:tbl>/u.exec(mainXml(file))?.[0] ?? "";
    const [rows = []] = tablesOf(file);
    expect({
      style: /<w:tblStyle w:val="HouseGrid"\/>/u.test(added),
      shade: /<w:shd /u.test(added),
      room: /<w:tblCellMar>/u.test(added),
      right: rightIn(rows).flat().some(Boolean),
    }).toEqual({ style: true, shade: false, room: false, right: false });
  });

  it("rewritten with another column count, right-aligns its figures", async () => {
    const file = wordFile(
      "Costs.docx",
      [
        para("Costs."),
        table([
          ["Item", "Note"],
          ["[Item]", "[0]"],
        ]),
        para("End."),
      ].join(""),
    );
    await saved(file, (lines) => {
      const rows = lines.filter((l) => /^\{[0-9a-z]{6}\} \|/u.test(l));
      const [head, body] = rows;
      return lines.flatMap((l) =>
        l === head
          ? [`${l.slice(0, 9)}| Item | Units | Cost |`]
          : l === body
            ? [`${l.slice(0, 9)}| Paint | 12 | £96.00 |`, "| Brushes | 4 | £18.40 |"]
            : [l],
      );
    });
    const [rows = []] = tablesOf(file);
    expect(rightIn(rows)).toEqual([
      [false, true, true],
      [false, true, true],
      [false, true, true],
    ]);
  });
});

describe("a table only edited, or cut and pasted", () => {
  const LEDGER = [
    ["Item", "Count", "Note"],
    ["Rope", "1,200", "Spare"],
    ["Tarp", "35", "Torn"],
  ];

  it("keeps its cells' alignment when a figure changes", async () => {
    const file = wordFile("Stock.docx", [para("Stock."), table(LEDGER), para("End.")].join(""));
    await saved(file, (lines) => lines.map((l) => l.replace("1,200", "1,250")));
    const [rows = []] = tablesOf(file);
    expect(rightIn(rows).flat().some(Boolean)).toBe(false);
  });

  it("keeps each cell's own alignment where it moves to", async () => {
    const file = wordFile(
      "Stock.docx",
      [
        para("Stock."),
        table(LEDGER, new Map([[2, "center"]])),
        ...[1, 2, 3, 4, 5, 6].map((k) => para(`Note ${k}.`)),
        para("End."),
      ].join(""),
    );
    await saved(file, (lines) => {
      const moved = lines.filter((l) => l.includes("⟦table") || /^\{[0-9a-z]{6}\} \|/u.test(l));
      const rest = lines.filter((l) => !moved.includes(l));
      const at = rest.findIndex((l) => l.includes("Note 6."));
      return [...rest.slice(0, at + 1), ...moved, ...rest.slice(at + 1)];
    });
    const xml = mainXml(file);
    expect(xml.indexOf("Note 6.")).toBeLessThan(xml.indexOf("<w:tbl>"));
    const [rows = []] = tablesOf(file);
    expect({
      figures: rightIn(rows).flat().some(Boolean),
      centred: rows.map((r) => /<w:jc w:val="center"\/>/u.test(r[2] ?? "")),
    }).toEqual({ figures: false, centred: [true, true, true] });
  });

  it("is said in the style its line then shows, a new file's default as that", async () => {
    const file = written("Quoits.docx", new Uint8Array());
    rmSync(file);
    await runAo(["new", file], {});
    editBody(file, (ls) => ["Who is on when.", "| Day | Shift |", "| Friday | early |", ...ls.slice(1)]);
    const out = await runAo(["save", file], {});
    expect(out.text).toContain(
      `has the document's default table style, "Table Grid", and single 0.5 pt #BFBFBF lines on every side`,
    );
    expect(out.text).not.toContain("no table style");
    expect(bodyLines(file).find((l) => l.includes("⟦table"))).toMatch(/ · Table Grid⟧$/u);
  });
});
