// A new table that names what a table of the document shows looks like that table: its lines, also where they stand on
// the table with no style or on its cells, its header row's fill, its cells' margins and its rows' heights. Its receipt
// names the table and says the lines the page shows. In a file made with ao new --like the table it looks like is that
// file's.
import { dirname, join } from "node:path";
import { afterEach, describe, expect, it } from "vitest";
import { runAo } from "./cli.ts";
import { bodyLines, editBody, inserted, removeCopies } from "./testing/files.ts";
import { mainXml, wordFile } from "./testing/word.ts";

afterEach(removeCopies);

const BLUE = "8FA9C4";
const FILL = "E3ECF4";
const edges = (sides: readonly string[], line: string): string => sides.map((s) => `<w:${s} ${line}/>`).join("");
const LINE = `w:val="single" w:sz="6" w:space="0" w:color="${BLUE}"`;
const OUTER = ["top", "left", "bottom", "right"];
/** A table's own lines and cell margins, as LibreOffice and a web page write them: no style named. */
const OWN = `<w:tblBorders>${edges([...OUTER, "insideH", "insideV"], LINE)}</w:tblBorders><w:tblCellMar><w:top w:w="80" w:type="dxa"/><w:left w:w="150" w:type="dxa"/><w:bottom w:w="80" w:type="dxa"/><w:right w:w="150" w:type="dxa"/></w:tblCellMar>`;
const ON_CELLS = `<w:tcBorders>${edges(OUTER, LINE)}</w:tcBorders>`;
const HEIGHT = '<w:trHeight w:val="560" w:hRule="atLeast"/>';

const para = (text: string): string => `<w:p><w:r><w:t xml:space="preserve">${text}</w:t></w:r></w:p>`;
const cell = (text: string, look: string): string =>
  `<w:tc><w:tcPr><w:tcW w:w="3200" w:type="dxa"/>${look}</w:tcPr>${para(text)}</w:tc>`;
interface Looks {
  readonly table?: string;
  readonly cells?: string;
  readonly fill?: boolean;
}
const table = (rows: readonly (readonly string[])[], { table: own = "", cells = "", fill = true }: Looks): string =>
  `<w:tbl><w:tblPr><w:tblW w:w="6400" w:type="dxa"/>${own}</w:tblPr><w:tblGrid><w:gridCol w:w="3200"/><w:gridCol w:w="3200"/></w:tblGrid>${rows
    .map(
      (r, i) =>
        `<w:tr><w:trPr>${HEIGHT}${i === 0 ? "<w:tblHeader/>" : ""}</w:trPr>${r
          .map((t) => cell(t, `${cells}${i === 0 && fill ? `<w:shd w:val="clear" w:color="auto" w:fill="${FILL}"/>` : ""}`))
          .join("")}</w:tr>`,
    )
    .join("")}</w:tbl>`;
const TOOLS = [
  ["Tool", "Kept in"],
  ["Mallet", "Barn"],
  ["Ladder", "Loft"],
];
const file = (looks: Looks, before = ""): string =>
  wordFile("tools.docx", `${para("What we lend.")}${before}${table(TOOLS, looks)}${para("Ask at the desk.")}`);

/** The document's last table, or its only one. */
const lastTable = (path: string): string => [...mainXml(path).matchAll(/<w:tbl>[\s\S]*?<\/w:tbl>/gu)].at(-1)?.[0] ?? "";
/** What draws the table: its own lines and margins, its rows' heights, and its first and last cells' lines and fill. */
function drawn(xml: string): Record<string, unknown> {
  const rows = [...xml.matchAll(/<w:tr>[\s\S]*?<\/w:tr>|<w:tr [\s\S]*?<\/w:tr>/gu)].map((m) => m[0]);
  const cellOf = (row: string | undefined): string => /<w:tcPr>[\s\S]*?<\/w:tcPr>/u.exec(row ?? "")?.[0] ?? "";
  const part = (of: string, name: string): string =>
    (new RegExp(`<w:${name}>[\\s\\S]*?</w:${name}>`, "u").exec(of) ?? new RegExp(`<w:${name} [^>]*/>`, "u").exec(of))?.[0] ?? "";
  return {
    lines: part(xml, "tblBorders"),
    margins: part(xml, "tblCellMar"),
    heights: [...new Set(rows.map((r) => part(r, "trHeight")))],
    header: rows.map((r) => r.includes("<w:tblHeader/>")),
    fills: rows.map((r) => /w:fill="([0-9A-F]{6})"/u.exec(cellOf(r))?.[1] ?? null),
    cellLines: rows.map((r) => part(cellOf(r), "tcBorders")),
  };
}

const NEW = ["| Tool | Kept in |", "| Bucket | Porch |", "| Broom | Attic |"];
/** The table's line as the folder shows it, its anchor taken off, as an agent copies it. */
const shownLine = (path: string, k = 0): string =>
  (bodyLines(path).filter((l) => l.includes("⟦table"))[k] ?? "").replace(/^\{\w+\} /u, "");
async function saved(path: string, edit: (lines: string[]) => string[]): Promise<string> {
  editBody(path, edit);
  const out = await runAo(["save", path], {});
  expect(out.exit, out.text).toBe(0);
  return out.text.split("\n").find((l) => l.includes("the new table")) ?? "";
}
const LINES = `single 0.75 pt #${BLUE} lines on every side`;

describe("a new table that names what the document's table shows", () => {
  it.each([
    ["its lines on the table", { table: OWN }],
    ["its lines on its cells", { cells: ON_CELLS }],
  ] as const)("looks like it, with %s", async (_, looks) => {
    const path = file(looks);
    await runAo(["open", path], {});
    const anchor = /^\{(\w+)\} .*⟦table/mu.exec(bodyLines(path).join("\n"))?.[1] ?? "none";
    const said = await saved(path, inserted("Ask at the desk.", "More of them:", shownLine(path), ...NEW, "The end."));
    expect(drawn(lastTable(path))).toEqual(drawn(table(TOOLS, looks)));
    expect(said).toContain(LINES);
    expect(said).toContain(`the look of table {${anchor}}`);
    expect(said).not.toContain("no borders");
  });

  it("looks like it too with rows alone, and says the lines that stand on its cells", async () => {
    for (const looks of [{ table: OWN }, { cells: ON_CELLS }]) {
      const path = file(looks);
      await runAo(["open", path], {});
      const said = await saved(path, inserted("Ask at the desk.", "More of them:", ...NEW, "The end."));
      expect(drawn(lastTable(path))).toEqual(drawn(table(TOOLS, looks)));
      expect(said).toContain(LINES);
    }
  });

  it("has every row as high as that table's where the header row's line is copied with its height", async () => {
    const path = file({ table: OWN });
    await runAo(["open", path], {});
    const lines = bodyLines(path);
    const at = lines.findIndex((l) => l.includes("⟦table"));
    const copied = lines.slice(at, at + 2).map((l) => l.replace(/^\{\w+\} /u, ""));
    expect(copied[1]).toContain("[height at least 9.9 mm]");
    await saved(path, inserted("Ask at the desk.", "More of them:", ...copied, ...NEW.slice(1), "The end."));
    const heights = [...lastTable(path).matchAll(/<w:trHeight w:val="(\d+)"/gu)].map((m) => Math.round(Number(m[1]) / 20));
    expect(heights).toEqual([28, 28, 28]);
  });

  it("takes the table whose line it copies, where one with no lines shows the same style", async () => {
    const bare = table([["Lent by", "Seen by"], ["", ""]], { fill: false, table: `<w:tblBorders>${edges([...OUTER, "insideH", "insideV"], 'w:val="nil"')}</w:tblBorders>` });
    const path = file({ table: OWN }, `${bare}${para("The tools.")}`);
    await runAo(["open", path], {});
    await saved(path, inserted("What we lend.", "More of them:", shownLine(path, 1), ...NEW, "And so:"));
    const [first = ""] = [...mainXml(path).matchAll(/<w:tbl>[\s\S]*?<\/w:tbl>/gu)].map((m) => m[0]);
    expect(drawn(first)).toEqual(drawn(table(TOOLS, { table: OWN })));
  });
});

describe("a new table in a file made like another", () => {
  it.each([
    ["its lines on the table", { table: OWN }],
    ["its lines on its cells", { cells: ON_CELLS }],
  ] as const)("looks like that file's tables, with %s", async (_, looks) => {
    const source = file(looks);
    const path = join(dirname(source), "more.docx");
    expect((await runAo(["new", path, "--like", source], {})).exit).toBe(0);
    const said = await saved(path, (ls) => {
      const end = ls.findIndex((l) => l.includes("⟦end of the document⟧"));
      return [...ls.slice(0, end), "More of them:", ...NEW, "The end.", ...ls.slice(end)];
    });
    expect(drawn(lastTable(path))).toEqual(drawn(table(TOOLS, looks)));
    expect(said).toContain(LINES);
    expect(said).toContain("the look of the tables of the file this one was made like");
    expect(mainXml(path)).not.toContain("Mallet");
  });
});
