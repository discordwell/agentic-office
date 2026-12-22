// A state that stands in another state's colour once a save is written, as "Blue" does typed over an Amber of a table
// whose states are each filled: the save leaves the colour and says whose it is, with the line that gives the cell its
// own, and the file's faults hold it until it is gone. A Word table and a sheet's list.
import { readFileSync, writeFileSync } from "node:fs";
import { join } from "node:path";
import { afterEach, describe, expect, it } from "vitest";
import { XSheet } from "@agentic-office/bench/generator/xlsx";
import { runAo } from "./cli.ts";
import { bookFile } from "./testing/books.ts";
import { bodyLines, editBody, removeCopies } from "./testing/files.ts";
import { SAVES } from "./testing/lists.ts";
import { wordFile } from "./testing/word.ts";

afterEach(removeCopies);

const FILLS: Readonly<Record<string, string>> = { Red: "C0392B", Amber: "F6B26B", Green: "6AA84F" };
const JOBS = [
  ["Drain", "Red"],
  ["Gutter", "Amber"],
  ["Porch", "Red"],
  ["Fence", "Amber"],
  ["Shed", "Green"],
] as const;

const cell = (text: string, fill = ""): string =>
  `<w:tc><w:tcPr><w:tcW w:w="2000" w:type="dxa"/>${fill === "" ? "" : `<w:shd w:val="clear" w:color="auto" w:fill="${fill}"/>`}</w:tcPr><w:p><w:r><w:t>${text}</w:t></w:r></w:p></w:tc>`;
const jobsTable = (): string => {
  const rows = [cell("Job") + cell("State"), ...JOBS.map(([job, state]) => cell(job) + cell(state, FILLS[state]))];
  return wordFile(
    "Works.docx",
    `<w:p><w:r><w:t>Works this month</w:t></w:r></w:p><w:tbl><w:tblPr><w:tblW w:w="4000" w:type="dxa"/></w:tblPr><w:tblGrid><w:gridCol w:w="2000"/><w:gridCol w:w="2000"/></w:tblGrid>${rows.map((r) => `<w:tr>${r}</w:tr>`).join("")}</w:tbl><w:p/>`,
  );
};
type Edit = (text: string) => string;
async function wordSaved(file: string, edit: Edit, flags: readonly string[] = []): Promise<string> {
  await runAo(["open", file], {});
  editBody(file, (lines) => edit(lines.join("\n")).split("\n"));
  return (await runAo(["save", file, ...flags], {})).text;
}
const closed = async (file: string): Promise<string> => (await runAo(["close", file], {})).text;

describe.each(SAVES)("a state of a Word table no other row has, $how", ({ flags }) => {
  it("stays in the old state's colour, and the save says whose it is", async () => {
    const file = jobsTable();
    const said = await wordSaved(file, (t) => t.replace("Gutter | [shaded F6B26B] Amber", "Gutter | [shaded F6B26B] Blue"), flags);
    expect(bodyLines(file).join("\n")).toContain("Gutter | [shaded F6B26B] Blue |");
    expect(said).toContain(
      '"Blue" stands in F6B26B, which is "Amber" in this table: [shaded RRGGBB] on its line gives it a colour of its own',
    );
  });
});

describe("a state in another's colour in a Word table", () => {
  it("is held against the file after a save of other lines, and no more once it has its own", async () => {
    const file = jobsTable();
    await wordSaved(file, (t) => t.replace("[shaded F6B26B] Amber", "[shaded F6B26B] Blue"));
    await wordSaved(file, (t) => t.replace("Works this month", "Works in May"));
    expect(await closed(file)).toContain('"Blue" in the row of "Gutter": stands in F6B26B, which is "Amber" in this table');
    const mended = jobsTable();
    await wordSaved(mended, (t) => t.replace("[shaded F6B26B] Amber", "[shaded F6B26B] Blue"));
    await wordSaved(mended, (t) => t.replace("[shaded F6B26B] Blue", "[shaded 3D85C6] Blue"));
    expect(await closed(mended)).not.toContain("stands in");
  });

  it("is said of a new row whose line was copied with another state's fill", async () => {
    const said = await wordSaved(jobsTable(), (t) =>
      t.replace(/(\n[^\n]*Shed \|[^\n]*)/u, "$1\n| Paint | [shaded 6AA84F] Red |"),
    );
    expect(said).toContain(
      '"Red" stands in 6AA84F, which is "Green" in this table: [shaded C0392B] on its line gives it its own',
    );
  });

  it.each([
    ["that says the old state still", (t: string) => t.replace("[shaded F6B26B] Amber", "[shaded F6B26B] Amber, parts late")],
    ["given to every row of the old one", (t: string) => t.replaceAll("[shaded F6B26B] Amber", "[shaded F6B26B] At risk")],
    ["with a fill of its own on its line", (t: string) => t.replace("[shaded F6B26B] Amber", "[shaded 3D85C6] Blue")],
  ])("is not said of a state %s", async (_, edit) => {
    expect(await wordSaved(jobsTable(), edit)).not.toContain("stands in");
  });
});

const jobsBook = (): string => {
  const s = new XSheet("Jobs");
  s.line(1, 1, [{ v: "Job" }, { v: "State" }]);
  JOBS.forEach(([job, state], k) => s.line(k + 2, 1, [{ v: job }, { v: state, s: { fill: FILLS[state] ?? "" } }]));
  return bookFile("Jobs.xlsx", [s]);
};
const NO_RENDERER = { PATH: "" };
async function bookSaved(file: string, sheet: Edit, format: Edit = (t) => t): Promise<string> {
  await runAo(["open", file], NO_RENDERER);
  for (const [path, edit] of [["sheets/Jobs.md", sheet], ["format.md", format]] as const) {
    const at = join(`${file}.ao`, path);
    writeFileSync(at, edit(readFileSync(at, "utf8")));
  }
  return (await runAo(["save", file], NO_RENDERER)).text;
}

describe("a state in another's colour in a sheet's list", () => {
  it("stays in it, and the save says whose it is by the cell's number after the save", async () => {
    const said = await bookSaved(jobsBook(), (t) => t.replace("Fence | Amber", "Fence | Blue").replace(/^2 \| Drain.*\n/mu, ""));
    expect(said).toContain(
      'B4: "Blue" stands in F6B26B, which is "Amber" in its list: `B4: fill RRGGBB` in format.md gives it a colour of its own',
    );
  });

  it("is held against the file after a save of other cells, and no more once it has its own", async () => {
    const file = jobsBook();
    await bookSaved(file, (t) => t.replace("Gutter | Amber", "Gutter | Blue"));
    await bookSaved(file, (t) => t.replace("Drain | Red", "Drains | Red"));
    expect(await closed(file)).toContain('sheet "Jobs", B3 "Blue": stands in F6B26B, which is "Amber" in its list');
    const mended = jobsBook();
    await bookSaved(mended, (t) => t.replace("Gutter | Amber", "Gutter | Blue"));
    await bookSaved(mended, (t) => t, (t) => `${t}\n## Jobs\nB3: fill 3D85C6\n`);
    expect(await closed(mended)).not.toContain("stands in");
  });

  it("is said of a new row that a line of format.md puts in the look of the row above", async () => {
    const said = await bookSaved(
      jobsBook(),
      (t) => t.replace(/^(6 \| Shed .*\n)/mu, "$1+ | Paint | Red\n"),
      (t) => `${t}\n## Jobs\nB7: like B6\n`,
    );
    expect(said).toContain(
      'B7: "Red" stands in 6AA84F, which is "Green" in its list: `B7: like B2` in format.md gives it its own',
    );
  });

  it.each([
    ["that says the old state still", (t: string) => t.replace("Gutter | Amber", "Gutter | Amber, parts late")],
    ["given to every row of the old one", (t: string) => t.replaceAll("| Amber", "| At risk")],
  ])("is not said of a state %s", async (_, edit) => {
    expect(await bookSaved(jobsBook(), edit)).not.toContain("stands in");
  });
});
