// A workbook folder's saves: a new sheet's file is never lost and its line may carry a number; a range line writes
// every cell its row lines mark with an arrow; a range line or a look longer than one call takes is written whole; one
// line ao cannot write holds back no other; a line grown over more rows replaces its old line; text keeps its end
// spaces; rows go in at several places.
import { existsSync, readdirSync, readFileSync, writeFileSync } from "node:fs";
import { join } from "node:path";
import { afterEach, describe, expect, it } from "vitest";
import { runAo } from "./cli.ts";
import { copied, removeCopies } from "./testing/files.ts";
import { TASKS } from "./testing/tasks.ts";

afterEach(removeCopies);

const budget = (): string =>
  copied(join(TASKS, "q-budget-new-department/authored.xlsx"), "Budget.xlsx");
const NO_RENDERER = { PATH: "" };
const folderPath = (file: string, path: string): string => join(`${file}.ao`, path);
const folderFile = (file: string, path: string): string =>
  readFileSync(folderPath(file, path), "utf8");
function editFile(file: string, path: string, edit: (lines: string[]) => string[]): void {
  writeFileSync(folderPath(file, path), edit(folderFile(file, path).split("\n")).join("\n"));
}
async function reopened(file: string, path: string): Promise<string> {
  const copy = copied(file, "copy.xlsx");
  await runAo(["open", copy], NO_RENDERER);
  return folderFile(copy, path);
}
const rowLines = (text: string): string[] => text.split("\n").filter((l) => /^\d+ \|/u.test(l));

describe("a workbook folder's save", () => {
  it("keeps a new sheet's file as written when the save could not make the sheet", async () => {
    const file = budget();
    await runAo(["open", file], NO_RENDERER);
    editFile(file, "book.md", (lines) => [...lines.filter((l) => l !== ""), "Notes · frozen at row 1", ""]);
    writeFileSync(folderPath(file, "sheets/Notes.md"), "A1: Assumptions checked\n");
    const saved = await runAo(["save", file], NO_RENDERER);
    expect(saved.exit).toBe(1);
    expect(saved.text).toContain("sheets/Notes.md: Notes: waits for book.md line");
    expect(existsSync(folderPath(file, "sheets/Notes.md"))).toBe(true);
    expect(folderFile(file, "sheets/Notes.md")).toBe("A1: Assumptions checked\n");
  });

  it("adds a sheet from a new line of book.md, numbered or not, and fills it from its file", async () => {
    const file = budget();
    await runAo(["open", file], NO_RENDERER);
    editFile(file, "book.md", (lines) => [...lines.filter((l) => l !== ""), "5. Notes", ""]);
    writeFileSync(
      folderPath(file, "sheets/Notes.md"),
      "A1: Assumptions checked\nB2: =Summary!G11\n",
    );
    const saved = await runAo(["save", file], NO_RENDERER);
    expect(saved.exit).toBe(0);
    expect(await reopened(file, "book.md")).toContain("5. Notes");
    const notes = await reopened(file, "sheets/Notes.md");
    expect(notes).toContain("A1: Assumptions checked");
    expect(notes).toMatch(/B2: =Summary!G11 → \$[\d,.]{4,}/u);
  });

  it("writes a new range line into every cell its row lines mark with an arrow, over the values they held", async () => {
    const file = budget();
    await runAo(["open", file], NO_RENDERER);
    // Staff's FTE column E holds typed values; the agent gives it a formula and marks each row's cell with an arrow.
    editFile(file, "sheets/Staff.md", (lines) => [
      ...lines.map((l) => {
        const cells = l.split(" | ");
        if (!/^\d+$/u.test(cells[0] ?? "") || Number(cells[0]) < 5) return l;
        cells[5] = "→";
        return cells.join(" | ");
      }),
      "E5:E59: =0.5",
    ]);
    const saved = await runAo(["save", file], NO_RENDERER);
    expect(saved.exit).toBe(0);
    const again = await reopened(file, "sheets/Staff.md");
    expect(again).toContain("E5:E59: =0.5");
    expect(rowLines(again).find((l) => l.startsWith("5 |"))).toContain(" | $165,000 | → 0.50 | ");
  });

  it("writes a range line longer than one call of the tools takes, every cell", async () => {
    const file = budget();
    await runAo(["open", file], NO_RENDERER);
    editFile(file, "sheets/Assumptions.md", (lines) => [
      ...lines.filter((l) => l !== ""),
      "E1:E4500: =ROW()*2",
      "",
    ]);
    const saved = await runAo(["save", file], NO_RENDERER);
    expect(saved.exit).toBe(0);
    expect(saved.text).not.toContain("Not written");
    const again = await reopened(file, "sheets/Assumptions.md");
    expect(again).toMatch(/\b8998 \| 9000\n/u);
  });

  it("sets a look over more cells than one call of the tools takes, every cell", async () => {
    const at = "q2-register-additions/crown-corporation-documents-tabled-in-parliament.xlsx";
    const file = copied(join(TASKS, at), "Register.xlsx");
    await runAo(["open", file], NO_RENDERER);
    const italic = (text: string): number =>
      text.split("\n").filter((l) => /\bitalic\b/u.test(l)).length;
    const before = italic(folderFile(file, "format.md"));
    editFile(file, "format.md", (lines) =>
      lines.flatMap((l) => (l.startsWith("## ") ? [l, "A1:L1200: italic"] : [l])),
    );
    const saved = await runAo(["save", file], NO_RENDERER);
    expect(saved.exit).toBe(0);
    expect(saved.text).not.toContain("Not written");
    expect(italic(await reopened(file, "format.md"))).toBeGreaterThan(before);
  });

  it("sets the look of the cells a save fills on a new sheet, over more cells than one call takes", async () => {
    const file = budget();
    await runAo(["open", file], NO_RENDERER);
    editFile(file, "book.md", (lines) => [...lines.filter((l) => l !== ""), "Rows", ""]);
    writeFileSync(folderPath(file, "sheets/Rows.md"), "A1:A3000: =ROW()\nB1:B3000: =ROW()*2\n");
    editFile(file, "format.md", (lines) => [...lines, "## Rows", "A1:B3000: bold", ""]);
    const saved = await runAo(["save", file], NO_RENDERER);
    expect(saved.text).not.toContain("Not written");
    expect(saved.exit).toBe(0);
    expect(await reopened(file, "format.md")).toMatch(/^A1:B3000: bold$/mu);
  });

  it("writes the other lines of a save when one holds a formula ao cannot write, and names that one", async () => {
    const file = budget();
    await runAo(["open", file], NO_RENDERER);
    editFile(file, "sheets/Assumptions.md", (lines) => [
      ...lines.filter((l) => l !== ""),
      "E1: Checked",
      "E2: =SORT(B2:B4)",
      "E3: 7",
      "",
    ]);
    const saved = await runAo(["save", file], NO_RENDERER);
    expect(saved.exit).toBe(1);
    expect(saved.text).toMatch(/E2 \(empty\) → =SORT\(B2:B4\): not written, since its answer fills several cells/u);
    expect(saved.text).not.toMatch(/E1 \(empty\) → Checked: not written/u);
    const again = await reopened(file, "sheets/Assumptions.md");
    expect(again).toContain("E1: Checked");
    expect(again).toContain("E3: 7");
  });

  it("takes a range line written over more rows, and its look's line, as the same lines grown", async () => {
    const file = budget();
    await runAo(["open", file], NO_RENDERER);
    const grow = (l: string): string => l.replace(/^H5:H59: /u, "H5:H62: ");
    editFile(file, "sheets/Staff.md", (lines) => lines.map(grow));
    editFile(file, "format.md", (lines) => lines.map(grow));
    const saved = await runAo(["save", file], NO_RENDERER);
    expect(saved.text).toContain("H60:H62 filled with");
    expect(saved.text).not.toContain("Not written");
    expect(saved.exit).toBe(0);
  });

  it("empties a cell its column's formula fills where that formula shows nothing", async () => {
    const file = budget();
    await runAo(["open", file], NO_RENDERER);
    editFile(file, "sheets/Staff.md", (lines) =>
      lines.map((l) => (l.startsWith("G5:G59: ") ? 'G5:G59: =IF(D5>0,"","")' : l)),
    );
    expect((await runAo(["save", file], NO_RENDERER)).exit).toBe(0);
    const row = rowLines(folderFile(file, "sheets/Staff.md")).find((l) => l.startsWith("10 |"));
    expect(row?.split(" | ")[7]).toBe("→");
    const emptied = (row ?? "")
      .split(" | ")
      .map((x, k) => (k === 7 ? "" : x))
      .join(" | ");
    editFile(file, "sheets/Staff.md", (lines) => lines.map((l) => (l === row ? emptied : l)));
    const saved = await runAo(["save", file], NO_RENDERER);
    expect(saved.text).not.toContain("Not written");
    expect(saved.exit).toBe(0);
    const again = rowLines(await reopened(file, "sheets/Staff.md")).find((l) =>
      l.startsWith("10 |"),
    );
    expect(again?.split(" | ")[7]).toBe("");
  });

  it("shows text with spaces at its ends as text kept as text, and writes it trimmed when the ' goes", async () => {
    const file = copied(join(TASKS, "q-expenses-cleanup/authored.xlsx"), "Expenses.xlsx");
    await runAo(["open", file], NO_RENDERER);
    const path = readdirSync(folderPath(file, "sheets"))
      .map((n) => `sheets/${n}`)
      .find((p) => folderFile(file, p).includes("| 'Travel  |"));
    expect(path).toBeDefined();
    const at = path ?? "";
    const row = rowLines(folderFile(file, at)).find((l) => l.includes("| 'Travel  |")) ?? "";
    editFile(file, at, (lines) =>
      lines.map((l) => (l === row ? l.replace("| 'Travel  |", "| Travel |") : l)),
    );
    const saved = await runAo(["save", file], NO_RENDERER);
    expect(saved.exit).toBe(0);
    const n = row.split(" |")[0] ?? "";
    const again = rowLines(await reopened(file, at)).find((l) => l.startsWith(`${n} |`));
    expect(again).toContain("| Travel |");
  });

  it("names a note whose author alone was changed, which a save keeps", async () => {
    const file = budget();
    await runAo(["open", file], NO_RENDERER);
    editFile(file, "sheets/Assumptions.md", (lines) =>
      lines.map((l) => l.replace(/^( {2}note on \w+ by ).*?(: )/u, "$1Someone Else$2")),
    );
    const saved = await runAo(["save", file], NO_RENDERER);
    expect(saved.exit).toBe(1);
    expect(saved.text).toContain("a note keeps the name of who wrote it");
  });

  it("makes a new workbook with ao new, laid out to be filled and saved as any other", async () => {
    const dir = budget().replace(/Budget\.xlsx$/u, "");
    const file = join(dir, "Plan.xlsx");
    const made = await runAo(["new", file], NO_RENDERER);
    expect(made.exit).toBe(0);
    expect(made.text).toMatch(/^Made Plan\.xlsx, a new workbook\./u);
    const sheet = folderFile(file, "book.md").split("\n")[1]?.replace(/^1\. /u, "") ?? "";
    writeFileSync(folderPath(file, `sheets/${sheet}.md`), "A1: Cost\nB1: 1,200\nB2: =B1*2\n");
    expect((await runAo(["save", file], NO_RENDERER)).exit).toBe(0);
    expect(await reopened(file, `sheets/${sheet}.md`)).toContain("B2: =B1*2 → 2,400");
  });

  it("inserts rows at several places of a table in one save, each where its line stands", async () => {
    const file = budget();
    await runAo(["open", file], NO_RENDERER);
    const rows = rowLines(folderFile(file, "sheets/Staff.md"));
    const [a, b] = [rows[3] ?? "", rows[20] ?? ""];
    editFile(file, "sheets/Staff.md", (lines) =>
      lines.flatMap((l) =>
        l === a
          ? [l, "+ | REQ-X1 | Analyst | Finance | 50,000 | 1 | 2027-03-01"]
          : l === b
            ? [l, "+ | REQ-X2 | Engineer | Engineering | 90,000 | 1 | 2027-04-01"]
            : [l],
      ),
    );
    const saved = await runAo(["save", file], NO_RENDERER);
    expect(saved.exit).toBe(0);
    const again = rowLines(await reopened(file, "sheets/Staff.md"));
    const at = (id: string): number => again.findIndex((l) => l.includes(`| ${id} |`));
    expect(at("REQ-X1")).toBe(4);
    expect(at("REQ-X2")).toBe(22);
    expect(again[at("REQ-X2")]).toMatch(/→ 4 \| → \$/u);
  });
});
