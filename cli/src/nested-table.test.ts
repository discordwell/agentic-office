// A table in a table's cell, as a tool other than Word writes it: the cell shows ⟦table⟧ where it sits, and its own
// line and rows follow its row's line, indented. Its words are edited and its rows added and deleted as any table's,
// directly and tracked; a save of nothing, or of edits elsewhere, leaves its XML as it was.
import { readFileSync } from "node:fs";
import { join } from "node:path";
import { afterEach, describe, expect, it } from "vitest";
import { runAo } from "./cli.ts";
import { bodyLines, editBody, inserted, reopenedLines, removeCopies } from "./testing/files.ts";
import { bytesOf, nestedTables, rota, ROTA } from "./testing/nested.ts";
import { mainXml } from "./testing/word.ts";

afterEach(removeCopies);

/** The words of XML as Accept All leaves them, or as Reject All does. */
const accepted = (xml: string): string =>
  xml.replace(/<w:del\b[^/>]*>.*?<\/w:del>/gu, "").replace(/<[^>]+>/gu, "");
const rejected = (xml: string): string =>
  xml
    .replace(/<w:ins\b[^/>]*>.*?<\/w:ins>/gu, "")
    .replace(/<[^>]+>/gu, "");
const rows = (xml: string): number => xml.match(/<w:tr>|<w:tr /gu)?.length ?? 0;
/** A line with its anchor as {}, and a table's look words taken out. */
const shape = (l: string): string =>
  l.replace(/^\{[0-9a-z]{6}\}/u, "{}").replace(/ \[[^\]]*\] ⟦table/u, " ⟦table");
const editRow = (file: string, from: string, to: string): void =>
  editBody(file, (ls) => ls.map((l) => (l.endsWith(from) ? l.replace(from, to) : l)));

describe("a table in a cell", () => {
  it("shows as ⟦table⟧ where it sits in its cell, its line and rows indented under its row", async () => {
    const file = rota("Rota.docx", ROTA);
    expect((await runAo(["open", file], {})).exit).toBe(0);
    const lines = bodyLines(file);
    const at = lines.findIndex((l) => l.includes("Gloves are in the shed."));
    expect(lines[at]).toMatch(
      /^\{[0-9a-z]{6}\} \| ⟦table⟧ ¶ \{[0-9a-z]{6}\} Gloves are in the shed\. \| ⟦table⟧ ¶ \{[0-9a-z]{6}\} Ask before you water\. \|$/u,
    );
    expect(lines.slice(at + 1, at + 10).map(shape)).toEqual([
      "{}     ⟦table · 3 rows × 3 columns · Table Grid⟧",
      "{}     | Day | Task | Hours |",
      "{}     | Tuesday | Beds | 9 to 12 |",
      "{}     | Saturday | Paths | 2 to 4 |",
      "{}     ⟦table · 3 rows × 3 columns · Table Grid⟧",
      "{}     | Day | Task | Hours |",
      "{}     | Wednesday | Compost | 8 to 10 |",
      "{}     | Sunday | Seeds | 1 to 3 |",
      "{} The gate code changes in May.",
    ]);
    const guide = readFileSync(join(`${file}.ao`, "README.md"), "utf8");
    expect(guide).toContain("A table in a cell is ⟦table⟧ there, its lines indented under its row");
  });

  it("a save of nothing leaves the file as it was, byte for byte", async () => {
    const file = rota("Rota.docx", ROTA);
    const before = bytesOf(file);
    await runAo(["open", file], {});
    const saved = await runAo(["save", file], {});
    expect(saved.exit).toBe(0);
    expect(bytesOf(file).equals(before)).toBe(true);
  });

  for (const track of [false, true])
    describe(track ? "tracked" : "direct", () => {
      const save = (file: string) => runAo(["save", file, ...(track ? ["--track"] : [])], {});

      it("is the table it was where the text is typed again without anchors, a word of it changed", async () => {
        const file = rota("Plot days.docx", ROTA);
        const [first] = nestedTables(file);
        await runAo(["open", file], {});
        editBody(file, (ls) => ls.map((l) => l.replace(/^\{\w+\} /u, "").replace("1 to 3", "1 to 4")));
        const saved = await save(file);
        expect(saved.exit, saved.text).toBe(0);
        const [same, second = ""] = nestedTables(file);
        expect(same).toBe(first);
        expect(accepted(second)).toBe("DayTaskHoursWednesdayCompost8 to 10SundaySeeds1 to 4");
      });

      it("a word changed on a row of the table in the cell is saved in that cell", async () => {
        const file = rota("Rota.docx", ROTA);
        const [, other] = nestedTables(file);
        await runAo(["open", file], {});
        editRow(file, "| Tuesday | Beds | 9 to 12 |", "| Tuesday | Beds | 9 to 1 |");
        const saved = await save(file);
        expect(saved.exit).toBe(0);
        const line = bodyLines(file).findIndex((l) => l.includes("Tuesday")) + 1;
        expect(saved.text).toContain(`body.md line ${line}:`);
        const [mine, theirs] = nestedTables(file);
        expect(accepted(mine ?? "")).toContain("Beds9 to 1Saturday");
        expect(rejected(mine ?? "")).toContain(track ? "Beds9 to 12Saturday" : "Beds9 to 1Saturday");
        expect(/<w:ins\b/u.test(mine ?? "")).toBe(track);
        expect(theirs).toBe(other);
        expect((await reopenedLines(file)).map(shape)).toContain(
          "{}     | Tuesday | Beds | 9 to 1 |",
        );
      });

      it("a row added under one of its rows is a new row of that table", async () => {
        const file = rota("Rota.docx", ROTA);
        const [, other] = nestedTables(file);
        await runAo(["open", file], {});
        editBody(file, inserted("| Tuesday | Beds | 9 to 12 |", "    | Thursday | Hedges | 10 to 11 |"));
        const saved = await save(file);
        expect(saved.exit).toBe(0);
        expect(saved.text).toContain('new row of the table: "Thursday | Hedges | 10 to 11"');
        const [mine, theirs] = nestedTables(file);
        expect(rows(mine ?? "")).toBe(4);
        expect(accepted(mine ?? "")).toContain("Beds9 to 12ThursdayHedges10 to 11Saturday");
        expect(/<w:trPr><w:ins\b/u.test(mine ?? "")).toBe(track);
        expect(theirs).toBe(other);
        const lines = bodyLines(file);
        const at = lines.findIndex((l) => l.includes("Tuesday"));
        expect(shape(lines[at + 1] ?? "")).toBe("{}     | Thursday | Hedges | 10 to 11 |");
      });

      it("a row's line deleted deletes that row of the table", async () => {
        const file = rota("Rota.docx", ROTA);
        const [, other] = nestedTables(file);
        await runAo(["open", file], {});
        editBody(file, (ls) => ls.filter((l) => !l.endsWith("| Saturday | Paths | 2 to 4 |")));
        const saved = await save(file);
        expect(saved.exit).toBe(0);
        expect(saved.text).toContain('deleted "Saturday | Paths | 2 to 4"');
        const [mine, theirs] = nestedTables(file);
        expect(accepted(mine ?? "")).not.toContain("Saturday");
        expect(rejected(mine ?? "").includes("Saturday")).toBe(track);
        expect(/<w:trPr><w:del\b/u.test(mine ?? "")).toBe(track);
        expect(theirs).toBe(other);
      });

      it("edits of the cell's paragraph, its row and the lines around leave the tables' XML as it was", async () => {
        const file = rota("Rota.docx", ROTA);
        const before = nestedTables(file);
        await runAo(["open", file], {});
        editBody(file, (ls) =>
          ls.map((l) =>
            l
              .replace("Gloves are in the shed.", "Gloves are in the green shed.")
              .replace("| Plot A |", "| Plot A, by the pond |")
              .replace("changes in May.", "changes in June."),
          ),
        );
        const saved = await save(file);
        expect(saved.exit).toBe(0);
        expect(accepted(mainXml(file))).toContain("Gloves are in the green shed.");
        expect(nestedTables(file)).toEqual(before);
      });
    });

  it("a row written at the margin after the tables' lines is a new row of the outer table", async () => {
    const file = rota("Rota.docx", ROTA);
    const before = nestedTables(file);
    await runAo(["open", file], {});
    editBody(file, inserted("| Sunday | Seeds | 1 to 3 |", "| Plot C | Plot D |"));
    const saved = await runAo(["save", file], {});
    expect(saved.exit).toBe(0);
    expect(nestedTables(file)).toEqual(before);
    const inner = nestedTables(file).reduce((n, t) => n + rows(t), 0);
    expect(rows(mainXml(file)) - inner).toBe(3);
    expect(accepted(mainXml(file))).toMatch(/Sunday.*Seeds.*1 to 3.*Ask before you water\..*Plot C.*Plot D/u);
    const lines = await reopenedLines(file);
    expect(shape(lines.find((l) => l.includes("Plot C")) ?? "")).toBe("{} | Plot C | Plot D |");
  });
});
