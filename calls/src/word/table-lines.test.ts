// What a table's own line and the [ ] in its cells set: the row that repeats, the space after the cells' paragraphs,
// the look of a new row under a header, of an empty cell and of a new table typed as a form.
import { describe, expect, it } from "vitest";
import { each } from "../testing/each.ts";
import { cell, file, grid, p, saved, under, written } from "../testing/word-folder.ts";
import { reviewed, turned } from "../testing/word-marks.ts";
import { partOf, word } from "../testing/word.ts";

const B = { look: "<w:b/>" };
const REPEATS = "<w:trPr><w:tblHeader/></w:trPr>";
/** Two halls and their state under a bold first row, `h` that row's properties, `pr` the table's. */
const halls = ({ pr = "", h = "", tc = "" } = {}): Uint8Array => file(p("Halls."), grid(pr, h + cell("Hall", { ...B, tc }) + cell("State", { ...B, tc }), cell("Yard") + cell("Wet"), cell("Loft") + cell("Dry")), p("End."));
/** The rows of the file's last table, each row's XML. */
const rowsOf = (f: Uint8Array): string[] => (partOf(f).match(/<w:tbl>.*<\/w:tbl>/su)?.[0] ?? "").match(/<w:tr>.*?<\/w:tr>/gsu) ?? [];
/** The space after each paragraph that holds words of the file's tables, by its words, "" for the style's. */
const spaces = (f: Uint8Array): string[] =>
  rowsOf(f).flatMap((r) => r.match(/<w:p>.*?<\/w:p>/gsu) ?? []).map((x) => `${x.replace(/<[^>]*>/gu, "")}: ${/<w:spacing [^>]*w:after="(\d+)"/u.exec(x)?.[1] ?? ""}`);
const cells = (n: string) => ["[widths 150 pt, 150 pt", `[cells ${n} pt after · widths 150 pt, 150 pt`] as const;

describe("a table's own line", () => {
  it("makes its first row repeat for header row, and stops it where the word goes, tracked too", () =>
    each([
      ["in its ⟦table⟧", ["⟦table · 3 rows", "⟦table · header row · 3 rows"]],
      ["in its [ ]", ["[widths 150 pt, 150 pt]", "[widths 150 pt, 150 pt · header row]"]],
    ] as const, async (_, pair) => {
      const s = await saved(halls(), written(pair));
      expect(rowsOf(s.file).map((r) => r.includes("<w:tblHeader/>"))).toEqual([true, false, false]);
      expect(rowsOf((await saved(s.file, written([" · header row", ""]))).file)[0]).not.toContain("<w:tblHeader/>");
      const r = await reviewed(halls(), written(pair));
      expect([r.accepted, r.rejected].map((x) => rowsOf(x.file)[0]?.includes("<w:tblHeader/>"))).toEqual([true, false]);
    }));
  it("counts its rows from their lines: a wrong count is said, and holds back nothing else", async () => {
    const s = await saved(halls(), written(["3 rows", "5 rows"], ["Yard", "Barn"]));
    expect([rowsOf(s.file)[1]?.includes("Barn"), /3 rows × 2 columns/u.test(s.told)]).toEqual([true, true]);
  });
  it("takes the lines of cells that draw their own off with the table's, and a rejection gives them back", async () => {
    const f = halls({ tc: '<w:tcBorders><w:top w:val="single" w:sz="8" w:space="0" w:color="auto"/></w:tcBorders>' });
    const drawn = (x: Uint8Array): number => partOf(x).replace(/<w:\w+PrChange.*?<\/w:\w+PrChange>/gsu, "").match(/<w:top w:val="single"/gu)?.length ?? 0;
    const none = written(["[widths", "[no lines · widths"]);
    expect(drawn((await saved(f, none)).file)).toBe(0);
    const r = await reviewed(f, none);
    expect([drawn(r.accepted.file), drawn(r.rejected.file)]).toEqual([0, 2]);
  });
});

describe("the space after the paragraphs of a table's cells", () => {
  it("is set by the table's line for each, the new ones of the save too, but one that says its own", async () => {
    for (const as of [{}, { tracked: true }]) {
      const s = await saved(halls(), (l) => under("| Yard", "| Attic | - Warm |")(written(cells("4"), ["| Yard | Wet |", "| Yard ¶ [2 pt after] Swept ¶ Locked | Wet |"])(l)), as);
      const now = as.tracked === undefined ? s.file : (await saved(s.file, turned("accept"))).file;
      expect(spaces(now)).toEqual(["Hall: 80", "State: 80", "Yard: 80", "Swept: 40", "Locked: 80", "Wet: 80", "Attic: 80", "Warm: 80", "Loft: 80", "Dry: 80"]);
    }
  });
  it("is one paragraph's alone where its [ ] in the cell says it, and changes with the word", async () => {
    const s = await saved(halls(), written(["| Wet |", "| [4 pt after] Wet |"]));
    expect(spaces(s.file).filter((x) => x.endsWith("80"))).toEqual(["Wet: 80"]);
    expect(spaces((await saved(s.file, written(["[4 pt after] Wet", "[2 pt after] Wet"]))).file)).toContain("Wet: 40");
  });
  it("goes with a column that the save adds", async () => {
    const s = await saved(halls(), (l) => written(cells("4"))(l).map((x) => x.replace(/^(\{\w+\} \|.*\|)$/u, "$1 New |")));
    expect(spaces(s.file).filter((x) => x.startsWith("New"))).toEqual(["New: 80", "New: 80", "New: 80"]);
  });
});

describe("a new row", () => {
  it("under a header row is like the rows of the body, by its shade, its bold and its repeating", async () => {
    const head = halls({ h: REPEATS, tc: '<w:shd w:val="clear" w:color="auto" w:fill="1F3864"/>' });
    const s = await saved(head, under("**Hall**", "| Barn | Cold |"));
    expect(rowsOf(s.file)[1]).not.toMatch(/tblHeader|1F3864|<w:b\/>/u);
    const alone = file(p("Halls."), grid("", REPEATS + cell("Hall", { ...B, tc: '<w:shd w:val="clear" w:color="auto" w:fill="1F3864"/>' })), p("End."));
    expect(rowsOf((await saved(alone, under("**Hall**", "| Barn |"))).file)[1]).not.toMatch(/tblHeader|1F3864|<w:b\/>/u);
  });
  it("typed as its sibling's line has its marks, breaks and looks", async () => {
    const f = file(p("Halls."), grid("", cell("Hall") + cell("x").replace(/<w:r>.*<\/w:r>/u, '<w:r><w:t>Dry</w:t><w:br/><w:t>since </w:t></w:r><w:r><w:rPr><w:i/></w:rPr><w:t>May</w:t></w:r>')), p("End."));
    const s = await saved(f, (l) => l.flatMap((x) => (x.includes("| Hall") ? [x, x.replace(/^\{\w+\} /u, "").replace("Hall", "Loft").replace("May", "June")] : [x])));
    const [one = "", two = ""] = rowsOf(s.file).map((r) => r.replace(/ xml:space="preserve"|<w:pPr><w:keepNext\/><\/w:pPr>/gu, ""));
    expect(two).toBe(one.replace("Hall", "Loft").replace("May", "June"));
  });
});

it("words typed in an empty cell take the face of its row, else of its column, else the table's most common", async () => {
  const at = (sz: string) => ({ look: `<w:sz w:val="${sz}"/>` });
  const size = async (...rows: string[]) => /<w:sz w:val="(\d+)"\/>(?:(?!<w:r>).)*New/su.exec(partOf((await saved(file(p("Halls."), grid("", ...rows), p("End.")), (l) => l.map((x) => x.replace(/\| {2}\|/u, "| New |")))).file))?.[1];
  expect(await size(cell("a", at("18")) + cell("b", at("18")), cell("c", at("30")) + cell(""))).toBe("30");
  expect(await size(cell("a", at("18")) + cell("b", at("30")), cell("c", at("18")) + cell("d", at("30")), cell("") + cell("")).then((x) => x ?? "none")).toMatch(/18|30/u);
  expect(await size(cell("a") + cell("b"), cell("c") + cell(""))).toBeUndefined();
});

describe("a table whose last row goes", () => {
  const four = (): Uint8Array => file(p("Halls."), grid("", ...["Hall", "Yard", "Loft"].map((t) => cell(t) + cell("Dry"))), p("End."));
  const keeps = (f: Uint8Array): boolean[] => rowsOf(f).map((r) => r.includes("<w:keepNext/>"));
  it("loses the keep that a save put on the row before, and has it back where the row stays", async () => {
    const more = await saved(four(), under("| Loft", "| Barn | Wet |"));
    expect(keeps(more.file)).toEqual([false, false, true, false]);
    const without = (l: string[]) => l.filter((x) => !x.includes("| Barn"));
    expect(keeps((await saved(more.file, without)).file)).toEqual([false, true, false]);
    const r = await reviewed(more.file, without);
    expect(keeps(r.rejected.file)).toEqual([false, false, true, false]);
  });
});

describe("a new table of labels with blanks to fill in", () => {
  const form = (...rows: string[]) => under("Hire form", "", ...rows, "", "Signed.");
  const made = async (...rows: string[]) => rowsOf((await saved(file(p("Hire form"), p("End.")), form(...rows))).file)[0] ?? "";
  it("has no header row, with a field in the blanks and two labels a row too", async () => {
    for (const rows of [["| Name of the boat |  |", "| Length over all |  |"], ['| Name | ⟦control "Name"⟧ |', '| Boat | ⟦control "Boat"⟧ |'], ["| Name |  | Boat |  |", "| Length |  | Berth |  |"]])
      expect(await made(...rows)).not.toMatch(/tblHeader|<w:shd/u);
  });
  it("has one where its first row names its columns, or its line asks for it", async () => {
    expect(await made("| Hall | State |", "| Yard |  |", "| Loft |  |")).toContain("<w:tblHeader/>");
    expect(await made("[header row] ⟦table⟧", "| Name of the boat |  |", "| Length over all |  |")).toContain("<w:tblHeader/>");
  });
  it("stands off the line under it, but where that line says its own space", async () => {
    const before = async (line: string) => /<w:spacing [^>]*w:before="(\d+)"[^>]*\/>(?:(?!<w:p>).)*Signed/su.exec(partOf((await saved(file(p("Hire form"), p("End.")), under("Hire form", "", "| Name |  |", "", line))).file))?.[1];
    expect([await before("Signed."), await before("[3 pt before] Signed.")]).toEqual(["160", "60"]);
  });
});

it("a new table that names what the document's shows looks like it", () =>
  each([
    ["with its style's name", "[Ledger] ⟦table⟧"],
    ["with its line copied", ""],
  ], async (_, typed) => {
    const styles = '<w:style w:type="table" w:customStyle="1" w:styleId="Ledger"><w:name w:val="Ledger"/><w:tblPr><w:tblBorders><w:top w:val="double" w:sz="6" w:space="0" w:color="C00000"/></w:tblBorders></w:tblPr></w:style>';
    const plain = grid("", cell("Oar") + cell("Rack"));
    const f = word(p("Halls.") + grid('<w:tblStyle w:val="Ledger"/>', cell("Hall", B) + cell("State", B), cell("Yard") + cell("Wet")) + p("Oars.") + plain + p("End."), { styles });
    const s = await saved(f, (l) => under("End.", "", typed === "" ? (l.find((x) => x.includes("⟦table")) ?? "").replace(/^\{\w+\} /u, "") : typed, "| Boat | Berth |", "| Skiff | 4 |", "")(l));
    expect(partOf(s.file).match(/<w:tblStyle w:val="Ledger"\/>/gu)).toHaveLength(2);
  }));
