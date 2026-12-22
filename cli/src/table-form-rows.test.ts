// A new table of labels with blanks to fill in is a form: it has no header row, its label column is as wide as its
// longest label, and the answers have the rest. A first row of empty cells is no header row either. A new line under a
// new table stands off it: as far as the lines under the document's other tables do, else by its style's space after.
import { afterEach, describe, expect, it } from "vitest";
import { runAo } from "./cli.ts";
import { editBody, inserted, removeCopies } from "./testing/files.ts";
import { mainXml, wordFile } from "./testing/word.ts";

afterEach(removeCopies);

const para = (text: string, props = ""): string =>
  `<w:p>${props === "" ? "" : `<w:pPr>${props}</w:pPr>`}<w:r><w:t xml:space="preserve">${text}</w:t></w:r></w:p>`;
const LINES = `<w:tblBorders>${["top", "left", "bottom", "right", "insideH", "insideV"].map((s) => `<w:${s} w:val="single" w:sz="8" w:space="0" w:color="77A08C"/>`).join("")}</w:tblBorders>`;
const cell = (text: string, fill: string): string =>
  `<w:tc><w:tcPr><w:tcW w:w="4000" w:type="dxa"/>${fill === "" ? "" : `<w:shd w:val="clear" w:color="auto" w:fill="${fill}"/>`}</w:tcPr>${para(text)}</w:tc>`;
/** The document's own table: a header row with a fill, its lines on it. */
const PRICES = `<w:tbl><w:tblPr><w:tblW w:w="8000" w:type="dxa"/>${LINES}</w:tblPr><w:tblGrid><w:gridCol w:w="4000"/><w:gridCol w:w="4000"/></w:tblGrid><w:tr><w:trPr><w:tblHeader/></w:trPr>${cell("Room", "D5E8DC")}${cell("Fee", "D5E8DC")}</w:tr><w:tr>${cell("Kitchen", "")}${cell("Four pounds", "")}</w:tr></w:tbl>`;
const FORM = ["| Name of the group | |", "| Contact | |", "| Days wanted | |", "| What the room is for | |"];

const lastTable = (path: string): string => [...mainXml(path).matchAll(/<w:tbl>[\s\S]*?<\/w:tbl>/gu)].at(-1)?.[0] ?? "";
const facts = (xml: string): { header: boolean; shaded: boolean; widths: number[] } => ({
  header: xml.includes("<w:tblHeader/>"),
  shaded: xml.includes("<w:shd "),
  widths: [...xml.matchAll(/<w:gridCol w:w="(\d+)"/gu)].map((m) => Number(m[1]) / 20),
});
async function saved(path: string, edit: (lines: string[]) => string[]): Promise<string> {
  await runAo(["open", path], {});
  editBody(path, edit);
  const out = await runAo(["save", path], {});
  expect(out.exit, out.text).toBe(0);
  return out.text;
}
const paragraphWith = (path: string, words: string): string =>
  mainXml(path).split("</w:p>").find((p) => p.includes(words))?.split(/<w:p[ >]/u).at(-1) ?? "";
const spaceBefore = (path: string, words: string): number =>
  Number(/<w:spacing [^>]*w:before="(\d+)"/u.exec(paragraphWith(path, words))?.[1] ?? 0) / 20;

describe("a new table of labels with blanks to fill in", () => {
  it.each([
    ["in a file with no table", ""],
    ["after a table with a header row", `${PRICES}${para("Pay at the door.")}`],
  ])("has no header row and gives its answers the room, %s", async (_, before) => {
    const path = wordFile("booking.docx", `${before}${para("Fill in every box.")}${para("Thank you.")}`);
    const said = await saved(path, inserted("Fill in every box.", ...FORM));
    const { header, shaded, widths } = facts(lastTable(path));
    expect({ header, shaded }).toEqual({ header: false, shaded: false });
    const [label = 0, answer = 0] = widths;
    // "What the room is for" at 11 pt is about 100 pt wide, and its cell's margins 11 pt.
    expect(label).toBeGreaterThan(100);
    expect(label).toBeLessThan(150);
    expect(answer).toBeGreaterThan(2 * label);
    expect(said).toContain("no header row, as its rows are labels with blanks to fill in");
    expect(mainXml(path).includes(`w:color="77A08C"`)).toBe(before !== "");
  });

  it("is one too with a form field in each blank's place, and not where its first row names the column of them", async () => {
    const path = wordFile("booking.docx", `${para("Fill in every box.")}${para("And tick:")}${para("Thank you.")}`);
    await saved(path, (lines) =>
      inserted("And tick:", "| Job | Done |", "| Sweep the floor | ⟦check box ☐⟧ |")(
        inserted(
          "Fill in every box.",
          '| Name of the group | ⟦control "Its full name"⟧ |',
          '| Day | ⟦control "Pick the day" · date⟧ |',
          "| Keys | ⟦check box ☐⟧ Yes ⟦check box ☐⟧ No |",
        )(lines),
      ),
    );
    const [form = "", jobs = ""] = mainXml(path).match(/<w:tbl>[\s\S]*?<\/w:tbl>/gu) ?? [];
    expect(facts(form)).toMatchObject({ header: false, shaded: false });
    const [label = 0, answer = 0] = facts(form).widths;
    expect(answer).toBeGreaterThan(2 * label);
    expect(facts(jobs)).toMatchObject({ header: true, shaded: true });
  });

  it("is one too with two labels a row, and keeps a header row its line asks for", async () => {
    const path = wordFile("booking.docx", `${para("Fill in every box.")}${para("And sign:")}${para("Thank you.")}`);
    await saved(path, inserted("Fill in every box.", "| Group | | Contact | |", "| Days wanted | | Paid | |"));
    const { header, widths } = facts(lastTable(path));
    expect(header).toBe(false);
    expect((widths[1] ?? 0) > (widths[0] ?? 0) && (widths[3] ?? 0) > (widths[2] ?? 0)).toBe(true);
    await saved(path, inserted("And sign:", "[header row] ⟦table⟧", "| Signed | |", "| Dated | |"));
    expect(facts(lastTable(path)).header).toBe(true);
  });

  it("is not one where its first row names every column", async () => {
    const path = wordFile("booking.docx", `${para("Who came.")}${para("Thank you.")}`);
    await saved(path, inserted("Who came.", "| Name | Signed |", "| | |", "| | |"));
    expect(facts(lastTable(path)).header).toBe(true);
  });
});

it("a new table whose first row is empty has no header row", async () => {
  const path = wordFile("grid.docx", `${para("Stamps go here.")}${para("Thank you.")}`);
  const said = await saved(path, inserted("Stamps go here.", "| | | |", "| | | |"));
  const { header, shaded, widths } = facts(lastTable(path));
  expect({ header, shaded }).toEqual({ header: false, shaded: false });
  expect(new Set(widths.map(Math.round)).size).toBe(1);
  expect(said).toContain("no header row, as its first row holds no words");
});

describe("a new line under a new table", () => {
  const SPACED = '<w:spacing w:after="200"/>';
  it("stands off it by its style's space after where the document has no other table", async () => {
    const path = wordFile("note.docx", `${para("What we have.")}${para("The end.")}`);
    const said = await saved(path, inserted("What we have.", "| Tool | Place |", "| Whistle | Drawer |", "Ask first."));
    expect(spaceBefore(path, "Ask first.")).toBe(8);
    expect(said).toContain("to stand off the table: [8 pt before] on body.md line");
    expect(said).not.toContain("look words you did not write");
  });

  it("stands as far off it as the line under the document's own table does", async () => {
    for (const [own, want] of [['<w:spacing w:before="240"/>', 12], ["", 0]] as const) {
      const path = wordFile("note.docx", `${para("Fees.", SPACED)}${PRICES}${para("Pay at the door.", own)}${para("The end.")}`);
      await saved(path, inserted("Pay at the door.", "| Tool | Place |", "| Whistle | Drawer |", "Ask first."));
      expect(spaceBefore(path, "Ask first.")).toBe(want);
    }
  });

  it("keeps the space its own line gives", async () => {
    const path = wordFile("note.docx", `${para("What we have.")}${para("The end.")}`);
    await saved(path, inserted("What we have.", "| Tool | Place |", "| Whistle | Drawer |", "[3 pt before] Ask first."));
    expect(spaceBefore(path, "Ask first.")).toBe(3);
  });
});
