// A `validation` line in format.md on cells no rule covers, giving a list's choices, makes a drop-down list there, as
// ECMA-376 gives dataValidation type="list" and as Excel writes one: the choices typed into formula1 as a quoted comma
// list, or the cells it reads. The next open shows it as a rule the sheet has. A typed choice with a comma or a quote,
// or typed choices past 255 characters, are refused naming a range of cells; a line of another kind is refused naming
// the list as the one kind a new line makes; and a list on cells another validation has is refused.
import { DEFAULT_LIMITS, openPackage, partXml } from "@agentic-office/service/core";
import { readFileSync, rmSync, writeFileSync } from "node:fs";
import { join } from "node:path";
import { afterEach, describe, expect, it } from "vitest";
import { runAo } from "./cli.ts";
import { copied, removeCopies, written } from "./testing/files.ts";

afterEach(removeCopies);

const NO_RENDERER = { PATH: "" };
const FORMAT = (file: string): string => join(`${file}.ao`, "format.md");

/** A new workbook with a heading row and `lines` added under its sheet in format.md, saved. */
async function newBookWith(lines: readonly string[]): Promise<{ file: string; text: string; exit: number }> {
  const file = written("Punt log.xlsx", new Uint8Array());
  rmSync(file);
  expect((await runAo(["new", file], NO_RENDERER)).exit).toBe(0);
  const sheet = join(`${file}.ao`, "sheets", "Sheet1.md");
  const cells = "A1: Punted\nB1: Rigged\nE2: Skiff\nE3: Coracle\n";
  writeFileSync(sheet, `${readFileSync(sheet, "utf8").trimEnd()}\n${cells}`);
  const format = readFileSync(FORMAT(file), "utf8").replace(
    /^## Sheet1$/mu,
    `## Sheet1\n${lines.join("\n")}`,
  );
  writeFileSync(FORMAT(file), format);
  const saved = await runAo(["save", file], NO_RENDERER);
  return { file, ...saved };
}

/** The first worksheet's markup of the workbook on disk. */
function sheetXml(file: string): string {
  const opened = openPackage(new Uint8Array(readFileSync(file)), DEFAULT_LIMITS, ["spreadsheet"]);
  if (!opened.ok) throw new Error(opened.refusal.detail);
  const read = partXml(opened.doc, "/xl/worksheets/sheet1.xml");
  return read?.ok === true ? read.xml.text : "";
}

/** format.md of a copy of the workbook opened afresh. */
async function reopenedFormat(file: string): Promise<string> {
  const copy = copied(file, "Copy.xlsx");
  await runAo(["open", copy], NO_RENDERER);
  return readFileSync(FORMAT(copy), "utf8");
}

describe("a new list line in format.md", () => {
  it("makes a drop-down list of the choices typed, as Excel writes one, shown as the sheet's at the next open", async () => {
    const saved = await newBookWith(["validation B2:B40: takes one of: Skiff, Coracle"]);
    expect(saved.text).not.toMatch(/not written/iu);
    expect(saved.exit).toBe(0);
    const xml = sheetXml(saved.file);
    expect(xml).toContain(
      '<dataValidations count="1"><dataValidation type="list" allowBlank="1" showInputMessage="1" showErrorMessage="1" sqref="B2:B40"><formula1>"Skiff,Coracle"</formula1></dataValidation></dataValidations>',
    );
    // CT_Worksheet puts dataValidations after sheetData and before pageMargins.
    expect(xml.indexOf("<dataValidations")).toBeGreaterThan(xml.indexOf("</sheetData>"));
    expect(xml.indexOf("<dataValidations")).toBeLessThan(xml.indexOf("<pageMargins"));
    expect(await reopenedFormat(saved.file)).toMatch(/^validation B2:B40: takes one of: Skiff, Coracle$/mu);
  });

  it("makes one of `list` and the choices too", async () => {
    const saved = await newBookWith(["validation B2:B40: list Skiff, Coracle"]);
    expect(saved.text).not.toMatch(/not written/iu);
    expect(sheetXml(saved.file)).toContain('sqref="B2:B40"><formula1>"Skiff,Coracle"</formula1>');
    expect(await reopenedFormat(saved.file)).toMatch(/^validation B2:B40: takes one of: Skiff, Coracle$/mu);
  });

  it("makes a list of the cells its (from …) names", async () => {
    const saved = await newBookWith(["validation B2:B40: takes one of: (from E2:E3)"]);
    expect(saved.text).not.toMatch(/not written/iu);
    // Absolute, as Excel writes a range chosen for a list: a relative one moves with each cell of the list.
    expect(sheetXml(saved.file)).toMatch(
      /<dataValidation type="list"[^>]* sqref="B2:B40"><formula1>\$E\$2:\$E\$3<\/formula1>/u,
    );
    expect(await reopenedFormat(saved.file)).toMatch(
      /^validation B2:B40: takes one of: Skiff, Coracle \(from \$E\$2:\$E\$3\)$/mu,
    );
  });

  it.each(["takes one of: =$E$2:$E$3", "list E2:E3", "list from E2:E3", "list =Sheet1!$E$2:$E$3"])(
    "makes a list of the cells named in the choices' place, as Excel's own box takes them: %s",
    async (words) => {
      const saved = await newBookWith([`validation B2:B40: ${words}`]);
      expect(saved.exit).toBe(0);
      expect(sheetXml(saved.file)).toMatch(/sqref="B2:B40"><formula1>(?:Sheet1!)?\$E\$2:\$E\$3<\/formula1>/u);
      expect(await reopenedFormat(saved.file)).toMatch(/^validation B2:B40: takes one of: Skiff, Coracle \(from /mu);
    },
  );

  it("takes a time or one cell's name as a choice, and refuses a source that is no range", async () => {
    const time = await newBookWith(["validation B2:B40: takes one of: 8:30", "validation C2:C40: list A1"]);
    expect(sheetXml(time.file)).toContain('<formula1>"8:30"</formula1>');
    expect(sheetXml(time.file)).toContain('<formula1>"A1"</formula1>');
    const none = await newBookWith(["validation B2:B40: list =Boats[Kind]"]);
    expect(none.text).toContain("Boats[Kind] is no range, no name of the workbook and no list in quotes");
  });

  it.each([
    ['takes one of: "Skiff, small", Coracle', "a comma"],
    [`takes one of: ${Array.from({ length: 30 }, (_, k) => `Punt number ${k}`).join(", ")}`, "255 characters"],
  ])("refuses %s naming a range of cells to write instead (%s)", async (words) => {
    const saved = await newBookWith([`validation B2:B40: ${words}`]);
    expect(saved.text).toMatch(/not written/iu);
    expect(saved.text).toContain("write that range as `(from A1:A20)`");
    expect(sheetXml(saved.file)).not.toContain("<dataValidation");
  });

  it("makes a limit on what cells take from its words, and refuses words that are none with what to write", async () => {
    const saved = await newBookWith(["validation C2:C40: takes a whole number between 1 and 9"]);
    expect(saved.text).not.toMatch(/not written/iu);
    expect(sheetXml(saved.file)).toContain('<dataValidation type="whole" allowBlank="1" showInputMessage="1" showErrorMessage="1" sqref="C2:C40"><formula1>1</formula1><formula2>9</formula2></dataValidation>');
    const none = await newBookWith(["validation C2:C40: takes only small boats"]);
    expect(none.text).toMatch(/not written/iu);
    expect(none.text).toContain("a new one is a drop-down list, `validation C2:C40: takes one of: Yes, No`");
    expect(none.text).toContain("`takes a whole number between 1 and 9`");
    expect(sheetXml(none.file)).not.toContain("<dataValidation");
  });

  it("refuses a list on cells another validation covers", async () => {
    const first = await newBookWith(["validation B2:B40: takes one of: Skiff, Coracle"]);
    writeFileSync(
      FORMAT(first.file),
      readFileSync(FORMAT(first.file), "utf8").replace(
        /^## Sheet1$/mu,
        "## Sheet1\nvalidation B30:B60: takes one of: Raft, Canoe",
      ),
    );
    const saved = await runAo(["save", first.file], NO_RENDERER);
    expect(saved.text).toContain("B2:B40 has a validation already");
    expect(sheetXml(first.file).match(/<dataValidation /gu)?.length).toBe(1);
  });
});
