// A cell of the workbook's default look under a whole column or row with a look of its own, as clearing a cell's
// formats leaves it, draws plain in Excel: format.md gives it a line of its own that says so, `B5: plain`, which a
// save of the folder as it stands reads back as it is. `plain` written on a line takes the column's look off its
// cells; that line removed gives the cell the column's look. Each look is read from the saved file.
import { readFileSync, writeFileSync } from "node:fs";
import { dirname, join } from "node:path";
import { afterEach, describe, expect, it } from "vitest";
import {
  DEFAULT_LIMITS,
  openPackage,
  partXml,
  replaceParts,
  savePackage,
} from "@agentic-office/service/core";
import type { PartName } from "@agentic-office/types";
import { runAo } from "./cli.ts";
import { removeCopies, written } from "./testing/files.ts";
import { modelOf } from "@agentic-office/service/folder/xlsx";

afterEach(removeCopies);

const NO_RENDERER = { PATH: "" };
const SHEET = "/xl/worksheets/sheet1.xml" as PartName;
const WORDS = ["oak", "ash", "elm", "yew", "fir", "box"];

const formatPath = (file: string): string => join(`${file}.ao`, "format.md");

/** The look lines of Sheet1 in format.md, its heading and rules left out. */
const lookLines = (file: string): string[] =>
  (readFileSync(formatPath(file), "utf8").split("## Sheet1\n")[1] ?? "")
    .split("\n")
    .filter((l) => l !== "" && !l.startsWith("widths"));

/**
 * A sheet of a header and six rows in columns A to C, its `whole` line given `look` by a save, then `cell` made plain
 * again in the file, its own style index 0 as clearing a cell's formats leaves it; opened anew.
 */
async function book(whole: string, look: string, cell: string): Promise<string> {
  const file = join(dirname(written("seed.txt", new Uint8Array())), "Plain.xlsx");
  expect((await runAo(["new", file], NO_RENDERER)).exit).toBe(0);
  const cells = WORDS.flatMap((w, k) => [`A${k + 2}: ${w}`, `B${k + 2}: ${w} wood`, `C${k + 2}: ${k + 1} in`]);
  writeFileSync(join(`${file}.ao`, "sheets/Sheet1.md"), `A1: Item\nB1: Note\nC1: Size\n${cells.join("\n")}\n`);
  writeFileSync(formatPath(file), `${readFileSync(formatPath(file), "utf8")}## Sheet1\n${whole}: ${look}\n`);
  expect((await runAo(["save", file], NO_RENDERER)).exit).toBe(0);
  expect((await runAo(["close", file], NO_RENDERER)).exit).toBe(0);
  const opened = openPackage(new Uint8Array(readFileSync(file)), DEFAULT_LIMITS, ["spreadsheet"]);
  if (!opened.ok) throw new Error("the workbook does not open");
  const xml = partXml(opened.doc, SHEET);
  const was = xml?.ok === true ? xml.xml.text : "";
  const text = was.replace(new RegExp(`<c r="${cell}" s="\\d+"`, "u"), `<c r="${cell}" s="0"`);
  expect(text).not.toBe(was);
  const r = replaceParts(opened.doc, [{ part: SHEET, text }]);
  if (!r.ok) throw new Error(r.refusal.detail);
  writeFileSync(file, savePackage(r.doc));
  await runAo(["open", file], NO_RENDERER);
  return file;
}

/** Each of `cells` of the saved sheet as "italic", "bold", both, or "plain", by its own style. */
function looks(file: string, cells: readonly string[]): string[] {
  const m = modelOf(new Uint8Array(readFileSync(file)));
  if (typeof m === "string") throw new Error(m);
  const s = m.model.sheets[0];
  return cells.map((at) => {
    const [, col = "A", row = "0"] = /^([A-Z])(\d+)$/u.exec(at) ?? [];
    const c = s?.cells.get(Number(row), col.charCodeAt(0) - 64);
    const f = c === undefined ? undefined : m.model.styles.classOf(c.xf)?.font;
    const on = [...(f?.bold === true ? ["bold"] : []), ...(f?.italic === true ? ["italic"] : [])];
    return on.length === 0 ? "plain" : on.join(" ");
  });
}

describe("a plain cell under a whole column's or row's look", () => {
  it("has a line of its own that says plain, which a save as it stands keeps", async () => {
    const file = await book("B:B", "italic", "B5");
    expect(lookLines(file)).toEqual(["B:B: italic", "B5: plain"]);
    const saved = await runAo(["save", file], NO_RENDERER);
    expect(saved.text).toMatch(/^Nothing to save/u);
    expect(looks(file, ["B4", "B5", "B6"])).toEqual(["italic", "plain", "italic"]);
  });

  it("has a line of its own under a whole row's look too", async () => {
    const file = await book("3:3", "bold", "C3");
    expect(lookLines(file)).toEqual(["3:3: bold", "C3: plain"]);
    expect((await runAo(["save", file], NO_RENDERER)).text).toMatch(/^Nothing to save/u);
    expect(looks(file, ["A3", "B3", "C3"])).toEqual(["bold", "bold", "plain"]);
  });

  it("stays plain beside a new plain line, which takes the column's look off its own cell", async () => {
    const file = await book("B:B", "italic", "B5");
    writeFileSync(formatPath(file), `${readFileSync(formatPath(file), "utf8")}B3: plain\n`);
    const saved = await runAo(["save", file], NO_RENDERER);
    expect(saved.exit).toBe(0);
    expect(looks(file, ["B2", "B3", "B4", "B5"])).toEqual(["italic", "plain", "italic", "plain"]);
    expect(lookLines(file)).toEqual(["B:B: italic", "B3: plain", "B5: plain"]);
  });

  it("takes the column's look when its plain line is removed", async () => {
    const file = await book("B:B", "italic", "B5");
    writeFileSync(formatPath(file), readFileSync(formatPath(file), "utf8").replace("B5: plain\n", ""));
    expect((await runAo(["save", file], NO_RENDERER)).exit).toBe(0);
    expect(looks(file, ["B4", "B5", "B6"])).toEqual(["italic", "italic", "italic"]);
    expect(lookLines(file)).toEqual(["B:B: italic"]);
  });
});
