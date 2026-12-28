// A row line under an insert line written with the number the insert gives its row, `8 | Horsetail | Q60` where the
// folder showed `7 | Horsetail | Q60`, is read as the folder's line for that row: the row stays and moves down, so a
// name that ends on it grows with the insert, and the receipt says how the line was read. Read as written, the row
// was deleted and its words written one row lower, and the name lost the row.
import { readFileSync, writeFileSync } from "node:fs";
import { join } from "node:path";
import { afterEach, describe, expect, it } from "vitest";
import { writeXlsx, XSheet } from "@agentic-office/bench/generator/xlsx";
import { runAo } from "./cli.ts";
import { COMMAND_ENV, savedByCommand } from "./testing/command.ts";
import { removeCopies, written } from "./testing/files.ts";
import { modelOf } from "@agentic-office/service/folder/xlsx";

afterEach(removeCopies);

const FERNS = ["Lichen", "Clubmoss", "Reeds", "Fronds", "Quillwort", "Horsetail"];

/** "Herbarium": a fern and its code a row, rows 2 to 7, named SporeList; "Pressings" picks one by a list rule. */
function herbarium(): string {
  const h = new XSheet("Herbarium");
  h.line(1, 1, [{ v: "Fern" }, { v: "Spores" }]);
  FERNS.forEach((f, k) => h.line(k + 2, 1, [{ v: f }, { v: `Q${(k + 1) * 10}` }]));
  const p = new XSheet("Pressings");
  p.line(1, 1, [{ v: "Specimen" }, { v: "Fern" }]);
  p.line(2, 1, [{ v: 1 }, { v: "Horsetail" }]);
  p.validations.push({ sqref: "B2:B9", type: "list", formula1: "SporeList" });
  const names = [{ name: "SporeList", formula: "Herbarium!$A$2:$A$7" }];
  const bytes = writeXlsx({ title: "Herbarium", sheets: [h, p], names, date1904: false });
  return written("Herbarium.xlsx", bytes);
}

/** The book opened and its Herbarium file's rows 6 and 7 replaced by `lines`; the text as written. */
async function edited(lines: readonly string[]): Promise<[string, string]> {
  const file = herbarium();
  await runAo(["open", file], COMMAND_ENV);
  const path = join(`${file}.ao`, "sheets", "Herbarium.md");
  const was = "6 | Quillwort | Q50\n7 | Horsetail | Q60\n";
  const text = readFileSync(path, "utf8");
  expect(text).toContain(was);
  const now = text.replace(was, `${lines.join("\n")}\n`);
  writeFileSync(path, now);
  return [file, now];
}

/** SporeList's range in the saved file, and column A of Herbarium from row 2. */
function saved(file: string): { list: string | undefined; ferns: string[] } {
  const m = modelOf(new Uint8Array(readFileSync(file)));
  if (typeof m === "string") throw new Error(m);
  const s = m.model.sheets.find((x) => x.name === "Herbarium");
  const ferns = (s?.cells.rowNumbers() ?? [])
    .filter((r) => r > 1)
    .map((r) => {
      const v = s?.cells.get(r, 1)?.cached;
      return v?.kind === "text" ? v.s : "";
    });
  const names = readFileSync(join(`${file}.ao`, "names.md"), "utf8");
  return { list: /^SporeList: (.*)$/mu.exec(names)?.[1], ferns };
}

describe("a row line under an insert written with its row's number after the insert", () => {
  it("is read as the row's own line: the row moves down and the name over it grows", async () => {
    const run = ["6 | Quillwort | Q50", "insert 1 row after 6", "7 | Duckweed | Q70"];
    run.push("8 | Horsetail | Q60");
    const [file, text] = await edited(run);
    const line = text.split("\n").indexOf("8 | Horsetail | Q60") + 1;
    const receipt = await savedByCommand(file);
    expect(receipt.text).not.toContain("row 7 deleted");
    expect(receipt.text).toContain(
      `line ${line}, 8 | Horsetail | Q60, is read as row 7's line, which this save moves to 8`,
    );
    expect(saved(file)).toEqual({
      list: "Herbarium!$A$2:$A$8",
      ferns: [...FERNS.slice(0, 5), "Duckweed", "Horsetail"],
    });
  });

  it("is read so under two rows inserted, each row below renumbered", async () => {
    const run = [
      "insert 2 rows after 5",
      "6 | Duckweed | Q70",
      "7 | Gorsedew | Q80",
      "8 | Quillwort | Q50",
      "9 | Horsetail | Q60",
    ];
    const [file] = await edited(run);
    const receipt = await savedByCommand(file);
    expect(receipt.text).not.toContain("deleted");
    expect(saved(file)).toEqual({
      list: "Herbarium!$A$2:$A$9",
      ferns: [...FERNS.slice(0, 4), "Duckweed", "Gorsedew", "Quillwort", "Horsetail"],
    });
  });

  it("is written as before when its words are not the row's: a changed row of that number", async () => {
    const run = ["6 | Quillwort | Q50", "insert 1 row after 6", "7 | Duckweed | Q70"];
    run.push("7 | Horsetail | Q60", "8 | Spleenwort | Q90");
    const [file] = await edited(run);
    await savedByCommand(file);
    expect(saved(file)).toEqual({
      // Spleenwort is typed right under the list's last row, so the name takes its row as well.
      list: "Herbarium!$A$2:$A$9",
      ferns: [...FERNS.slice(0, 5), "Duckweed", "Horsetail", "Spleenwort"],
    });
  });
});
