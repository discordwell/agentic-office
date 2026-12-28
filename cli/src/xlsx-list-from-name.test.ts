// A drop-down list that reads a defined name's cells: a save writes no name, so a new choice typed on its line is
// refused with what a save can write, a choice in one of the name's cells or the cells themselves named in the
// list's `(from …)`, one more of them; and that line is written.
import { readFileSync, writeFileSync } from "node:fs";
import { join } from "node:path";
import { afterEach, describe, expect, it } from "vitest";
import { writeXlsx, XSheet } from "@agentic-office/bench/generator/xlsx";
import { runAo } from "./cli.ts";
import { COMMAND_ENV, savedByCommand } from "./testing/command.ts";
import { removeCopies, written } from "./testing/files.ts";
import { modelOf } from "@agentic-office/service/folder/xlsx";

afterEach(removeCopies);

/** "Spores" A2:A4, named SporeList; "Picked" B2:B6 takes one of SporeList, its line in format.md. */
async function opened(): Promise<[string, string]> {
  const s = new XSheet("Spores");
  ["Fern", "Lichen", "Clubmoss", "Reeds"].forEach((v, k) => s.put(k + 1, 1, { v }));
  s.put(5, 1, { v: "Duckweed" });
  const p = new XSheet("Picked");
  p.line(1, 1, [{ v: "Specimen" }, { v: "Fern" }]);
  p.validations.push({ sqref: "B2:B6", type: "list", formula1: "SporeList" });
  const names = [{ name: "SporeList", formula: "Spores!$A$2:$A$4" }];
  const bytes = writeXlsx({ title: "Spores", sheets: [s, p], names, date1904: false });
  const file = written("Spores.xlsx", bytes);
  await runAo(["open", file], COMMAND_ENV);
  const path = join(`${file}.ao`, "format.md");
  return [file, path];
}

const listOf = (file: string): string | undefined => {
  const m = modelOf(new Uint8Array(readFileSync(file)));
  if (typeof m === "string") throw new Error(m);
  return m.model.sheets.find((x) => x.name === "Picked")?.validations[0]?.formula1;
};

describe("a drop-down list that reads a name's cells", () => {
  it("refuses a choice typed on its line with what a save can write, and writes that", async () => {
    const [file, path] = await opened();
    const was = "takes one of: Lichen, Clubmoss, Reeds (from SporeList)";
    const text = readFileSync(path, "utf8");
    expect(text).toContain(was);
    const typed = "takes one of: Lichen, Clubmoss, Reeds, Duckweed (from SporeList)";
    writeFileSync(path, text.replace(was, typed));
    const refused = await savedByCommand(file);
    expect(refused.text).toContain(
      "its choices are what the cells of the name SporeList hold, Spores!$A$2:$A$4, and a save changes no name: write a new choice in one of those cells, or name the cells in its place, `(from Spores!A2:A5)`, to take one past them",
    );
    expect(listOf(file)).toBe("SporeList");
    const cells = "takes one of: Lichen, Clubmoss, Reeds (from Spores!A2:A5)";
    writeFileSync(path, text.replace(was, cells));
    expect((await savedByCommand(file)).exit).toBe(0);
    expect(listOf(file)).toBe("Spores!$A$2:$A$5");
  });
});
