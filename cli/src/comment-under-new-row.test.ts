// A comment written under a new row of a table the file has is saved with the row, on the cell paragraph that holds
// its words, tracked or not; the row is never held back for it.
import { readFileSync, rmSync, writeFileSync } from "node:fs";
import { afterEach, describe, expect, it } from "vitest";
import { runAo } from "./cli.ts";
import { removeCopies, written } from "./testing/files.ts";
import { partText } from "./testing/word-notes.ts";
import { mainXml } from "./testing/word.ts";

afterEach(removeCopies);

/** A new file holding a table of a header row and one row, saved and closed. */
async function stores(): Promise<string> {
  const file = written("Boat store.docx", new Uint8Array());
  rmSync(file);
  expect((await runAo(["new", file], {})).exit).toBe(0);
  const lines = ["# Store", "| Item | Kind |", "| Canvas cover | Boat tarp |", "Last line.", ""];
  writeFileSync(`${file}.ao/body.md`, lines.join("\n"));
  expect((await runAo(["save", file, "--close"], {})).exit).toBe(0);
  return file;
}

/** body.md with a new row, and a comment under it, after the row that holds "Canvas cover". */
function addRow(file: string): void {
  const path = `${file}.ao/body.md`;
  const lines = readFileSync(path, "utf8").split("\n");
  const at = lines.findIndex((l) => l.includes("| Canvas cover |")) + 1;
  expect(at).toBeGreaterThan(0);
  const row = ["| Spare tiller | Wood |", '  ↳ comment on "Spare tiller": Check the grain.'];
  writeFileSync(path, [...lines.slice(0, at), ...row, ...lines.slice(at)].join("\n"));
}

/** The words of the paragraph the comment's range starts in. */
const commented = (xml: string): string => {
  const p = [...xml.matchAll(/<w:p[ >][\s\S]*?<\/w:p>/gu)].find(([x]) =>
    x.includes("<w:commentRangeStart"),
  )?.[0];
  return [...(p ?? "").matchAll(/<w:t(?: [^>]*)?>([^<]*)</gu)].map((t) => t[1]).join("");
};

describe("a comment under a new row of a table the file has", () => {
  for (const track of [true, false])
    it(`is saved with the row, on its cell's words${track ? ", tracked" : ""}`, async () => {
      const file = await stores();
      const how = track ? ["--track", "--author", "Store keeper"] : [];
      expect((await runAo(["open", file, ...how], {})).exit).toBe(0);
      addRow(file);
      const out = await runAo(["save", file, ...how], {});
      expect(out.exit, out.text).toBe(0);
      expect(mainXml(file)).toContain("Spare tiller");
      expect(partText(file, "/word/comments.xml")).toContain("Check the grain.");
      expect(commented(mainXml(file))).toBe("Spare tiller");
    });
});
