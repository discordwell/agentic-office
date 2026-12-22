// Two opens in one shell call print into one answer: the second takes the room the first left, and names what to read.
import { spawnSync } from "node:child_process";
import { mkdtempSync, readFileSync, rmSync } from "node:fs";
import { tmpdir } from "node:os";
import { join } from "node:path";
import { afterEach, expect, it } from "vitest";
import { XSheet } from "@agentic-office/bench/generator/xlsx";
import { PRINTED } from "./open-print.ts";
import { bookFile } from "./testing/books.ts";
import { AO_COMMAND } from "./testing/command.ts";
import { removeCopies } from "./testing/files.ts";

const data = mkdtempSync(join(tmpdir(), "ao-one-answer-"));
afterEach(() => {
  removeCopies();
  rmSync(join(data, "last-answer.json"), { force: true });
});

const AO = AO_COMMAND.map((a) => `"${a}"`).join(" ");
/** What a shell call prints, `$1` and `$2` the files, `ao` the program. */
function shell(script: string, ...files: string[]): string {
  const env = { ...process.env, AO_DATA: data };
  const ran = spawnSync("/bin/sh", ["-c", `ao() { ${AO} "$@"; }; ${script}`, "sh", ...files], { env, encoding: "utf8" });
  expect(ran.stderr).toBe("");
  return ran.stdout;
}

function shelves(name: string, rows: number): string {
  const s = new XSheet("Shelf");
  for (let r = 1; r <= rows; r++) s.line(r, 1, [{ v: `Tile ${r}` }, { v: r }]);
  return bookFile(name, [s]);
}
const guideOf = (file: string): string => readFileSync(`${file}.ao/README.md`, "utf8").trimEnd();

it("the second open names the first's guide and prints what differs", () => {
  const files = [shelves("Low.xlsx", 5), shelves("High.xlsx", 6)];
  const text = shell('ao open "$1"; ao open "$2"', ...files);
  expect(text).toContain("Its guide, README.md, is that of Low.xlsx above, but for the lines that follow.");
  expect(text).toContain("High.xlsx: 1 sheet (Shelf)");
  expect(text).toContain("Tile 6");
}, 60_000);

it("both stay under the bound, and the second says what to read where the first left no room", () => {
  const files = [shelves("Low.xlsx", 380), shelves("High.xlsx", 380)];
  const text = shell('for f in "$1" "$2"; do ao open "$f"; done', ...files);
  expect(text.length).toBeLessThanOrEqual(PRINTED + 400);
  expect(text).toContain(guideOf(files[0] ?? ""));
  expect(text).toContain(`${files[1]}.ao/`);
}, 60_000);

it("an open into an output of its own prints as if it stood alone", () => {
  const files = [shelves("Low.xlsx", 5), shelves("High.xlsx", 6)];
  expect(shell('ao open "$1" > /dev/null; ao open "$2"', ...files)).toContain(guideOf(files[1] ?? ""));
  expect(shell('ao open "$1" | head -1; ao open "$2"', ...files)).toContain(guideOf(files[1] ?? ""));
  const out = join(data, "out.txt");
  shell(`ao open "$1" > "${out}"; ao open "$2" > "${out}"`, ...files);
  expect(readFileSync(out, "utf8")).toContain(guideOf(files[1] ?? ""));
}, 60_000);
