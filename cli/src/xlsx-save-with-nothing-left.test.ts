// A workbook save whose folder holds no edit answers that at once, however little of its limit is left, as when it first
// waited for an earlier save to end: it said that it still saves and that the file, which the earlier save had
// written, was not written yet. One that has edits to write and goes on says that itself has written nothing yet.
import { readFileSync, writeFileSync } from "node:fs";
import { join } from "node:path";
import { XSheet } from "@agentic-office/bench/generator/xlsx";
import { afterEach, expect, it } from "vitest";
import { aoServer, type AoServer } from "./mcp.ts";
import { bookFile } from "./testing/books.ts";
import { AO_COMMAND, SAVE_MS } from "./testing/command.ts";
import { removeCopies } from "./testing/files.ts";

const servers: AoServer[] = [];
afterEach(async () => {
  for (const s of servers.splice(0)) await s.close();
  removeCopies();
});

/** The answer of a server whose saves run in a process of their own, with a limit of `seconds`. */
async function save(file: string, seconds: number, close = false): Promise<string> {
  const s = aoServer({ PATH: "", AO_LIMIT_S: String(seconds) }, AO_COMMAND);
  servers.push(s);
  return (await s.service.call("save", { path: file, close })).text;
}

/** Less than a process takes to start, once the time an answer takes is off it. */
const NO_TIME = 0.4;
const LONG = SAVE_MS / 2000;

/** Sheet "Hurdles", three rows, opened, with `line` added to its file and saved. */
async function hurdles(line: string): Promise<{ readonly file: string; readonly first: string }> {
  const s = new XSheet("Hurdles");
  s.line(1, 1, [{ v: "gate" }, { v: "length" }]);
  s.line(2, 1, [{ v: "fore" }, { v: 31 }]);
  s.line(3, 1, [{ v: "aft" }, { v: 44 }]);
  const file = bookFile("Hurdles.xlsx", [s]);
  const opened = aoServer({ PATH: "" });
  servers.push(opened);
  expect((await opened.service.call("open", { path: file })).isError).toBe(false);
  const at = join(`${file}.ao`, "sheets/Hurdles.md");
  writeFileSync(at, `${readFileSync(at, "utf8").trimEnd()}\n${line}\n`);
  return { file, first: await save(file, LONG) };
}

it(
  "says there is nothing to save, or closes the folder, with no time left",
  async () => {
    const { file, first } = await hurdles("A4: mid");
    expect(first).toMatch(/^Saved Hurdles\.xlsx: 1 change written/u);
    expect(await save(file, NO_TIME)).toMatch(/^Nothing to save: no file of .* differs from Hurdles\.xlsx\.$/u);
    expect(await save(file, NO_TIME, true)).toMatch(/^Nothing to save.*\nClosed/su);
  },
  SAVE_MS * 2,
);

it(
  "says of itself that it has written nothing yet where an earlier save wrote the file and left a line",
  async () => {
    const { file, first } = await hurdles("A4: mid\nB4: =WATTLES(B2:B3)");
    expect(first).toMatch(/^Saved Hurdles\.xlsx: 1 change written, 1 not/u);
    expect(await save(file, NO_TIME)).toMatch(/^Still saving: .*; it has written nothing to Hurdles\.xlsx yet\. /u);
    expect(await save(file, LONG)).toMatch(/^The save that went on after its call ended:\n/u);
  },
  SAVE_MS * 2,
);
