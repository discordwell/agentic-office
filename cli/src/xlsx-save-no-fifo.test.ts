// A workbook in a folder whose file system makes no FIFO, as a FAT stick or some network folders: its save goes on past
// the call's limit in a process of its own all the same, a second command finds it and waits for it, and every line is
// written once. Where no FIFO can be made at all, the save runs in the command to its end, past the limit, and writes
// every line: it never leaves out lines with the advice to save again.
import { mkdirSync, readdirSync } from "node:fs";
import { dirname, join } from "node:path";
import { afterEach, expect, it } from "vitest";
import {
  cores,
  editedLong,
  ENDS_S,
  hiddenBeside,
  inserts,
  rowOf,
  server,
  shell,
  stopServers,
} from "./testing/book-save.ts";
import { bookFile } from "./testing/books.ts";
import { SAVE_MS } from "./testing/command.ts";
import { removeCopies } from "./testing/files.ts";

const REFUSING = `--import=${join(import.meta.dirname, "testing/no-fifo.ts")}`;
afterEach(() => {
  stopServers();
  removeCopies();
});

/** A workbook edited with lines whose save takes seconds, in a folder of its own beside a temporary folder. */
async function edited(): Promise<{ file: string; temp: string }> {
  const file = bookFile("Strata.xlsx", [cores()]);
  const temp = join(dirname(file), "temp");
  mkdirSync(temp);
  expect((await shell(["open", file], { PATH: "" })).exit).toBe(0);
  editedLong(file);
  return { file, temp };
}

const env = (temp: string, under: string, seconds: number): Record<string, string> => ({
  PATH: "",
  TMPDIR: temp,
  AO_LIMIT_S: String(seconds),
  NODE_OPTIONS: REFUSING,
  NO_FIFO_UNDER: under,
});

for (const by of ["shell", "server"] as const)
  it(
    `a save of a ${by} goes on past its limit where the workbook's folder makes no FIFO, and the next waits for it`,
    async () => {
      const { file, temp } = await edited();
      const beside = join(dirname(file), ".Strata");
      const quick = env(temp, beside, 1);
      const first =
        by === "shell"
          ? (await shell(["save", file], quick)).text
          : await (await server(quick))("save", { path: file });
      expect(first).toMatch(/^Still saving: ao answers within 1 s, .* goes on in process \d+;/u);
      const next = await shell(["save", file], env(temp, beside, Number(ENDS_S)));
      expect(next.text).toMatch(
        /^The save that went on after its call ended:\nSaved Strata\.xlsx: 9 changes written\. Its pages are not drawn\.$/mu,
      );
      expect(inserts(next.text)).toBe(1);
      expect(rowOf(file, "R6")).toBe(8);
      expect(hiddenBeside(file)).toEqual([]);
      // ao's own folder stands there where the command names no home, as the commands' answers are counted in it.
      expect(readdirSync(temp).filter((n) => !n.startsWith("agentic-office-"))).toEqual([]);
    },
    SAVE_MS * 8,
  );

it(
  "a save where no FIFO can be made at all writes every line, past its limit",
  async () => {
    const { file, temp } = await edited();
    const { text, exit } = await shell(["save", file], env(temp, "/", 1));
    expect(text).toMatch(/^Saved Strata\.xlsx: 9 changes written\. Its pages are not drawn\.$/mu);
    expect(text).not.toMatch(/time ran out|not written/u);
    expect(exit).toBe(0);
    expect(rowOf(file, "R6")).toBe(8);
    expect(hiddenBeside(file)).toEqual([]);
  },
  SAVE_MS * 8,
);
