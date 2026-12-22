// The record a workbook's going save keeps beside the workbook holds no later command: one a crash cut short, an empty
// one or one of another shape is a save that ended, said in a sentence and removed, and the command does its work. A
// record that names a process which is not the save is not waited on, and no answer names that process to stop. Two
// commands that wait on one save both get its receipt. A save ended after it wrote the file is said so, once, and the
// folder laid out from the file is said to hold the edits that save took, not to have lost them.
import { execFileSync, spawn, type ChildProcess } from "node:child_process";
import { appendFileSync, existsSync, mkdirSync, statSync, writeFileSync } from "node:fs";
import { dirname, join } from "node:path";
import { XSheet } from "@agentic-office/bench/generator/xlsx";
import { versionAt } from "@agentic-office/host/door";
import { afterEach, describe, expect, it } from "vitest";
import {
  cores,
  editedLong,
  ENDS_S,
  inserts,
  recordOf,
  rowOf,
  server,
  shell,
  stopServers,
} from "./testing/book-save.ts";
import { bookFile } from "./testing/books.ts";
import { SAVE_MS } from "./testing/command.ts";
import { removeCopies } from "./testing/files.ts";

const ENV = { PATH: "", AO_LIMIT_S: ENDS_S };
const sleepers: ChildProcess[] = [];
afterEach(() => {
  stopServers();
  for (const s of sleepers.splice(0)) s.kill();
  removeCopies();
});

/** Sheet "Stock": three rows of a thing and how many. */
function stock(): XSheet {
  const s = new XSheet("Stock");
  s.line(1, 1, [{ v: "thing" }, { v: "count" }]);
  s.line(2, 1, [{ v: "reels" }, { v: 14 }]);
  s.line(3, 1, [{ v: "hooks" }, { v: 230 }]);
  return s;
}

/** A small workbook opened from a shell, with one line a save would write. */
async function opened(): Promise<string> {
  const file = bookFile("Tally.xlsx", [stock()]);
  expect((await shell(["open", file], ENV)).exit).toBe(0);
  appendFileSync(join(`${file}.ao`, "sheets/Stock.md"), "A4: floats\n");
  return file;
}

/** A record beside `file` holding these files. */
function record(file: string, files: Readonly<Record<string, string>>): void {
  mkdirSync(recordOf(file));
  for (const [name, text] of Object.entries(files)) writeFileSync(join(recordOf(file), name), text);
}

/** A whole record of a save whose process is gone and that gave no answer. */
function wholeRecord(file: string, run: { readonly version: string; readonly pid: number }): void {
  record(file, { "run.json": `${JSON.stringify({ id: "0a1b2c3d4e5f", ...run })}\n`, "worker.log": "" });
  execFileSync("/usr/bin/mkfifo", [join(recordOf(file), "live"), join(recordOf(file), "waiting")]);
}

const NO_STACK = /SyntaxError|\n\s+at .*:\d+:\d+\)?/u;

describe("a record that does not parse is a save that ended", () => {
  for (const [what, files] of [
    ["a run.json cut short", { "run.json": '{"pid": 41', "worker.log": "" }],
    ["an empty run.json", { "run.json": "", "worker.log": "" }],
    ["a run.json of another shape", { "run.json": '{"pid": "41"}\n', "worker.log": "" }],
    ["an answer.json cut short", { "run.json": '{"pid": 999999999}\n', "answer.json": '{"exit": 0, "te' }],
  ] as const) {
    it(
      `${what}: ao save says so, removes it and saves`,
      async () => {
        const file = await opened();
        record(file, files);
        const out = await shell(["save", file], ENV);
        expect(out.text).not.toMatch(NO_STACK);
        expect(out.text).toMatch(
          /^The save that went on after its call ended:\nThe save of Tally\.xlsx that was going when ao was last stopped left no result: the file is as the folder was laid out from it\.$/mu,
        );
        expect(out.text).toMatch(/^Saved Tally\.xlsx: 1 change written\./mu);
        expect(out.exit).toBe(1);
        expect(existsSync(recordOf(file))).toBe(false);
      },
      SAVE_MS * 4,
    );
  }

  it(
    "ao open, ao look and ao close each say so, do their work and exit with its code alone",
    async () => {
      const file = await opened();
      for (const verb of ["open", "look", "close"]) {
        record(file, { "run.json": '{"pid": 41', "worker.log": "" });
        const out = await shell(verb === "close" ? [verb, file, "--discard"] : [verb, file], ENV);
        expect(out.text, verb).not.toMatch(NO_STACK);
        expect(out.text, verb).toMatch(/that was going when ao was last stopped left no result/u);
        expect(out.exit, verb).toBe(0);
        expect(existsSync(recordOf(file)), verb).toBe(false);
      }
      expect(existsSync(`${file}.ao`)).toBe(false);
    },
    SAVE_MS * 8,
  );
});

it(
  "saves where the mark of a call in the folder's own state was cut short",
  async () => {
    const file = await opened();
    writeFileSync(join(`${file}.ao`, ".state", "call.json"), '{"pid": 41');
    const out = await shell(["save", file], ENV);
    expect(out.text).not.toMatch(NO_STACK);
    expect(out.text).toMatch(/^Saved Tally\.xlsx: 1 change written\./mu);
    expect(out.exit).toBe(0);
  },
  SAVE_MS * 4,
);

describe("a record that names a process which is not the save", () => {
  /** A process that has nothing to do with any save, running for the length of the test. */
  function sleeper(): number {
    const child = spawn("/bin/sleep", ["300"], { stdio: "ignore" });
    sleepers.push(child);
    return child.pid ?? 0;
  }
  const running = (pid: number): boolean => {
    try {
      process.kill(pid, 0);
      return true;
    } catch {
      return false;
    }
  };

  it(
    "is not waited on, and the answer names no process to stop: the record of a number handed out again",
    async () => {
      const file = await opened();
      const pid = sleeper();
      record(file, { "run.json": `${JSON.stringify({ pid })}\n`, "worker.log": "" });
      const out = await shell(["save", file], ENV);
      expect(out.text).not.toMatch(/Still saving/u);
      expect(out.text).not.toContain(`kill ${pid}`);
      expect(out.text).not.toContain(`process ${pid}`);
      expect(out.text).toMatch(/^Saved Tally\.xlsx: 1 change written\./mu);
      expect(out.exit).toBe(1);
      expect(running(pid)).toBe(true);
      expect(existsSync(recordOf(file))).toBe(false);
    },
    SAVE_MS * 8,
  );

  it(
    "is a save that ended where its record is whole and no process holds it",
    async () => {
      const file = await opened();
      const pid = sleeper();
      wholeRecord(file, { version: versionAt(file), pid });
      const out = await shell(["save", file], ENV);
      expect(out.text).toMatch(
        /^The save of Tally\.xlsx was ended before it wrote anything: the file is as it was, and the folder's lines stay as you wrote them\.$/mu,
      );
      expect(out.text).not.toContain(`kill ${pid}`);
      expect(out.text).not.toContain(`process ${pid}`);
      expect(out.text).toMatch(/^Saved Tally\.xlsx: 1 change written\./mu);
      expect(running(pid)).toBe(true);
      expect(existsSync(recordOf(file))).toBe(false);
    },
    SAVE_MS * 4,
  );
});

it(
  "says from the file, not the folder, that a save ended before its receipt wrote what the folder holds too",
  async () => {
    const file = await opened();
    const version = versionAt(file);
    expect((await shell(["save", file], ENV)).exit).toBe(0);
    wholeRecord(file, { version, pid: 999999999 });
    const out = await shell(["save", file], ENV);
    expect(out.text).toMatch(
      /^The save of Tally\.xlsx was ended after it wrote the file and laid the folder out, before it gave its receipt: the file holds what it wrote, and so does the folder\.$/mu,
    );
    expect(out.text).not.toMatch(/before it wrote anything/u);
    expect(existsSync(recordOf(file))).toBe(false);
  },
  SAVE_MS * 4,
);

/** A workbook whose save takes seconds, opened through a server with this limit and edited. */
async function longSave(limit: string): Promise<{ file: string; call: Awaited<ReturnType<typeof server>> }> {
  const file = bookFile("Strata.xlsx", [cores()]);
  mkdirSync(join(dirname(file), "server-temp"));
  const call = await server({ PATH: "", AO_LIMIT_S: limit, TMPDIR: join(dirname(file), "server-temp") });
  await call("open", { path: file });
  editedLong(file);
  return { file, call };
}

/** Waits until `seen` holds, looking every few milliseconds. */
async function until(seen: () => boolean, ms: number): Promise<void> {
  const end = performance.now() + ms;
  while (!seen() && performance.now() < end) await new Promise((r) => setTimeout(r, 4));
  expect(seen()).toBe(true);
}

it(
  "gives both commands that wait on one save its receipt, once each",
  async () => {
    const { file, call } = await longSave(ENDS_S);
    const first = call("save", { path: file });
    await until(() => existsSync(join(recordOf(file), "run.json")), SAVE_MS);
    const second = await shell(["save", file], ENV);
    const started = await first;
    for (const text of [started, second.text]) {
      expect(text).toMatch(/^Saved Strata\.xlsx: \d+ changes written\./mu);
      expect(text).not.toMatch(/was ended|ended while this call waited/u);
      expect(inserts(text)).toBe(1);
    }
    expect(second.text).toMatch(/^The save that went on after its call ended:\nSaved Strata\.xlsx/u);
    expect(rowOf(file, "R6")).toBe(8);
    expect(existsSync(recordOf(file))).toBe(false);
  },
  SAVE_MS * 8,
);

it(
  "says once that a save ended after it wrote the file, and ao open says the folder holds the edits that save took",
  async () => {
    const { file, call } = await longSave("1");
    const before = statSync(file).ino;
    const first = await call("save", { path: file });
    const pid = Number(/goes on in process (\d+);/u.exec(first)?.[1]);
    expect(pid).toBeGreaterThan(0);
    // The save writes the file by a rename: a new file under the name is the moment it is written.
    await until(() => statSync(file).ino !== before, SAVE_MS * 4);
    process.kill(pid, "SIGKILL");
    const out = await shell(["open", file], ENV);
    expect(out.exit).toBe(1);
    expect(out.text).toMatch(/^The save of Strata\.xlsx was ended after it wrote the file/mu);
    expect(out.text).not.toMatch(/before (it|that call) wrote anything/u);
    expect(out.text.match(/^(The save of Strata\.xlsx|ao) was ended/gmu)).toHaveLength(1);
    expect(out.text).not.toMatch(/were not kept|make them again/u);
    expect(out.text).toMatch(
      /^Strata\.xlsx was written by the save that was ended: the folder now holds the file as that save wrote it, with your edits in /mu,
    );
    expect(rowOf(file, "R6")).toBe(8);
    const again = await shell(["save", file], ENV);
    expect(inserts(again.text)).toBe(0);
    expect(rowOf(file, "R6")).toBe(8);
  },
  SAVE_MS * 8,
);
