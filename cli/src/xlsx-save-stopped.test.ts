// A command that waits on a workbook's save can be stopped (Ctrl-Z in a terminal, SIGSTOP) for as long as a person
// likes: the shell or the server that started the save, or another that waits on it. A later save of the workbook, from
// a shell or a server, gives the ended save's receipt at most once and then writes its own edits. The stopped command,
// once it goes on, answers with the result of the save it waited on, whatever was saved since, and nothing hidden is
// left beside the workbook.
import { appendFileSync, closeSync, constants, existsSync, openSync, readFileSync } from "node:fs";
import { join } from "node:path";
import { afterEach, describe, expect, it } from "vitest";
import {
  cores,
  editedLong,
  ENDS_S,
  hiddenBeside,
  inserts,
  recordOf,
  rowOf,
  runningServer,
  runningShell,
  server,
  shell,
  stopServers,
} from "./testing/book-save.ts";
import { bookFile } from "./testing/books.ts";
import { SAVE_MS } from "./testing/command.ts";
import { removeCopies } from "./testing/files.ts";
import { modelOf } from "./xlsx/layout.ts";

/** Every call but the one that leaves its save going: also one that is stopped, whose time stopped counts. */
const ENV = { PATH: "", AO_LIMIT_S: ENDS_S };
const SHORT = { PATH: "", AO_LIMIT_S: "1" };
afterEach(() => {
  stopServers();
  removeCopies();
});

/** A command that waits on a save: its process, and all it answers once it goes on. */
interface Waits {
  readonly pid: number;
  readonly answer: Promise<string>;
}
const byShell = (file: string, env: Record<string, string> = ENV): Waits => {
  const s = runningShell(["save", file], env);
  return { pid: s.pid, answer: s.ended.then((e) => e.text) };
};
/** A shell command that stops itself the moment it counts as waiting, before its next step. */
const stopsAsItWaits = (file: string): Waits =>
  byShell(file, {
    ...ENV,
    NODE_OPTIONS: `--import=${join(import.meta.dirname, "testing/stop-as-it-waits.ts")}`,
  });
async function byServer(file: string): Promise<Waits> {
  const s = await runningServer(ENV);
  return { pid: s.pid, answer: s.call("save", { path: file }) };
}

async function until(seen: () => boolean, ms = SAVE_MS * 4): Promise<void> {
  const end = performance.now() + ms;
  while (!seen() && performance.now() < end) await new Promise((r) => setTimeout(r, 4));
  expect(seen()).toBe(true);
}

/** Whether a command waits on the save going now: it holds the read end of the record's FIFO `waiting`. */
function waitedOn(file: string): boolean {
  try {
    closeSync(openSync(join(recordOf(file), "waiting"), constants.O_WRONLY | constants.O_NONBLOCK));
    return true;
  } catch {
    return false;
  }
}

/** Whether the save's own process runs: it has noted its number in the record. */
const runs = (file: string): boolean =>
  /"pid":\d+/u.test(readFileSync(join(recordOf(file), "run.json"), "utf8"));

/** The text sheet "Cores" holds in column F of a row of the saved file, or null. */
function noted(file: string, row: number): string | null {
  const m = modelOf(new Uint8Array(readFileSync(file)));
  if (typeof m === "string") throw new Error(m);
  const v = m.model.sheets.find((x) => x.name === "Cores")?.cells.get(row, 6)?.cached;
  return v?.kind === "text" ? v.s : null;
}

/** One more edit of the folder, for the next save to write. */
const note = (file: string, row: number, text: string): void =>
  appendFileSync(join(`${file}.ao`, "sheets/Cores.md"), `F${row}: ${text}\n`);

/** A workbook opened and edited with lines whose save takes seconds. */
async function edited(): Promise<string> {
  const file = bookFile("Strata.xlsx", [cores()]);
  expect((await shell(["open", file], ENV)).exit).toBe(0);
  editedLong(file);
  return file;
}

/** The save a server's call left going, by the number of its process. */
async function leftGoing(file: string): Promise<number> {
  const first = await (await server(SHORT))("save", { path: file });
  const pid = Number(/goes on in process (\d+);/u.exec(first)?.[1]);
  expect(pid).toBeGreaterThan(0);
  return pid;
}

const WENT_ON = "The save that went on after its call ended:";
const ONE = /^Saved Strata\.xlsx: 1 change written\./mu;

describe("a later save writes its own edits while a command that waited on an earlier one stands stopped", () => {
  for (const [who, waits, starts] of [
    ["the shell that started it", byShell, true],
    ["the server that started it", byServer, true],
    ["another shell", byShell, false],
    ["another shell, stopped as it begins to wait", stopsAsItWaits, false],
  ] as const) {
    it(
      who,
      async () => {
        const file = await edited();
        if (!starts) await leftGoing(file);
        const stopped = await waits(file);
        await until(() => waitedOn(file) && runs(file));
        process.kill(stopped.pid, "SIGSTOP");
        await until(() => existsSync(join(recordOf(file), "answer.json")));

        note(file, 2, "sifted");
        const second = await shell(["save", file], ENV);
        expect(second.text).not.toMatch(/Still saving/u);
        expect(noted(file, 2), second.text).toBe("sifted");
        expect(second.text).toMatch(ONE);
        expect(inserts(second.text)).toBe(1);
        expect(second.exit).toBe(0);

        note(file, 3, "washed");
        const third = await (await server(ENV))("save", { path: file });
        expect(noted(file, 3)).toBe("washed");
        expect(third).toMatch(ONE);
        expect(third).not.toContain(WENT_ON);

        process.kill(stopped.pid, "SIGCONT");
        const answer = await stopped.answer;
        expect(inserts(answer), answer).toBe(1);
        expect(answer).not.toMatch(/was ended|ended while this call waited/u);
        expect(rowOf(file, "R6")).toBe(8);
        expect(hiddenBeside(file)).toEqual([]);
      },
      SAVE_MS * 8,
    );
  }
});

it(
  "a stopped command says that the save it waited on was ended, though a later save wrote the file since",
  async () => {
    const file = await edited();
    const worker = await leftGoing(file);
    const stopped = runningShell(["look", file], ENV);
    await until(() => waitedOn(file));
    process.kill(stopped.pid, "SIGSTOP");
    process.kill(worker, "SIGKILL");
    const next = await shell(["save", file], ENV);
    expect(next.text).toMatch(/^The save of Strata\.xlsx was ended before it wrote anything/mu);
    expect(rowOf(file, "R6")).toBe(8);

    process.kill(stopped.pid, "SIGCONT");
    const { text } = await stopped.ended;
    expect(text).toMatch(/^The save of Strata\.xlsx was ended before it wrote anything/mu);
    expect(hiddenBeside(file)).toEqual([]);
  },
  SAVE_MS * 8,
);
