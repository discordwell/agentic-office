// The receipt of a save that went on after its call ended is given once, by the next command on the workbook, before
// that command's own work: a shell that ends the command in the middle of it has shown the receipt by then, and a later
// command has none of it to give.
import { appendFileSync, existsSync, readFileSync } from "node:fs";
import { join } from "node:path";
import { afterEach, expect, it } from "vitest";
import { cores, editedLong, ENDS_S, inserts, recordOf, runningShell, server, shell, stopServers } from "./testing/book-save.ts";
import { bookFile } from "./testing/books.ts";
import { SAVE_MS } from "./testing/command.ts";
import { removeCopies } from "./testing/files.ts";

const ENV = { PATH: "", AO_LIMIT_S: ENDS_S };
afterEach(() => {
  stopServers();
  removeCopies();
});

async function until(seen: () => boolean): Promise<void> {
  const end = performance.now() + SAVE_MS * 4;
  while (!seen() && performance.now() < end) await new Promise((r) => setTimeout(r, 4));
  expect(seen()).toBe(true);
}

const WENT_ON = "The save that went on after its call ended:";

it(
  "is given though the command that took it is ended in its own work",
  async () => {
    const file = bookFile("Strata.xlsx", [cores()]);
    expect((await shell(["open", file], ENV)).exit).toBe(0);
    editedLong(file);
    expect(await (await server({ ...ENV, AO_LIMIT_S: "1" }))("save", { path: file })).toMatch(/^Still saving: /u);
    const [run, answer] = ["run.json", "answer.json"].map((name) => join(recordOf(file), name));
    await until(() => existsSync(answer ?? ""));

    appendFileSync(join(`${file}.ao`, "sheets/Cores.md"), "F2: sifted\n");
    const taker = runningShell(["save", file], ENV);
    // Its own save runs: a record of a save with a process and no answer yet.
    await until(() => !existsSync(answer ?? "") && existsSync(run ?? "") && /"pid":\d+/u.test(readFileSync(run ?? "", "utf8")));
    process.kill(taker.pid, "SIGKILL");
    const { text } = await taker.ended;
    expect(text).toContain(WENT_ON);
    expect(inserts(text), text).toBe(1);

    const next = (await shell(["save", file], ENV)).text;
    expect(next).toMatch(/^Saved Strata\.xlsx: 1 change written\./mu);
    expect(inserts(next)).toBe(0);
  },
  SAVE_MS * 8,
);
