// A workbook save an `ao mcp` server left going is found by `ao save` from a shell whatever the shell's temporary
// folder, by whatever path it names the workbook, and wherever in the command the path stands: the shell's save waits
// for the going one and gives its receipt, and starts no second save of the same lines, which would insert the same
// rows twice.
import { spawn, type ChildProcessWithoutNullStreams } from "node:child_process";
import { appendFileSync, mkdirSync, readFileSync, symlinkSync, writeFileSync } from "node:fs";
import { basename, dirname, join } from "node:path";
import { XSheet } from "@agentic-office/bench/generator/xlsx";
import { afterEach, expect, it } from "vitest";
import { bookFile } from "./testing/books.ts";
import { answerIn, SAVE_MS } from "./testing/command.ts";
import { removeCopies } from "./testing/files.ts";
import { modelOf } from "@agentic-office/service/folder/xlsx";
import { builtAo } from "./testing/built.ts";

const MAIN = builtAo();
const ROWS = 3000;
const LAST = ROWS + 1;
const WAIT_S = String(SAVE_MS / 2000);
const RECEIPT =
  /^The save that went on after its call ended:\nSaved Strata\.xlsx: \d+ changes written\. Its pages are not drawn\.$/mu;
const servers: ChildProcessWithoutNullStreams[] = [];
afterEach(() => {
  for (const s of servers.splice(0)) s.kill();
  removeCopies();
});

/** A tool of the server called; its answer's text. */
type Call = (name: string, args: Readonly<Record<string, unknown>>) => Promise<string>;

/** `ao mcp` in a process of its own with `env`, spoken to on its standard input and output. */
async function server(env: Record<string, string>): Promise<Call> {
  const child = spawn(process.execPath, [MAIN, "mcp"], { env, stdio: "pipe" });
  servers.push(child);
  const waiting = new Map<number, (result: unknown) => void>();
  let buffer = "";
  child.stdout.on("data", (d: Buffer) => {
    buffer += d.toString();
    for (let i = buffer.indexOf("\n"); i >= 0; i = buffer.indexOf("\n")) {
      const line = buffer.slice(0, i);
      buffer = buffer.slice(i + 1);
      if (line.trim() === "") continue;
      const m = JSON.parse(line) as { id?: number; result?: unknown };
      if (m.id !== undefined) waiting.get(m.id)?.(m.result);
    }
  });
  let id = 0;
  const send = (m: object): void => {
    child.stdin.write(`${JSON.stringify({ jsonrpc: "2.0", ...m })}\n`);
  };
  const ask = (method: string, params: object): Promise<unknown> =>
    new Promise((done) => {
      id += 1;
      waiting.set(id, done);
      send({ id, method, params });
    });
  await ask("initialize", {
    protocolVersion: "2025-03-26",
    capabilities: {},
    clientInfo: { name: "test", version: "0" },
  });
  send({ method: "notifications/initialized" });
  return async (name, args) => {
    const r = (await ask("tools/call", { name, arguments: args })) as {
      content?: { text?: string }[];
    };
    return r.content?.[0]?.text ?? "";
  };
}

/** `ao save` with `args` from a shell with `env`; all it printed. */
async function shellSave(args: readonly string[], env: Record<string, string>): Promise<string> {
  const child = spawn(process.execPath, [MAIN, "save", ...args], { env, stdio: "pipe" });
  let text = "";
  child.stdout.on("data", (d: Buffer) => (text += d.toString()));
  child.stderr.on("data", (d: Buffer) => (text += d.toString()));
  await new Promise((done) => child.on("exit", done));
  return answerIn(text);
}

/** Sheet "Cores": a row of a code, a depth and a weight each. */
function cores(): XSheet {
  const s = new XSheet("Cores");
  s.line(1, 1, [{ v: "code" }, { v: "depth" }, { v: "weight" }]);
  for (let r = 2; r <= LAST; r++) s.line(r, 1, [{ v: `R${r}` }, { v: r % 50 }, { v: r * 1.5 }]);
  return s;
}

const mean = (band: string): string =>
  `=AVERAGEIFS(Cores!$C$2:$C$${LAST},Cores!$D$2:$D$${LAST},"${band}")`;

/** The lines of a save that takes seconds, with two rows inserted after row 5. */
function edited(file: string): void {
  const folder = `${file}.ao`;
  appendFileSync(join(folder, "book.md"), "Totals\n");
  appendFileSync(
    join(folder, "sheets/Cores.md"),
    `D1: middle\nD2:D${LAST}: =B2/2\ninsert 2 rows after 5\n`,
  );
  writeFileSync(
    join(folder, "sheets/Totals.md"),
    `A1: weight by depth\nA2: shallow\nB2: ${mean("<10")}\nA3: deep\nB3: ${mean(">=10")}\n`,
  );
}

/** The row of sheet "Cores" whose column A holds `code` in the saved file, among its first rows. */
function rowOf(file: string, code: string): number | null {
  const m = modelOf(new Uint8Array(readFileSync(file)));
  if (typeof m === "string") throw new Error(m);
  const s = m.model.sheets.find((x) => x.name === "Cores");
  for (let r = 1; r <= 12; r++) {
    const v = s?.cells.get(r, 1)?.cached;
    if (v?.kind === "text" && v.s === code) return r;
  }
  return null;
}

/**
 * A save through a server, its temporary folder `server-temp` beside the workbook, that outlasts the server's 1 s;
 * then `ao save` from a shell whose temporary folder is `temp`, with the words `asked` gives for the workbook. What
 * the server's save said, and what the shell's did once no save still went on.
 */
async function savedFromBoth(
  temp: string,
  asked: (file: string) => readonly string[],
): Promise<{ file: string; first: string; shell: string }> {
  const file = bookFile("Strata.xlsx", [cores()]);
  const dir = dirname(file);
  for (const t of new Set(["server-temp", temp])) mkdirSync(join(dir, t));
  const call = await server({ PATH: "", AO_LIMIT_S: "1", TMPDIR: join(dir, "server-temp") });
  await call("open", { path: file });
  edited(file);
  const first = await call("save", { path: file });
  const env = { PATH: "", AO_LIMIT_S: WAIT_S, TMPDIR: join(dir, temp) };
  const args = asked(file);
  let shell = await shellSave(args, env);
  if (shell.startsWith("Still saving")) shell = await shellSave(args, env);
  return { file, first, shell };
}

/** How many times a receipt in `text` names the rows inserted. */
const inserts = (text: string): number => text.split("2 rows inserted after row 5").length - 1;

it(
  "waits in a shell with another temporary folder for the save a server left going",
  async () => {
    const out = await savedFromBoth("shell-temp", (file) => [file]);
    expect(out.first).toMatch(/^Still saving: .* goes on in process \d+;/u);
    expect(out.shell).toMatch(RECEIPT);
    expect(inserts(out.shell)).toBe(1);
    expect(rowOf(out.file, "R6")).toBe(8);
  },
  SAVE_MS * 2,
);

it(
  "waits for it where the shell names the workbook through a linked folder",
  async () => {
    const out = await savedFromBoth("server-temp", (file) => {
      const link = join(dirname(file), "linked");
      symlinkSync(dirname(file), link);
      return [join(link, basename(file))];
    });
    expect(out.first).toMatch(/^Still saving: .* goes on in process \d+;/u);
    expect(out.shell).toMatch(RECEIPT);
    expect(inserts(out.shell)).toBe(1);
    expect(rowOf(out.file, "R6")).toBe(8);
  },
  SAVE_MS * 2,
);

it(
  "waits for it where the shell writes a switch before the workbook's path",
  async () => {
    const out = await savedFromBoth("server-temp", (file) => ["--author", "Ada Quill", file]);
    expect(out.first).toMatch(/^Still saving: .* goes on in process \d+;/u);
    expect(out.shell).toMatch(RECEIPT);
    expect(inserts(out.shell)).toBe(1);
    expect(rowOf(out.file, "R6")).toBe(8);
  },
  SAVE_MS * 2,
);
