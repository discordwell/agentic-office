// What the tests of a workbook's save in a process of its own share: an `ao mcp` server and shell commands as real
// processes, a workbook whose save takes seconds, and the place of a going save's record.
import { spawn, type ChildProcess, type ChildProcessWithoutNullStreams } from "node:child_process";
import { appendFileSync, readdirSync, readFileSync, writeFileSync } from "node:fs";
import { basename, dirname, join } from "node:path";
import { XSheet } from "@agentic-office/bench/generator/xlsx";
import { modelOf } from "@agentic-office/service/folder/xlsx";
import { answerIn } from "./command.ts";
import { builtAo } from "./built.ts";
import { endsWith } from "./ends-with.ts";

const MAIN = builtAo();
const ROWS = 3000;
const LAST = ROWS + 1;

/**
 * The limit, in seconds, of a call that is to answer once its save has ended: past what a save here takes however busy
 * the machine. At a limit the save outlasts, the call says that it goes on, which is true, and its lines are not in
 * the file yet.
 */
export const ENDS_S = "600";

/** A tool of the server called; its answer's text. */
export type Call = (name: string, args: Readonly<Record<string, unknown>>) => Promise<string>;

const servers: ChildProcessWithoutNullStreams[] = [];
const shells = new Set<ChildProcess>();
/**
 * Ends every server a test started and every shell command still running, and with each the save it waits on; one a
 * test stopped with a signal goes on first, as a stopped process ends of no other signal it handles.
 */
export function stopServers(): void {
  for (const s of [...servers.splice(0), ...shells]) {
    s.kill("SIGTERM");
    s.kill("SIGCONT");
  }
  shells.clear();
}
process.once("exit", stopServers);

/** Stops a process a test started, as Ctrl-Z does. */
export function stop(pid: number): void {
  endsWith(process.pid, pid);
  process.kill(pid, "SIGSTOP");
}

/** `ao mcp` in a process of its own with `env`, spoken to on its standard input and output. */
export async function server(env: Record<string, string>): Promise<Call> {
  return (await runningServer(env)).call;
}

/** The same server with its process's number, to stop it and let it go on by a signal. */
export async function runningServer(
  env: Record<string, string>,
): Promise<{ readonly pid: number; readonly call: Call }> {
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
  const call: Call = async (name, args) => {
    const r = (await ask("tools/call", { name, arguments: args })) as {
      content?: { text?: string }[];
    };
    return r.content?.[0]?.text ?? "";
  };
  return { pid: child.pid ?? 0, call };
}

/** What a shell command printed, how it ended and how long it took. */
export interface Shell {
  readonly exit: number | null;
  readonly text: string;
  readonly ms: number;
}

/** `ao` with `args` from a shell with `env`. */
export const shell = (args: readonly string[], env: Record<string, string>): Promise<Shell> =>
  runningShell(args, env).ended;

/** The same command with its process's number, to stop it and let it go on by a signal. */
export function runningShell(
  args: readonly string[],
  env: Record<string, string>,
): { readonly pid: number; readonly ended: Promise<Shell> } {
  const start = performance.now();
  const child = spawn(process.execPath, [MAIN, ...args], { env, stdio: "pipe" });
  shells.add(child);
  let text = "";
  child.stdout.on("data", (d: Buffer) => (text += d.toString()));
  child.stderr.on("data", (d: Buffer) => (text += d.toString()));
  const ended = new Promise<Shell>((done) =>
    child.on("close", (exit) => {
      shells.delete(child);
      done({ exit, text: answerIn(text), ms: performance.now() - start });
    }),
  );
  return { pid: child.pid ?? 0, ended };
}

/** Sheet "Cores": a row of a code, a depth and a weight each. */
export function cores(): XSheet {
  const s = new XSheet("Cores");
  s.line(1, 1, [{ v: "code" }, { v: "depth" }, { v: "weight" }]);
  for (let r = 2; r <= LAST; r++) s.line(r, 1, [{ v: `R${r}` }, { v: r % 50 }, { v: r * 1.5 }]);
  return s;
}

const mean = (band: string): string =>
  `=AVERAGEIFS(Cores!$C$2:$C$${LAST},Cores!$D$2:$D$${LAST},"${band}")`;

/** The lines of a save that takes seconds, with two rows inserted after row 5, written into the workbook's folder. */
export function editedLong(file: string): void {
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

/** How many times a receipt in `text` names the rows inserted. */
export const inserts = (text: string): number =>
  text.split("2 rows inserted after row 5").length - 1;

/** The row of sheet "Cores" whose column A holds `code` in the saved file, among its first rows. */
export function rowOf(file: string, code: string): number | null {
  const m = modelOf(new Uint8Array(readFileSync(file)));
  if (typeof m === "string") throw new Error(m);
  const s = m.model.sheets.find((x) => x.name === "Cores");
  for (let r = 1; r <= 12; r++) {
    const v = s?.cells.get(r, 1)?.cached;
    if (v?.kind === "text" && v.s === code) return r;
  }
  return null;
}

/** Where the record of a going save of `file` is kept. */
export const recordOf = (file: string): string =>
  join(dirname(file), `.${basename(file)}.ao-save`);

/** The names in the workbook's folder that begin with a dot: what ao left there of its saves. */
export const hiddenBeside = (file: string): string[] =>
  readdirSync(dirname(file)).filter((name) => name.startsWith("."));
