// What the tests of a save in a process of its own share: an `ao mcp` server and shell commands as real processes.
import { spawn, type ChildProcess, type ChildProcessWithoutNullStreams } from "node:child_process";
import { answerIn } from "./command.ts";
import { builtAo } from "./built.ts";

const MAIN = builtAo();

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
/** Ends every server a test started and every shell command still running, and with each the save it waits on. */
export function stopServers(): void {
  for (const s of [...servers.splice(0), ...shells]) s.kill("SIGTERM");
  shells.clear();
}
process.once("exit", stopServers);

/** `ao mcp` in a process of its own with `env`, spoken to on its standard input and output. */
export async function server(env: Record<string, string>): Promise<Call> {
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

/** What a shell command printed, how it ended and how long it took. */
export interface Shell {
  readonly exit: number | null;
  readonly text: string;
  readonly ms: number;
}

/** `ao` with `args` from a shell with `env`. */
export function shell(args: readonly string[], env: Record<string, string>): Promise<Shell> {
  const start = performance.now();
  const child = spawn(process.execPath, [MAIN, ...args], { env, stdio: "pipe" });
  shells.add(child);
  let text = "";
  child.stdout.on("data", (d: Buffer) => (text += d.toString()));
  child.stderr.on("data", (d: Buffer) => (text += d.toString()));
  return new Promise<Shell>((done) =>
    child.on("close", (exit) => {
      shells.delete(child);
      done({ exit, text: answerIn(text), ms: performance.now() - start });
    }),
  );
}
