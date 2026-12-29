// ao mcp says what it is and lists its tools before it loads the code that reads a document, so a client that starts it
// has the tools at once; a call finds that code loaded, or waits for it. The server's process keeps a log of the files
// it loads and of its answers, in their order.
import { spawn } from "node:child_process";
import { mkdtempSync, readFileSync, rmSync } from "node:fs";
import { tmpdir } from "node:os";
import { join } from "node:path";
import { afterEach, expect, it } from "vitest";

const MAIN = join(import.meta.dirname, "main.ts");
const dirs: string[] = [];
afterEach(() => {
  for (const d of dirs.splice(0)) rmSync(d, { recursive: true, force: true });
});

const LOGGED = `import { appendFileSync } from "node:fs"; import { registerHooks } from "node:module";
const log = (line) => appendFileSync(process.env.LOADS, line + "\\n");
registerHooks({ load(url, context, next) { log(url); return next(url, context); } });
const write = process.stdout.write.bind(process.stdout);
process.stdout.write = (...said) => { log("answer"); return write(...said); };`;

interface Answer {
  readonly id?: number;
  readonly result?: { readonly tools?: readonly unknown[]; readonly content?: readonly { readonly text: string }[] };
}

/** Asks a server of its own each request once the one before is answered: the answers, and its log. */
async function asked(requests: readonly { readonly method: string; readonly params: object }[]): Promise<{ readonly answers: Answer[]; readonly log: string[] }> {
  const dir = mkdtempSync(join(tmpdir(), "ao-first-"));
  dirs.push(dir);
  const LOADS = join(dir, "loads.txt");
  const hook = `data:text/javascript,${encodeURIComponent(LOGGED)}`;
  const server = spawn(process.execPath, ["--import", hook, MAIN, "mcp"], {
    env: { ...process.env, LOADS },
    stdio: ["pipe", "pipe", "ignore"],
  });
  const answers: Answer[] = [];
  const ask = (): void => {
    const next = requests[answers.length];
    if (next === undefined) server.stdin.end();
    else server.stdin.write(`${JSON.stringify({ jsonrpc: "2.0", id: answers.length, ...next })}\n`);
  };
  let held = "";
  server.stdout.on("data", (bytes: Buffer) => {
    const lines = (held + bytes.toString("utf8")).split("\n");
    held = lines.pop() ?? "";
    for (const line of lines) {
      answers.push(JSON.parse(line) as Answer);
      ask();
    }
  });
  ask();
  await new Promise((done) => server.on("exit", done));
  return { answers, log: readFileSync(LOADS, "utf8").trimEnd().split("\n") };
}

const HELLO = {
  method: "initialize",
  params: { protocolVersion: "2025-06-18", capabilities: {}, clientInfo: { name: "client", version: "1" } },
};
const LIST = { method: "tools/list", params: {} };
const OPEN = { method: "tools/call", params: { name: "open", arguments: { path: "/no/such/letter.docx" } } };
const reads = (log: readonly string[]): boolean => log.some((l) => l.includes("/engine/service/"));

it("answers the first two requests before the code of any format is loaded", async () => {
  const { answers, log } = await asked([HELLO, LIST]);
  expect(answers[1]?.result?.tools).toHaveLength(8);
  expect(reads(log.slice(0, log.indexOf("answer", log.indexOf("answer") + 1)))).toBe(false);
}, 60_000);

it.each([
  ["after the list", [HELLO, LIST, OPEN]],
  ["before any list", [HELLO, OPEN]],
])("answers a call %s", async (_, requests) => {
  const { answers, log } = await asked(requests);
  expect(answers.at(-1)?.result?.content?.[0]?.text).toContain("/no/such/letter.docx");
  expect(reads(log)).toBe(true);
}, 60_000);
