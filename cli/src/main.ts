// The ao program: `ao open|save|look <file.docx>` (cli.ts), and `ao mcp` (mcp.ts). The bundle and the single
// executable start here. A fault is no refusal: it prints on stderr and exits 2, so exit 1 stays a save that refused.
// A command's limit runs from the process's start, and the process ends with its answer: work the limit left behind
// ends with it, and so does every conversion it started (look.ts). A workbook's save runs in a worker of its own
// (going.ts). No signal handler is installed: a handler waits for the event loop, which the kernel's work can hold for
// minutes, while the default action ends the process at once, and each conversion ends with it.
import { progressTo } from "@agentic-office/service/ao";
import { aoCommand, saveWorker, WORKER_VAR } from "./going.ts";
import { limitOf } from "./limit.ts";
import { endConversions } from "@agentic-office/host/soffice";
import { serveAo } from "./mcp.ts";

const answer = (text: string, exit: number): void => {
  process.stdout.write(text, () => process.exit(exit));
};

async function main(args: readonly string[]): Promise<void> {
  if (args.length === 1 && args[0] === "mcp") return serveAo(process.env);
  process.on("exit", endConversions);
  progressTo((line) => process.stdout.write(`${line}\n`));
  const limit = limitOf(process.env, 0);
  const worker = process.env[WORKER_VAR];
  try {
    const said =
      worker === undefined
        ? await aoCommand(args, process.env, limit)
        : await saveWorker(args, process.env, worker, limit);
    answer(`${said.text}\n`, said.exit);
  } catch (error) {
    process.stderr.write(
      `ao: ${error instanceof Error ? (error.stack ?? error.message) : String(error)}\n`,
    );
    process.exit(2);
  }
}

await main(process.argv.slice(2));
