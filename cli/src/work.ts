// ao's work, a bundle of its own that main.ts loads: a command of the command line (cli.ts), and the calls of ao mcp
// (mcp.ts). No top-level await: the executable loads it with require (assets.ts).
// A fault is no refusal: it prints on stderr and exits 2, so exit 1 stays a save that refused.
// A command's limit runs from the process's start, and the process ends with its answer: work the limit left behind
// ends with it, and so does every conversion it started (look.ts). A command given from a folder that is gone runs in
// the nearest one above it (shell-folder.ts). A workbook's save runs in a worker of its own
// (going.ts). No signal handler is installed: a handler waits for the event loop, which the kernel's work can hold for
// minutes, while the default action ends the process at once, and each conversion ends with it.
import { heard } from "@agentic-office/service/ao";
import { self, type Ahead } from "./ahead.ts";
import { runsAs } from "./check/apart.ts";
import { namedBy, pathsIn } from "./cli.ts";
import { aoCommand, saveWorker, WORKER_VAR } from "./going.ts";
import { limitOf } from "./limit.ts";
import { endConversions } from "@agentic-office/host/soffice";
import { aoServer, type AoServer } from "./mcp.ts";
import { inOneAnswer } from "./one-answer.ts";
import { faultSaid } from "./save-stopped.ts";
import { standing } from "./shell-folder.ts";

const answer = (text: string, exit: number): void => {
  process.stdout.write(text, () => process.exit(exit));
};

/** Runs a command and ends the process with its answer. `check`: the process that waits to run the check it asks for. */
export async function runCommand(given: readonly string[], check: Ahead | null = null): Promise<void> {
  const stands = standing(given, pathsIn(given), process.env);
  if (stands.k === "not") return answer(`${stands.said.text}\n`, stands.said.exit);
  const { args, after } = stands;
  process.on("exit", endConversions);
  runsAs(self(), check);
  const limit = limitOf(process.env, 0);
  const worker = process.env[WORKER_VAR];
  try {
    const said =
      worker === undefined
        ? await heard(
            (line) => process.stdout.write(`${line}\n`),
            () => aoCommand(args, process.env, limit),
          )
        : await saveWorker(args, process.env, worker, limit);
    answer(`${inOneAnswer(said, process.env)}\n${after === null ? "" : `${after}\n`}`, said.exit);
  } catch (error) {
    process.stderr.write(`ao: ${faultSaid(namedBy(args).verb, error)}\n`);
    process.exit(2);
  }
}

/** The server of ao mcp, whose saves of a workbook run as commands of this program. */
export function served(env: NodeJS.ProcessEnv): AoServer {
  process.on("exit", endConversions);
  runsAs(self());
  return aoServer(env, self());
}
