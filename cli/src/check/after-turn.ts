// What ao check looks for once a turn is over. A person waits for a turn's end, and with a model that sure faults alone
// hold it seldom has more to say: so the turn's end looks for those, and leaves the documents it found none in on a list,
// `rest` in the session's folder of copies. The plugin's Stop hook starts one process for it (plugin/hooks/stop.sh),
// which holds up nobody; what it finds stands beside the next request (turn-end.ts). That request waits a while for it
// (plugin/hooks/start.sh), and goes on without it, beside it: then the request after is told, of the documents that
// nobody wrote meanwhile. The process works as long as its list is there and Claude runs: the hooks take the list away
// where a later turn changed documents itself, or where the session ends, and what a session's end cut off begins again
// with the next request of the session.
import { existsSync, readFileSync, renameSync, rmSync } from "node:fs";
import { dirname, join } from "node:path";
import { readJson } from "@agentic-office/host/state";
import { copiesDue, RestSchema } from "./copies.ts";
import { afterTurn, copiesOf } from "./copy-of.ts";
import { TurnEnd } from "./turn-end.ts";

/** How often the process looks whether its list is there still. */
const LOOKS_MS = 100;

/** Whether the process that the session runs in, whose number `at` holds, is there still. */
function isRunning(at: string): boolean {
  try {
    process.kill(Number(readFileSync(at, "utf8")), 0);
    return true;
  } catch (error) {
    return (error as NodeJS.ErrnoException).code === "EPERM";
  }
}

/** Looks at what the last turn of session `id` left, and leaves what is found beside the session's next request. */
export async function lookAfter(id: string, nameOf: (file: string) => string, given: NodeJS.ProcessEnv, start: number): Promise<void> {
  const env = afterTurn(given);
  const look = copiesOf(id, env);
  if (look === null) return;
  const dir = dirname(look);
  const list = join(dir, "rest");
  // What a check started ends with this process (own-copies.ts).
  const looks = setInterval(() => {
    if (!existsSync(list)) process.exit(0);
    if (isRunning(join(dir, "pid"))) return;
    renameSync(list, join(dir, "cut"));
    process.exit(0);
  }, LOOKS_MS);
  try {
    const rest = readJson(list, RestSchema);
    if (rest === null) return;
    const end = new TurnEnd(null, true, rest.record);
    await copiesDue(id, rest.reply, nameOf, env, start, end, new Map(rest.files.map(({ file, told }) => [file, new Set(told)])));
    if (existsSync(list)) end.leave(id, nameOf, env);
  } finally {
    clearInterval(looks);
    rmSync(look, { recursive: true, force: true });
    rmSync(list, { force: true });
  }
}
