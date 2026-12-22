// The folder a check's process makes its copies of the document in, gone once the check has ended, however it did. That
// process is ended in the midst of its work at a limit, and the command that waits on it may be killed too, past any
// clean-up of its own: so a shell of its own waits for the end of either.
import { spawn } from "node:child_process";
import { mkdtempSync, rmSync } from "node:fs";
import { tmpdir } from "node:os";
import { join } from "node:path";

/**
 * It reads the check's process, and then that this one ended; where the command goes before that, it ends the process
 * itself. What the check started, LibreOffice, ends a moment after it and may still write a file.
 */
const REMOVES = 'read -r pid; read -r ended || kill -KILL "$pid"; rm -rf "$1" || { sleep 0.3; rm -rf "$1"; }';

export interface OwnCopies {
  /** Undefined where none can be made, as in a sandbox: each copy then finds that out by itself. */
  readonly dir: string | undefined;
  /** Names the check's process; undefined where none came to be. */
  readonly usedBy: (pid: number | undefined) => void;
  /** Removes the folder, once that process has ended. */
  readonly removed: () => Promise<void>;
}

const NONE: OwnCopies = { dir: undefined, usedBy: () => undefined, removed: () => Promise.resolve() };

export function ownCopies(): OwnCopies {
  let dir: string;
  try {
    dir = mkdtempSync(join(tmpdir(), "ao-check-"));
  } catch {
    return NONE;
  }
  const shell = spawn("/bin/sh", ["-c", REMOVES, "ao", dir], { detached: true, stdio: ["pipe", "ignore", "ignore"] });
  const over = new Promise<void>((resolve) => {
    shell.once("close", () => resolve());
    // A system with no shell there: this process removes it, where it comes to that.
    shell.once("error", () => resolve());
  });
  shell.stdin.on("error", () => undefined);
  return {
    dir,
    usedBy: (pid) => void shell.stdin.write(`${pid ?? ""}\n`),
    removed: async () => {
      shell.stdin.end("ended\n");
      await over;
      rmSync(dir, { recursive: true, force: true, maxRetries: 3, retryDelay: 100 });
    },
  };
}
