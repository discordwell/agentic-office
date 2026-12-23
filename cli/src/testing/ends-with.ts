// A process that stands stopped hears no signal but the last one, so a test run that is killed itself would leave it
// standing for good.
import { spawn } from "node:child_process";

const WATCH = 'while kill -0 "$1" && kill -0 "$2"; do /bin/sleep 1 || exit; done 2> /dev/null; kill -KILL "$2" 2> /dev/null';

/** Ends the process `pid` within a second or two of the end of `run`, however that comes. */
export const endsWith = (run: number, pid: number): void =>
  spawn("/bin/sh", ["-c", WATCH, "sh", String(run), String(pid)], { detached: true, stdio: "ignore" }).unref();
