// Whether a program ao started still works. A LibreOffice that waits for something that never comes, a lock or a window
// nobody sees, uses no processor time, and ao would wait for it to the end of its own limit; one that converts a long
// file uses it all the while. So the process group of a conversion is looked at once a second, and one that did nothing
// for some seconds on end is given up. A program that hangs in a loop is not told from one that works.
import { execFile } from "node:child_process";
import { readdirSync, readFileSync } from "node:fs";

/** A process group as it stands: the processor time it has used, and whether it runs or waits for a disk right now. */
export interface GroupNow {
  readonly cpuMs: number;
  readonly busy: boolean;
}

/** /proc/<pid>/stat counts time in these, on every Linux. */
const TICK_MS = 10;

/** `group`'s share of one /proc/<pid>/stat; null for a process of another group. The name in it can hold spaces. */
function ofStat(stat: string, group: number): GroupNow | null {
  const [state = "", , pgrp, ...rest] = stat.slice(stat.lastIndexOf(")") + 2).split(" ");
  if (Number(pgrp) !== group) return null;
  // The time of the process and of its children that ended, in user and in system mode.
  const ticks = rest.slice(8, 12).reduce((sum, n) => sum + Number(n), 0);
  return { cpuMs: ticks * TICK_MS, busy: /[RD]/u.test(state) };
}

/** `group`'s share of one line of `ps -A -o pgid=,stat=,time=`: "  512 S+   0:01.27", or "01:02:03" for the time. */
function ofPs(line: string, group: number): GroupNow | null {
  const [pgid, state = "", time = ""] = line.trim().split(/\s+/u);
  if (Number(pgid) !== group) return null;
  const seconds = time.split(/[:-]/u).reduce((sum, n) => sum * 60 + Number(n), 0);
  return { cpuMs: Math.round(seconds * 1000), busy: /[RUD]/u.test(state) };
}

/** The group's processes together; null where none is seen, and nothing is known of it. */
function together(each: readonly (GroupNow | null)[]): GroupNow | null {
  const own = each.filter((g) => g !== null);
  return own.length === 0
    ? null
    : { cpuMs: own.reduce((sum, g) => sum + g.cpuMs, 0), busy: own.some((g) => g.busy) };
}

export const groupInPs = (table: string, group: number): GroupNow | null =>
  together(table.split("\n").map((line) => ofPs(line, group)));

function statOf(pid: string): string {
  try {
    return readFileSync(`/proc/${pid}/stat`, "utf8");
  } catch {
    // It ended since the folder was read.
    return "";
  }
}

/** The group on this machine; null where the machine does not say. */
function groupNow(group: number): Promise<GroupNow | null> {
  if (process.platform === "linux")
    return Promise.resolve(
      together(readdirSync("/proc").filter((name) => /^\d+$/u.test(name)).map((pid) => ofStat(statOf(pid), group))),
    );
  return new Promise((resolve) => {
    execFile("/bin/ps", ["-A", "-o", "pgid=,stat=,time="], (error, out) => {
      resolve(error === null ? groupInPs(out, group) : null);
    });
  });
}

/** Less than this in a whole silence is a program's own timers, no work. */
const WORK_MS = 50;
const EVERY_MS = 1_000;
/** macOS looks a program over before its first start, for longer than a silence, while the program does nothing. */
const FIRST_START_S = process.platform === "darwin" ? 20 : 0;

/**
 * Calls `silent` once the group did no work for `seconds`, counted in looks, so neither a machine that slept nor an ao
 * that was busy itself reads as a silence. The answer ends the watch.
 */
export function watchWork(group: number, seconds: number, silent: () => void): () => void {
  let [had, quiet, worked] = [0, 0, false];
  let looking = false;
  const look = async (): Promise<void> => {
    const now = await groupNow(group);
    const works = now === null || now.busy || Math.abs(now.cpuMs - had) >= WORK_MS;
    if (works) [had, quiet, worked] = [now?.cpuMs ?? had, 0, worked || (now?.cpuMs ?? 0) >= WORK_MS];
    else quiet++;
    if (quiet < (worked ? seconds : Math.max(seconds, FIRST_START_S))) return;
    clearInterval(timer);
    silent();
  };
  const timer = setInterval(() => {
    if (looking) return;
    looking = true;
    void look().finally(() => (looking = false));
  }, EVERY_MS);
  return () => clearInterval(timer);
}
