// The folder of the shell that runs ao, where that is a document's folder a close removes, or one that is gone
// already. A shell whose folder is gone fails its next command, and so did ao there: Node.js has no working folder to
// give it. ao then stands in the nearest folder above it that is still there, and takes each path as the shell names it.
import { existsSync, readdirSync, readFileSync, readlinkSync, realpathSync, rmSync } from "node:fs";
import { dirname, isAbsolute, join, relative, resolve } from "node:path";
import type { Said } from "./verbs.ts";

/** Whether `path` is `dir` or inside it. */
export function within(dir: string, path: string): boolean {
  const rel = relative(dir, path);
  return rel === "" || (!rel.startsWith("..") && !isAbsolute(rel));
}

const APART = "AO_SHELLS_APART";
/** Whether the shells that work on a document do not run this ao: ao mcp and a save it runs in a process of its own. */
let apart = process.env[APART] === "1";

/** Says so of this process, and gives `env` for the processes it runs, which are told so by it. */
export function shellsApart(env: NodeJS.ProcessEnv): NodeJS.ProcessEnv {
  apart = true;
  return { ...env, [APART]: "1" };
}

/** Every process of this user, and the folder it works in, where the system shows them. */
const everyFolder = (): string[] => {
  if (!existsSync("/proc/self/cwd")) return [];
  return readdirSync("/proc").flatMap((pid) => {
    try {
      return /^\d+$/u.test(pid) ? [readlinkSync(`/proc/${pid}/cwd`)] : [];
    } catch {
      // Another user's process, or one that ended.
      return [];
    }
  });
};

/** The most processes above ao asked for their folder: a shell, what it runs ao through, and theirs. */
const ABOVE = 16;

/**
 * The working folders of ao and, where the system shows them (/proc, on Linux), of the processes that run it: a
 * close given as `(cd .. && ao close file)` runs outside the folder its shell stays in. Where no shell runs ao, those
 * of every process: a client's shell stands beside its ao mcp, not above it.
 */
function workingFolders(): string[] {
  if (apart) return everyFolder();
  const out: string[] = [];
  try {
    out.push(process.cwd());
    let pid = process.ppid;
    for (let n = 0; n < ABOVE && pid > 1; n++) {
      out.push(readlinkSync(`/proc/${pid}/cwd`));
      // "4021 (bash) S 4019 …": the name in brackets may hold any sign.
      pid = Number(/^\d+ \(.*\) \S (\d+)/su.exec(readFileSync(`/proc/${pid}/stat`, "utf8"))?.[1]);
    }
  } catch {
    // No such folder or process, another user's process, or a system with no /proc.
  }
  return out;
}

/** Whether ao, or a shell that runs it, stands inside `dir`. */
export function shellInside(dir: string): boolean {
  const real = realpathSync(dir);
  return workingFolders().some((x) => within(real, x));
}

/**
 * The last line of a close that removed `dirs`, where the shell came from inside one of them with the cd before the
 * close, as `cd .. && ao close file` does: a tool that starts each command where the last one ended may start there
 * again. `to`: the document's folder. null: the shell came from elsewhere. Said of any close where no shell runs ao.
 */
export function cameFrom(dirs: readonly string[], to: string): string | null {
  // ao mcp cannot see where a client's next command starts: most start each in a new shell, where the last one ended.
  if (apart)
    return `If the last command of your shell ended inside ${dirs.join(" or ")}, begin its next one with cd "${to}": a command that starts in a folder that is gone fails.`;
  const last = process.env["OLDPWD"];
  if (last === undefined || !isAbsolute(last) || !dirs.some((d) => within(d, last))) return null;
  return `${last}, where this shell was before, is gone with it: a command that starts there fails, so begin the next one with cd "${to}".`;
}

/** A path a command names, by its place in the words given. */
export interface PathAt {
  readonly at: number;
  readonly path: string;
}

/** A command as ao runs it, and what its answer adds; or the answer, where a path it names cannot be found. */
export type Standing =
  | { readonly k: "runs"; readonly args: readonly string[]; readonly after: string | null }
  | { readonly k: "not"; readonly said: Said };

/**
 * The command's words where its folder is there: as given. Where it is gone, ao goes to the nearest folder above it,
 * by the shell's own PWD, and each of its `paths` is given whole: one that is there from the folder that is gone
 * (../a.docx), or from the one above it, as a document is named from inside its own folder.
 */
export function standing(
  args: readonly string[],
  paths: readonly PathAt[],
  env: NodeJS.ProcessEnv,
): Standing {
  try {
    process.cwd();
    return { k: "runs", args, after: null };
  } catch {
    // Gone.
  }
  const pwd = env["PWD"];
  const was = pwd !== undefined && isAbsolute(pwd) ? pwd : null;
  let up = was ?? "/";
  while (!existsSync(up)) up = dirname(up);
  process.chdir(up);
  const gone = `the folder this shell is in${was === null ? "" : `, ${was},`} is gone`;
  const cd = was === null ? "cd to a folder that is there" : `run cd "${up}"`;
  // A folder laid out again under its old name is there by name, while the shell still stands in the one removed.
  const whole = (path: string): string | null =>
    isAbsolute(path)
      ? path
      : ([resolve(was ?? up, path), join(up, path)].find((x) => existsSync(x)) ?? null);
  const out = [...args];
  for (const { at, path } of up === was ? [] : paths) {
    const found = whole(path);
    if (found === null)
      return {
        k: "not",
        said: {
          exit: 2,
          text: `ao: ${gone}, and ${path} is not found from there: ${cd}, then give the command again, or give its whole path.`,
        },
      };
    out[at] = out[at] === path ? found : (out[at] ?? "").replace(path, () => found);
  }
  return {
    k: "runs",
    args: out,
    after: `Note: ${gone}: ${cd} before its next command.`,
  };
}

/**
 * `dir` removed with all it holds, but for the folders on the way to the shell's, which stay, empty: a shell whose
 * folder is gone fails its next command, and one that records its folder after each command (cmd && pwd -P) fails
 * the close itself, as Claude Code's Bash tool reported exit 1 after a good close. Whether a folder stayed.
 */
function removedAround(dir: string): boolean {
  if (!shellInside(dir)) {
    rmSync(dir, { recursive: true, force: true });
    return false;
  }
  for (const e of readdirSync(dir, { withFileTypes: true }))
    if (e.isDirectory()) removedAround(join(dir, e.name));
    else rmSync(join(dir, e.name), { force: true });
  return true;
}

/** Each folder removed as removedAround does: whether one stayed for the shell inside it, and those that cannot be. */
export function removedAll(dirs: readonly string[]): { readonly inside: boolean; readonly stuck: readonly string[] } {
  const stuck: string[] = [];
  let inside = false;
  for (const dir of dirs)
    try {
      inside = removedAround(dir) || inside;
    } catch {
      stuck.push(dir);
    }
  return { inside, stuck };
}
