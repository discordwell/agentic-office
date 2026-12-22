// Where a bundled ao finds its worker modules and PDFium's WebAssembly (bundle.ts rewrites each `new URL` of a
// worker or a WebAssembly file to aoAsset). Beside the bundle they are files next to ao.mjs. Inside the single
// executable they are its assets, written once to ao's folder under the build's name, since a worker starts from a
// file and the worker host reads its files from disk. The bundle, its test and sessions.ts (ao's folder) import it.
import { existsSync, mkdirSync, renameSync, rmSync, statSync, writeFileSync } from "node:fs";
import { createRequire, enableCompileCache } from "node:module";
import { join } from "node:path";
import { getAsset, getAssetKeys, getRawAsset, isSea } from "node:sea";
import { fileURLToPath, pathToFileURL } from "node:url";

/** An empty file in each folder ao keeps its files in, by which a command with another choice knows it as ao's. */
export const AO_MARK = ".ao-folder";

/** The asset that names the build: its folder's name inside ao's folder. */
export const BUILD_ID = "build-id";

let base: URL | null = null;

const named = (env: NodeJS.ProcessEnv, key: string): string | null => {
  const v = env[key];
  return v === undefined || v === "" ? null : v;
};

/**
 * Whether ao may keep its files in `dir`: it can be made and written, and it is this user's. A client's sandbox may
 * refuse writes outside its workspace and the temporary folder; a folder another user owns in a shared /tmp could
 * hold planted files.
 */
function usable(dir: string): boolean {
  try {
    mkdirSync(dir, { recursive: true, mode: 0o700 });
    // Windows has no user ids: there process.getuid is undefined, and every folder's uid is 0.
    const uid = process.getuid?.();
    if (uid !== undefined && statSync(dir).uid !== uid) return false;
    const probe = join(dir, `.ao-probe.${process.pid}`);
    writeFileSync(probe, "");
    renameSync(probe, join(dir, AO_MARK));
    return true;
  } catch {
    return false;
  }
}

/**
 * The folders ao may keep its files in, in the launcher's order: its choice (AO_DATA), CLAUDE_PLUGIN_DATA, the user's
 * cache folder, and one of this user's in the temporary folder. A command run by Claude Code's Bash tool has no
 * CLAUDE_PLUGIN_DATA, and a hook or ao mcp has it, so their choices can differ.
 */
export function aoFolders(env: NodeJS.ProcessEnv): string[] {
  const home = named(env, "HOME");
  const cache = named(env, "XDG_CACHE_HOME") ?? (home === null ? null : join(home, ".cache"));
  return [
    named(env, "AO_DATA"),
    named(env, "CLAUDE_PLUGIN_DATA"),
    cache === null ? null : join(cache, "agentic-office"),
    join(named(env, "TMPDIR") ?? "/tmp", `agentic-office-${String(process.getuid?.())}`),
  ].filter((d) => d !== null);
}

/** ao's folder, as the launcher chooses it: the first usable of aoFolders. */
export function aoData(env: NodeJS.ProcessEnv): string {
  const tried = aoFolders(env);
  const dir = tried.find(usable);
  if (dir === undefined) throw new Error(`ao: none of ${tried.join(", ")} can be written`);
  return dir;
}

/** The executable's assets as files, written by temporary name and rename, the folder marked whole last. */
function extracted(): URL {
  const dir = join(aoData(process.env), getAsset(BUILD_ID, "utf8"));
  const whole = join(dir, ".whole");
  if (!existsSync(whole)) {
    mkdirSync(dir, { recursive: true });
    for (const key of getAssetKeys()) {
      const temp = join(dir, `.${key}.${process.pid}`);
      writeFileSync(temp, new Uint8Array(getRawAsset(key)));
      renameSync(temp, join(dir, key));
    }
    writeFileSync(whole, "");
  }
  return pathToFileURL(`${dir}/`);
}

/** The file a worker or a WebAssembly part was built to; a part this build does not carry throws when asked for. */
export function aoAsset(name: string): URL {
  base ??= isSea() ? extracted() : new URL("./", import.meta.url);
  const url = new URL(name, base);
  if (!existsSync(url)) throw new Error(`${name} is not carried by this build of ao`);
  return url;
}

/**
 * A bundle of this build as a module. The executable's own module may import no file, and require may. Its code as Node
 * compiled it is kept beside it in ao's folder, so the next start need not compile it: that is some 0.3 s of 0.7.
 */
export function aoModule(name: string): unknown {
  const url = aoAsset(name);
  if (isSea()) enableCompileCache(fileURLToPath(new URL("compiled", url)));
  return createRequire(url)(fileURLToPath(url));
}
