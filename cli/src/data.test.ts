// Where the launcher and ao keep their files: a sandbox such as Codex's can refuse ~/.cache, so each takes the first
// folder it can write, in one order, and ao takes the launcher's choice.
import { spawnSync } from "node:child_process";
import { createHash } from "node:crypto";
import { copyFileSync, mkdirSync, mkdtempSync, readFileSync, rmSync, writeFileSync } from "node:fs";
import { tmpdir } from "node:os";
import { join } from "node:path";
import { afterEach, describe, expect, it } from "vitest";
import { aoData } from "../build/assets.ts";

const LAUNCHER = join(import.meta.dirname, "../../plugin/skills/office/scripts/ao");
const PLATFORM = `${process.platform}-${process.arch}`;
const dirs: string[] = [];
afterEach(() => {
  for (const d of dirs.splice(0)) rmSync(d, { recursive: true, force: true });
});

/** A skill folder whose release is a stand-in program that prints the folder the launcher gave it. */
function skill(): { readonly root: string; readonly launcher: string } {
  const root = mkdtempSync(join(tmpdir(), "ao-data-"));
  dirs.push(root);
  const program = join(root, "release-ao");
  writeFileSync(program, '#!/bin/sh\nprintf "%s" "$AO_DATA"\n', { mode: 0o755 });
  const sha = createHash("sha256").update(readFileSync(program)).digest("hex");
  mkdirSync(join(root, "skill/scripts"), { recursive: true });
  const launcher = join(root, "skill/scripts/ao");
  copyFileSync(LAUNCHER, launcher);
  writeFileSync(join(root, "skill/scripts/release.txt"), `${PLATFORM} ${sha} ${program}\n`);
  return { root, launcher };
}

function launched(launcher: string, env: NodeJS.ProcessEnv): string {
  const r = spawnSync("sh", [launcher], {
    env: { PATH: process.env["PATH"], ...env },
    encoding: "utf8",
  });
  expect({ exit: r.status, stderr: r.stderr }).toEqual({ exit: 0, stderr: "" });
  return r.stdout;
}

describe("ao's folder", () => {
  it("is one of this user's in TMPDIR when the home folder cannot be written, for the launcher and for ao", () => {
    const { root, launcher } = skill();
    // A home under a file: no folder can be made in it, as a sandbox refuses one.
    writeFileSync(join(root, "file"), "");
    const env = { HOME: join(root, "file/home"), TMPDIR: join(root, "tmp") };
    mkdirSync(env.TMPDIR);
    const chosen = launched(launcher, env);
    expect(chosen).toBe(join(env.TMPDIR, `agentic-office-${String(process.getuid?.())}`));
    expect(aoData(env)).toBe(chosen);
    expect(aoData({ ...env, AO_DATA: chosen })).toBe(chosen);
  });

  it("is CLAUDE_PLUGIN_DATA when it can be written, and the cache folder when it cannot", () => {
    const { root, launcher } = skill();
    writeFileSync(join(root, "file"), "");
    const data = join(root, "plugin-data");
    const home = join(root, "home");
    expect(launched(launcher, { HOME: home, CLAUDE_PLUGIN_DATA: data })).toBe(data);
    const cache = join(home, ".cache/agentic-office");
    expect(launched(launcher, { HOME: home, CLAUDE_PLUGIN_DATA: join(root, "file/data") })).toBe(
      cache,
    );
    expect(aoData({ HOME: home, CLAUDE_PLUGIN_DATA: join(root, "file/data") })).toBe(cache);
  });

  it("is the cache folder on a system with no user ids, as Windows", () => {
    const root = mkdtempSync(join(tmpdir(), "ao-data-"));
    dirs.push(root);
    const getuid = Object.getOwnPropertyDescriptor(process, "getuid");
    Object.defineProperty(process, "getuid", { value: undefined, configurable: true });
    try {
      expect(aoData({ HOME: root })).toBe(join(root, ".cache/agentic-office"));
    } finally {
      if (getuid === undefined) Reflect.deleteProperty(process, "getuid");
      else Object.defineProperty(process, "getuid", getuid);
    }
  });
});
