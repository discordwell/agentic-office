// The plugin as it is installed: its skill's few words, the launcher that fetches the program its table names and runs
// nothing else, and the folder that the launcher and ao keep their files in.
import { spawnSync } from "node:child_process";
import { createHash } from "node:crypto";
import { accessSync, constants, cpSync, existsSync, mkdirSync, mkdtempSync, readdirSync, readFileSync, rmSync, symlinkSync, utimesSync, writeFileSync } from "node:fs";
import { tmpdir } from "node:os";
import { delimiter, join } from "node:path";
import { gzipSync } from "node:zlib";
import { afterEach, beforeEach, expect, test } from "vitest";
import { aoData } from "../build/assets.ts";
import { AO_INSTRUCTIONS } from "./mcp.ts";

const REPO = join(import.meta.dirname, "../..");
const read = (...path: string[]): string => readFileSync(join(REPO, ...path), "utf8");
let root = "";
beforeEach(() => {
  root = mkdtempSync(join(tmpdir(), "ao-plugin-"));
});
afterEach(() => rmSync(root, { recursive: true, force: true }));

test("the skill has at most 60 words, names the four formats, ao look and ao open, and speaks of tracked changes once", () => {
  const [, head = "", body = ""] = read("plugin/skills/office/SKILL.md").split("---");
  const description = /description: "(.*)"/u.exec(head)?.[1] ?? "";
  expect(`${description} ${body}`.split(/\s+/u).filter((w) => w !== "").length).toBeLessThanOrEqual(60);
  for (const named of ["Word", "Excel", "PowerPoint", "PDF", "ao look <file>", "ao open <file>"]) expect(description).toContain(named);
  const said = (text: string): number => text.match(/track|redline/giu)?.length ?? 0;
  expect([description, body, AO_INSTRUCTIONS].map(said)).toEqual([1, 0, 0]);
});

test("the marketplace lists the one plugin, and each of its hooks runs a script that it holds", () => {
  const { plugins } = JSON.parse(read(".claude-plugin/marketplace.json")) as { plugins: { name: string; source: string }[] };
  expect(plugins.map((p) => [p.name, p.source])).toEqual([["office", "./plugin"]]);
  expect(JSON.parse(read("plugin/.claude-plugin/plugin.json"))).toMatchObject({ name: "office" });
  const { hooks } = JSON.parse(read("plugin/hooks/hooks.json")) as { hooks: Record<string, { hooks: { command: string }[] }[]> };
  expect(Object.keys(hooks)).toEqual(["UserPromptSubmit", "Stop"]);
  for (const { command } of Object.values(hooks).flat().flatMap((h) => h.hooks)) {
    const script = /^sh "\$\{CLAUDE_PLUGIN_ROOT\}\/(hooks\/[a-z-]+\.sh)"/u.exec(command)?.[1] ?? "?";
    expect(existsSync(join(REPO, "plugin", script)), command).toBe(true);
  }
});

const PROGRAM = Buffer.from('#!/bin/sh\nprintf "%s" "heron $* in $AO_DATA"\n');
const sha256 = (bytes: Uint8Array): string => createHash("sha256").update(bytes).digest("hex");
const PLATFORMS = ["linux-x64", "linux-arm64", "darwin-arm64", "darwin-x64"];

/** An installed copy of the plugin whose table names `sha` and a file called `name` that holds `bytes`, run once. */
function launched(name: string, bytes: Uint8Array, sha = sha256(PROGRAM), env: NodeJS.ProcessEnv = {}): { exit: number | null; out: string; err: string } {
  const copy = join(root, "installed");
  cpSync(join(REPO, "plugin"), copy, { recursive: true, dereference: true });
  writeFileSync(join(root, name), bytes);
  writeFileSync(join(copy, "skills/office/scripts/release.txt"), PLATFORMS.map((p) => `${p} ${sha} ${join(root, name)}\n`).join(""));
  const r = spawnSync("/bin/sh", [join(copy, "bin/ao"), "look", "Reeds.docx"], { encoding: "utf8", env: { PATH: process.env["PATH"] ?? "", HOME: root, TMPDIR: root, CLAUDE_PLUGIN_DATA: join(root, "data"), ...env } });
  return { exit: r.status, out: r.stdout, err: r.stderr };
}
const kept = (): string[] => (existsSync(join(root, "data", sha256(PROGRAM))) ? readdirSync(join(root, "data", sha256(PROGRAM))) : []);

/** A PATH that holds the tools the launcher uses but gzip. */
function withoutGzip(): string {
  const bin = join(root, "bin");
  mkdirSync(bin);
  const runs = (file: string): boolean => {
    try {
      accessSync(file, constants.X_OK);
      return true;
    } catch {
      return false;
    }
  };
  for (const tool of "awk chmod cp cut dirname id mkdir mv rm sh sha256sum shasum uname".split(" ")) {
    const at = (process.env["PATH"] ?? "").split(delimiter).map((d) => join(d, tool)).find(runs);
    if (at !== undefined) symlinkSync(at, join(bin, tool));
  }
  return bin;
}

test("an installed copy runs the program whose SHA-256 its table names, packed or plain, and keeps it", () => {
  const ran = { exit: 0, out: `heron look Reeds.docx in ${join(root, "data")}`, err: "" };
  expect([launched("heron.gz", gzipSync(PROGRAM)), kept()]).toEqual([ran, ["ao"]]);
  rmSync(join(root, "data"), { recursive: true });
  expect(launched("heron", PROGRAM, sha256(PROGRAM), { PATH: withoutGzip() })).toEqual(ran);
});

test("a file that is another program, that was cut short or that cannot be unpacked is not run and not kept, and one sentence says why", () => {
  const whole = gzipSync(PROGRAM);
  const other = Buffer.from("#!/bin/sh\necho bittern\n");
  for (const [bytes, env, says] of [
    [gzipSync(other), {}, `SHA-256 ${sha256(other)}, not the ${sha256(PROGRAM)}`],
    [whole.subarray(0, whole.length - 12), {}, "heron.gz could not be unpacked: not run"],
    [whole, { PATH: withoutGzip() }, "ao: the program is unpacked with gzip, which is not on the PATH: install gzip and run ao again\n"],
  ] as const)
    expect([launched("heron.gz", bytes, sha256(PROGRAM), env), kept()]).toEqual([{ exit: 2, out: "", err: expect.stringContaining(says) }, []]);
});

test("the launcher takes away the programs of older versions and their parts, but for the last two, and nothing else of the folder", () => {
  const [programs = [], parts = []] = [64, 16].map((n) => ["a", "b", "c", "d"].map((x) => x.repeat(n)));
  const own = ["copies", "sessions", "deadbeef"];
  for (const [k, name] of [...programs, ...parts, ...own].entries()) {
    mkdirSync(join(root, "data", name), { recursive: true });
    writeFileSync(join(root, "data", name, "ao"), "");
    utimesSync(join(root, "data", name), 1_000_000 + k, 1_000_000 + k);
  }
  expect(launched("heron", PROGRAM).exit).toBe(0);
  expect(readdirSync(join(root, "data")).toSorted()).toEqual([sha256(PROGRAM), ...programs.slice(2), ...parts.slice(1), ...own].toSorted());
});

test("the launcher and ao keep their files in one folder, the first of the plugin's, the cache's and the temporary folder's that can be written", () => {
  // Nothing can be made under a file, as in a sandbox that refuses a folder.
  writeFileSync(join(root, "file"), "");
  const shut = join(root, "file/home");
  mkdirSync(join(root, "tmp"));
  for (const [env, dir] of [
    [{ HOME: join(root, "home"), CLAUDE_PLUGIN_DATA: join(root, "plugin-data") }, join(root, "plugin-data")],
    [{ HOME: join(root, "home"), CLAUDE_PLUGIN_DATA: shut }, join(root, "home/.cache/agentic-office")],
    [{ HOME: shut, CLAUDE_PLUGIN_DATA: shut, TMPDIR: join(root, "tmp") }, join(root, "tmp", `agentic-office-${String(process.getuid?.())}`)],
  ] as const)
    expect([launched("heron", PROGRAM, sha256(PROGRAM), env).out, aoData(env), aoData({ ...env, AO_DATA: dir })]).toEqual([`heron look Reeds.docx in ${dir}`, dir, dir]);
});
