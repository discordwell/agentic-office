// The plugin's Stop hook, with a stand-in for ao: Claude Code's Stop input goes in on standard input, and the hook
// blocks the stop (exit 2, its reason on standard error) while ao pending names a document of the session, by its id,
// asks only for saves that run once a hook has already blocked the turn (stop_hook_active), and lets the turn end when
// nothing is pending or ao cannot run. It starts no ao for a session with no document open (sessions.ts), so each test
// of what ao answers gives the session one.
import { spawnSync } from "node:child_process";
import { createHash } from "node:crypto";
import {
  chmodSync,
  copyFileSync,
  existsSync,
  mkdirSync,
  mkdtempSync,
  readFileSync,
  rmSync,
  writeFileSync,
} from "node:fs";
import { tmpdir } from "node:os";
import { join } from "node:path";
import { afterEach, describe, expect, it } from "vitest";

const HOOK = join(import.meta.dirname, "../../plugin/hooks/stop.sh");
let root = "";
afterEach(() => rmSync(root, { recursive: true, force: true }));

/** The record of the documents session "s" worked on, in one of ao's folders, the second of them open. */
function worked(data: string): void {
  mkdirSync(join(data, "sessions"), { recursive: true });
  mkdirSync(join(root, "Spring plan.pptx.ao"));
  writeFileSync(join(data, "sessions/s.txt"), `${join(root, "Closed.pptx")}\n${join(root, "Spring plan.pptx")}\n`);
}

/** The hook in a plugin whose ao answers `pending` with `exit` and `text`, and writes the arguments it was given. */
function plugin(exit: number, text: string): { hook: string; args: string } {
  root = mkdtempSync(join(tmpdir(), "ao-stop-hook-"));
  mkdirSync(join(root, "hooks"));
  mkdirSync(join(root, "skills/office/scripts"), { recursive: true });
  copyFileSync(HOOK, join(root, "hooks/stop.sh"));
  const args = join(root, "args.txt");
  const ao = join(root, "skills/office/scripts/ao");
  writeFileSync(ao, `#!/bin/sh\necho "$@" > "${args}"\nprintf '%s' '${text}'\nexit ${exit}\n`);
  chmodSync(ao, 0o755);
  worked(join(root, "data"));
  return { hook: join(root, "hooks/stop.sh"), args };
}

function stop(hook: string, active: boolean): { exit: number | null; err: string } {
  const input = JSON.stringify({
    session_id: "s",
    cwd: "/work/papers",
    hook_event_name: "Stop",
    stop_hook_active: active,
  });
  const env = { PATH: process.env["PATH"] ?? "", HOME: root, TMPDIR: root, CLAUDE_PLUGIN_DATA: join(root, "data") };
  const r = spawnSync("sh", [hook], { input, encoding: "utf8", env });
  return { exit: r.status, err: r.stderr.trim() };
}

describe("the plugin's Stop hook", () => {
  it("starts no ao, and lets the turn end, for a session that opened no document or closed each it opened", () => {
    const p = plugin(1, "ao is saving Plan.pptx in process 7: wait for it");
    const record = join(root, "data/sessions/s.txt");
    const another = join(root, "data/sessions/another.txt");
    copyFileSync(record, another);
    rmSync(join(root, "Spring plan.pptx.ao"), { recursive: true });
    const closed = { ...stop(p.hook, false), started: existsSync(p.args) };
    mkdirSync(join(root, "Spring plan.pptx.ao"));
    rmSync(record);
    const none = { ...stop(p.hook, false), started: existsSync(p.args) };
    const ended = { exit: 0, err: "", started: false };
    expect({ closed, none }).toEqual({ closed: ended, none: ended });
  });

  it("blocks the stop with ao's words while a document of the session is pending", () => {
    const p = plugin(1, "ao is saving Plan.pptx in process 7: wait for it");
    expect({ ...stop(p.hook, false), args: readFileSync(p.args, "utf8").trim() }).toEqual({
      exit: 2,
      err: "ao is saving Plan.pptx in process 7: wait for it",
      args: "pending --session s",
    });
  });

  it("asks only for saves that run once a hook has blocked the turn", () => {
    const p = plugin(0, "");
    expect({ ...stop(p.hook, true), args: readFileSync(p.args, "utf8").trim() }).toEqual({
      exit: 0,
      err: "",
      args: "pending --session s --saving",
    });
  });

  it("lets the turn end when ao cannot run", () => {
    const p = plugin(2, "usage");
    expect(stop(p.hook, false)).toEqual({ exit: 0, err: "" });
  });
});

const LAUNCHER = join(import.meta.dirname, "../../plugin/skills/office/scripts/ao");

/**
 * The hook in a plugin with the real launcher, whose release.txt names a local build for every machine, the launcher's
 * stand-in for a download: the build says a save runs (exit 1) and leaves a file when it runs. The hook's environment
 * gives the plugin a data folder of its own, as Claude Code gives a hook, apart from ao's folder in the cache.
 */
function released(): {
  hook: string;
  env: NodeJS.ProcessEnv;
  ran: string;
  kept: (dir: string) => boolean;
  cache: string;
  sha: string;
  build: string;
} {
  root = mkdtempSync(join(tmpdir(), "ao-stop-launcher-"));
  for (const d of ["hooks", "skills/office/scripts", "home", "t", "plugin-data"])
    mkdirSync(join(root, d), { recursive: true });
  copyFileSync(HOOK, join(root, "hooks/stop.sh"));
  copyFileSync(LAUNCHER, join(root, "skills/office/scripts/ao"));
  const ran = join(root, "ran");
  const build = join(root, "build-ao");
  writeFileSync(
    build,
    `#!/bin/sh\n: > "${ran}"\necho "ao is saving Plan.pptx in process 7"\nexit 1\n`,
  );
  chmodSync(build, 0o755);
  const sha = createHash("sha256").update(readFileSync(build)).digest("hex");
  const platforms = ["linux-x64", "linux-arm64", "darwin-arm64", "darwin-x64"];
  writeFileSync(
    join(root, "skills/office/scripts/release.txt"),
    platforms.map((p) => `${p} ${sha} ${build}\n`).join(""),
  );
  const env = {
    PATH: process.env["PATH"] ?? "",
    HOME: join(root, "home"),
    TMPDIR: join(root, "t"),
    CLAUDE_PLUGIN_DATA: join(root, "plugin-data"),
  };
  const kept = (dir: string): boolean => existsSync(join(dir, sha, "ao"));
  return {
    hook: join(root, "hooks/stop.sh"),
    env,
    ran,
    kept,
    cache: join(root, "home/.cache/agentic-office"),
    sha,
    build,
  };
}

const stopWith = (hook: string, env: NodeJS.ProcessEnv): { exit: number | null; err: string } => {
  const input = JSON.stringify({
    session_id: "s",
    cwd: "/work/papers",
    hook_event_name: "Stop",
    stop_hook_active: false,
  });
  const r = spawnSync("sh", [hook], { input, encoding: "utf8", env });
  return { exit: r.status, err: r.stderr.trim() };
};

describe("the plugin's Stop hook with its launcher", () => {
  it("fetches no ao and lets the turn end when the session never ran ao", () => {
    const p = released();
    expect({
      ...stopWith(p.hook, p.env),
      ran: existsSync(p.ran),
      fetched: p.kept(join(root, "plugin-data")) || p.kept(p.cache),
    }).toEqual({ exit: 0, err: "", ran: false, fetched: false });
  });

  it("runs the ao the session's commands keep in the cache, and fetches none into the plugin's folder", () => {
    const p = released();
    mkdirSync(join(p.cache, p.sha), { recursive: true });
    worked(p.cache);
    copyFileSync(p.build, join(p.cache, p.sha, "ao"));
    expect({
      ...stopWith(p.hook, p.env),
      ran: existsSync(p.ran),
      fetched: p.kept(join(root, "plugin-data")),
    }).toEqual({ exit: 2, err: "ao is saving Plan.pptx in process 7", ran: true, fetched: false });
  });
});
