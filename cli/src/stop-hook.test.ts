// The plugin's Stop hook, with a stand-in for ao: Claude Code's Stop input goes in on standard input, and the hook
// blocks the stop (exit 2, its reason on standard error) while ao pending names a document under the session's folder,
// asks only for saves that run once a hook has already blocked the turn (stop_hook_active), and lets the turn end when
// nothing is pending or ao cannot run.
import { spawnSync } from "node:child_process";
import {
  chmodSync,
  copyFileSync,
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
  return { hook: join(root, "hooks/stop.sh"), args };
}

function stop(hook: string, active: boolean): { exit: number | null; err: string } {
  const input = JSON.stringify({
    session_id: "s",
    cwd: "/work/papers",
    hook_event_name: "Stop",
    stop_hook_active: active,
  });
  const r = spawnSync("sh", [hook], { input, encoding: "utf8" });
  return { exit: r.status, err: r.stderr.trim() };
}

describe("the plugin's Stop hook", () => {
  it("blocks the stop with ao's words while a document under the session's folder is pending", () => {
    const p = plugin(1, "ao is saving Plan.pptx in process 7: wait for it");
    expect({ ...stop(p.hook, false), args: readFileSync(p.args, "utf8").trim() }).toEqual({
      exit: 2,
      err: "ao is saving Plan.pptx in process 7: wait for it",
      args: "pending /work/papers",
    });
  });

  it("asks only for saves that run once a hook has blocked the turn", () => {
    const p = plugin(0, "");
    expect({ ...stop(p.hook, true), args: readFileSync(p.args, "utf8").trim() }).toEqual({
      exit: 0,
      err: "",
      args: "pending /work/papers --saving",
    });
  });

  it("lets the turn end when ao cannot run", () => {
    const p = plugin(2, "usage");
    expect(stop(p.hook, false)).toEqual({ exit: 0, err: "" });
  });
});
