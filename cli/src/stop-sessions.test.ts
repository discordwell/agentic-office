// The plugin's Stop hook holds only its own Claude Code session. ao records the session (CLAUDE_CODE_SESSION_ID) that
// opened, saved or undid each document, and the hook gives ao pending the Stop event's session_id: a session's own
// documents hold its stop however deep they lie under its folder, and another session's, or one only ao run by hand
// touched, hold nothing. The hook runs ao from source through a stand-in launcher.
import { spawnSync } from "node:child_process";
import {
  chmodSync,
  copyFileSync,
  mkdirSync,
  mkdtempSync,
  rmSync,
  writeFileSync,
} from "node:fs";
import { tmpdir } from "node:os";
import { join } from "node:path";
import { afterAll, beforeAll, describe, expect, it } from "vitest";
import { runAo } from "./cli.ts";
import { edit } from "./testing/deck-folder.ts";
import { generatedDeck } from "./testing/decks.ts";

const MAIN = join(import.meta.dirname, "main.ts");
const HOOK = join(import.meta.dirname, "../../plugin/hooks/stop.sh");
const TITLE = /^\{[a-z0-9]+\} title · .*: /u;
let root = "";
let hook = "";

/** ao's environment in the test: its folder in the test's own, and the session `id` when there is one. */
const envOf = (id: string | null): NodeJS.ProcessEnv => ({
  PATH: "",
  AO_DATA: join(root, "data"),
  HOME: join(root, "home"),
  TMPDIR: join(root, "t"),
  ...(id === null ? {} : { CLAUDE_CODE_SESSION_ID: id }),
});

/** A deck at `path` under the work folder, opened in session `id` and one of its slides edited. */
async function edited(path: string, id: string | null): Promise<void> {
  const file = join(root, "work", path);
  mkdirSync(join(file, ".."), { recursive: true });
  writeFileSync(file, generatedDeck("briefing.12"));
  await runAo(["open", file], envOf(id));
  edit(file, 3, TITLE, (l) => `${l} for the spring`);
}

/** The hook's answer to a stop of session `id`, which works in the work folder; `active`: a hook blocked it once. */
function stop(id: string, active = false): { exit: number | null; err: string } {
  const input = JSON.stringify({
    session_id: id,
    cwd: join(root, "work"),
    hook_event_name: "Stop",
    stop_hook_active: active,
  });
  const env = { ...envOf(null), PATH: process.env["PATH"] ?? "" };
  const r = spawnSync("sh", [hook], { input, encoding: "utf8", env, cwd: join(root, "work") });
  return { exit: r.status, err: r.stderr.trim() };
}

beforeAll(async () => {
  root = mkdtempSync(join(tmpdir(), "ao-stop-sessions-"));
  for (const d of ["data", "home", "t", "plugin/hooks", "plugin/skills/office/scripts"])
    mkdirSync(join(root, d), { recursive: true });
  hook = join(root, "plugin/hooks/stop.sh");
  copyFileSync(HOOK, hook);
  const ao = join(root, "plugin/skills/office/scripts/ao");
  writeFileSync(ao, `#!/bin/sh\nexec "${process.execPath}" "${MAIN}" "$@"\n`);
  chmodSync(ao, 0o755);
  await edited("projects/alpha/plan.pptx", "session-one");
  await edited("a/b/c/d/e/deep.pptx", "session-one");
  await edited("projects/by-hand.pptx", null);
}, 180_000);
afterAll(() => rmSync(root, { recursive: true, force: true }));

describe("the plugin's Stop hook", () => {
  it("holds a session's stop by the documents it opened, however deep under its folder", () => {
    const s = stop("session-one");
    expect({
      exit: s.exit,
      plan: s.err.includes("projects/alpha/plan.pptx.ao/ holds edits no save took"),
      deep: s.err.includes("a/b/c/d/e/deep.pptx.ao/ holds edits no save took"),
      byHand: s.err.includes("by-hand.pptx"),
    }).toEqual({ exit: 2, plan: true, deep: true, byHand: false });
  }, 120_000);

  it("lets another session's stop go, whatever the folders it works in hold", () => {
    expect(stop("session-two")).toEqual({ exit: 0, err: "" });
  }, 120_000);
});
