// The plugin's Stop hook holds only its own Claude Code session. ao records the session (CLAUDE_CODE_SESSION_ID) that
// opened, saved or undid each document, and the hook gives ao pending the Stop event's session_id: a session's own
// documents hold its stop however deep they lie under its folder, and another session's, or one only ao run by hand
// touched, hold nothing. A save holds a stop only while it runs: one killed part way holds none, whatever process its
// number names by then, and the next call says what became of it. The hook runs ao from source through a stand-in
// launcher.
import { spawn, spawnSync } from "node:child_process";
import {
  chmodSync,
  cpSync,
  existsSync,
  mkdirSync,
  mkdtempSync,
  readFileSync,
  rmSync,
  writeFileSync,
} from "node:fs";
import { tmpdir } from "node:os";
import { join } from "node:path";
import { afterAll, beforeAll, describe, expect, it } from "vitest";
import { unsealedText } from "@agentic-office/host/sealed";
import { pathsOf } from "@agentic-office/host/state";
import { runAo } from "./cli.ts";
import { edit } from "./testing/deck-folder.ts";
import { generatedDeck } from "./testing/decks.ts";
import { heavyPdf } from "./testing/pdf-bytes.ts";
import { builtAo } from "./testing/built.ts";

const MAIN = builtAo();
const HOOKS = join(import.meta.dirname, "../../plugin/hooks");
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
  for (const d of ["data", "home", "t", "plugin/skills/office/scripts"])
    mkdirSync(join(root, d), { recursive: true });
  hook = join(root, "plugin/hooks/stop.sh");
  cpSync(HOOKS, join(root, "plugin/hooks"), { recursive: true });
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

describe("a save of the session's killed part way", () => {
  it("holds a stop while it runs, and none once killed, though its process number now names another live process", async () => {
    // A stand-in soffice holds the save in its drawing, after its write, until the test lets it go.
    writeFileSync(join(root, "pages.pdf"), heavyPdf(12, 2));
    const soffice = join(root, "soffice");
    writeFileSync(
      soffice,
      `#!/bin/sh\n: > "${join(root, "drawing")}"\nwhile [ ! -e "${join(root, "go")}" ]; do sleep 0.05; done\nfor a in "$@"; do [ "$prev" = "--outdir" ] && out="$a"; prev="$a"; last="$a"; done\nb=$(basename "$last")\nmkdir -p "$out" && cp "${join(root, "pages.pdf")}" "$out/\${b%.*}.pdf"\n`,
    );
    chmodSync(soffice, 0o755);
    await edited("kill/deck.pptx", "session-three");
    const file = join(root, "work", "kill", "deck.pptx");
    const env = { ...envOf("session-three"), PATH: process.env["PATH"] ?? "", SOFFICE: soffice };
    const save = spawn(process.execPath, [MAIN, "save", file], {
      env: { ...env, AO_LIMIT_S: "600" },
      stdio: "ignore",
    });
    const gone = new Promise((done) => save.on("exit", done));
    while (!existsSync(join(root, "drawing")) && save.exitCode === null)
      await new Promise((r) => setTimeout(r, 50));
    const during = stop("session-three", true);
    save.kill("SIGKILL");
    await gone;
    writeFileSync(join(root, "go"), "");
    // A restart can give the killed save's process number to another process: here, a live one of the same user.
    const other = spawn("sleep", ["60"]);
    const mark = join(pathsOf(file).state, "call.json");
    writeFileSync(
      mark,
      JSON.stringify({ ...JSON.parse(unsealedText(readFileSync(mark))), pid: other.pid }),
    );
    const after = stop("session-three", true);
    const opened = await runAo(["open", file], envOf("session-three"));
    other.kill();
    expect({
      during: during.exit,
      saving: during.err.startsWith("ao is saving kill/deck.pptx"),
      after,
      said: opened.text.startsWith("ao was ended during its save of deck.pptx"),
    }).toEqual({ during: 2, saving: true, after: { exit: 0, err: "" }, said: true });
  }, 240_000);
});
