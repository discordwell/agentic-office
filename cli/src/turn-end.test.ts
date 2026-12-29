// The plugin's look at a turn's end, with a stand-in for ao: at each request the documents of the folder worked in are
// copied, and at its end each one written since is given to ao check beside its copy. The copies go with the turn.
import { spawnSync } from "node:child_process";
import { chmodSync, cpSync, existsSync, mkdirSync, mkdtempSync, readFileSync, rmSync, writeFileSync } from "node:fs";
import { tmpdir } from "node:os";
import { join } from "node:path";
import { afterEach, beforeEach, expect, test } from "vitest";

let root = "";
beforeEach(() => {
  root = mkdtempSync(join(tmpdir(), "ao-turn-end-"));
  mkdirSync(join(root, "skills/office/scripts"), { recursive: true });
  cpSync(join(import.meta.dirname, "../../plugin/hooks"), join(root, "hooks"), { recursive: true });
  // It names each file it is asked of, and finds a file wrong that says so and whose copies do not.
  const ao = join(root, "skills/office/scripts/ao");
  writeFileSync(ao, `#!/bin/sh\necho "$@" >> "${root}/asked"\nfile=$2; shift 2\ngrep -q wrong "$file" || exit 0\nfor f in "$@"; do [ "$f" = --against ] || ! grep -q wrong "$f" || exit 0; done\necho "sheet Fees: cut off"\nexit 1\n`);
  chmodSync(ao, 0o755);
  mkdirSync(join(root, "work/plans"), { recursive: true });
});
afterEach(() => rmSync(root, { recursive: true, force: true }));

const put = (name: string, text: string): string => {
  const path = join(root, "work", name);
  writeFileSync(path, text);
  return path;
};
const asked = (): string => (existsSync(join(root, "asked")) ? readFileSync(join(root, "asked"), "utf8") : "");
const copies = (): boolean => existsSync(join(root, "data/copies/s"));
function hook(name: "start" | "stop", more: { active?: boolean; env?: NodeJS.ProcessEnv } = {}): { exit: number | null; err: string } {
  const input = JSON.stringify({ session_id: "s", cwd: join(root, "work"), stop_hook_active: more.active === true });
  const env = { PATH: process.env["PATH"] ?? "", HOME: root, TMPDIR: root, CLAUDE_PLUGIN_DATA: join(root, "data"), ...more.env };
  const r = spawnSync("sh", [join(root, `hooks/${name}.sh`)], { input, encoding: "utf8", env });
  return { exit: r.status, err: r.stderr.trim() };
}
const ENDED = { exit: 0, err: "" };
/** The clock of a file system may stand still for some milliseconds. */
const later = (): void => void Atomics.wait(new Int32Array(new SharedArrayBuffer(4)), 0, 0, 50);

test("a document that the turn left wrong holds its end back once, with what ao check says of it", () => {
  const fees = put("plans/Fees 2027.xlsx", "good");
  put("Members.docx", "wrong");
  expect([hook("start"), copies()]).toEqual([ENDED, true]);
  later();
  put("plans/Fees 2027.xlsx", "wrong");
  expect(hook("stop")).toEqual({ exit: 2, err: `${fees}:\nsheet Fees: cut off\nMend what is not meant to be so, or say in your reply that it stays.` });
  expect(asked()).toBe(`check ${fees} --against ${root}/data/copies/s/was${fees}\n`);
  expect([hook("stop", { active: true }), copies()]).toEqual([ENDED, false]);
});

test("a turn that wrote no document, or left one as wrong as it was, ends", () => {
  put("Fees.xlsx", "wrong");
  hook("start");
  expect([hook("stop"), copies(), asked()]).toEqual([ENDED, false, ""]);
  hook("start");
  later();
  put("Fees.xlsx", "wrong too");
  expect([hook("stop"), copies()]).toEqual([ENDED, false]);
});

test("a new document is looked at beside those of its kind that were there", () => {
  const old = put("Fees.xlsx", "good");
  put("Members.docx", "good");
  hook("start");
  later();
  const now = put("Fees 2028.xlsx", "wrong");
  expect(hook("stop").exit).toBe(2);
  expect(asked()).toBe(`check ${now} --against ${root}/data/copies/s/was${old}\n`);
});

test("with AO_COPIES=no nothing is copied, and nothing looked at", () => {
  put("Fees.xlsx", "good");
  hook("start", { env: { AO_COPIES: "no" } });
  later();
  put("Fees.xlsx", "wrong");
  expect([copies(), hook("stop"), asked()]).toEqual([false, ENDED, ""]);
});
