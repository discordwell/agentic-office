// The plugin's hooks as they are run, with a stand-in for ao that notes what it is asked: at each request the
// documents of the folder worked in are copied; as a turn ends, ao pending is asked of the session and each document
// written since is given to ao check beside its copy, and what they say holds the turn back once.
import { spawnSync } from "node:child_process";
import { chmodSync, cpSync, existsSync, mkdirSync, mkdtempSync, readFileSync, rmSync, writeFileSync } from "node:fs";
import { tmpdir } from "node:os";
import { join } from "node:path";
import { afterEach, beforeEach, expect, test } from "vitest";
import { pathsOf } from "@agentic-office/host/state";
import { runAo, withStore } from "./cli.ts";
import { builtAo } from "./testing/built.ts";
import { removeCopies } from "./testing/files.ts";
import { ao as inProcess, folderOf, LET, put, typed } from "./testing/kinds.ts";

let root = "";
/** ao in the plugin, as these lines of a shell. */
function program(...lines: string[]): void {
  const ao = join(root, "skills/office/scripts/ao");
  writeFileSync(ao, `#!/bin/sh\n${lines.join("\n")}\n`);
  chmodSync(ao, 0o755);
}
beforeEach(() => {
  root = mkdtempSync(join(tmpdir(), "ao-hooks-"));
  for (const d of ["skills/office/scripts", "work/plans"]) mkdirSync(join(root, d), { recursive: true });
  cpSync(join(import.meta.dirname, "../../plugin/hooks"), join(root, "hooks"), { recursive: true });
});
afterEach(() => {
  rmSync(root, { recursive: true, force: true });
  removeCopies();
});

const ENDED = { exit: 0, err: "" };
function run(name: "start" | "stop", { active = false, id = "s", env = {} }: { active?: boolean; id?: string; env?: NodeJS.ProcessEnv } = {}): { exit: number | null; err: string; out: string } {
  const input = JSON.stringify({ session_id: id, cwd: join(root, "work"), stop_hook_active: active });
  const r = spawnSync("sh", [join(root, `hooks/${name}.sh`)], { input, encoding: "utf8", env: { PATH: process.env["PATH"] ?? "", HOME: root, TMPDIR: root, CLAUDE_PLUGIN_DATA: join(root, "data"), ...env } });
  return { exit: r.status, err: r.stderr.trim(), out: r.stdout };
}
function hook(...how: Parameters<typeof run>): { exit: number | null; err: string } {
  const { exit, err } = run(...how);
  return { exit, err };
}
const asked = (): string => (existsSync(join(root, "asked")) ? readFileSync(join(root, "asked"), "utf8") : "");
const NOTES = 'echo "$@" >> "$(dirname "$0")/../../../asked"';
/** The record of a session that has this document open. */
function works(id: string, path: string): void {
  mkdirSync(join(root, "data/sessions"), { recursive: true });
  writeFileSync(join(root, `data/sessions/${id}.txt`), `${path}\n`);
}

test("a stop is held with what ao pending says of the session, once only for saves that run, and goes where ao cannot run or the session has nothing open", () => {
  const talk = join(root, "work/Spring plan.pptx");
  program(NOTES, "echo 'ao is saving Spring plan.pptx in process 7'", "exit 1");
  works("s", talk);
  // Closed, as its folder is gone: no ao is started.
  expect([hook("stop"), hook("stop", { id: "other" }), asked()]).toEqual([ENDED, ENDED, ""]);
  mkdirSync(`${talk}.ao`);
  expect(hook("stop")).toEqual({ exit: 2, err: "ao is saving Spring plan.pptx in process 7" });
  expect(hook("stop", { active: true }).exit).toBe(2);
  expect(asked()).toBe("pending --session s\npending --session s --saving\n");
  program("echo usage", "exit 2");
  expect(hook("stop")).toEqual(ENDED);
});

test("the real ao holds the stop of the session that typed into a document, and neither another's nor for a document that a person opened by hand", async () => {
  program(`exec "${process.execPath}" "${builtAo()}" "$@"`);
  const env = { PATH: "", AO_DATA: join(root, "data"), CLAUDE_CODE_SESSION_ID: "one" };
  const [mine, byHand] = [put("a deck"), put("a deck")];
  await runAo(["open", mine], env);
  await inProcess("open", byHand);
  for (const path of [mine, byHand]) typed(path, LET, "Dunmarrow Sailing 12");
  const held = hook("stop", { id: "one", env: { AO_DATA: join(root, "data") } });
  expect([held.exit, held.err.includes(`${folderOf(mine)}/ holds edits no save took`), held.err.includes(folderOf(byHand))], held.err).toEqual([2, true, false]);
  expect(hook("stop", { id: "two", env: { AO_DATA: join(root, "data") } })).toEqual(ENDED);
}, 60_000);

test("a save that runs is what a held stop still waits for, and one that was killed is not, though its process number is another's by now, and the next call says what became of it", async () => {
  const path = put("a Word file");
  const env = { PATH: "", AO_DATA: join(root, "data"), CLAUDE_CODE_SESSION_ID: "one" };
  await runAo(["open", path], env);
  const saving = (): ReturnType<typeof runAo> => runAo(["pending", "--session", "one", "--saving"], env);
  const [begun, gate] = [Promise.withResolvers<undefined>(), Promise.withResolvers<undefined>()];
  const save = withStore("save", path, async () => (begun.resolve(undefined), await gate.promise, { exit: 0, text: "" }), env);
  await begun.promise;
  expect(await saving()).toEqual({ exit: 1, text: expect.stringMatching(/^ao is saving .*Slips\.docx in process \d+: wait for that command to end/u) });
  const mark = join(pathsOf(path).state, "call.json");
  const was = readFileSync(mark);
  gate.resolve(undefined);
  await save;
  // As a kill leaves it: the mark stands, its socket answers nobody and its process number is that of a live process.
  writeFileSync(mark, was);
  expect((await saving()).exit).toBe(0);
  expect((await runAo(["open", path], env)).text).toMatch(/^ao was ended during its save of Slips\.docx, before that call wrote anything: the file is as it was\./u);
});

const lay = (name: string, text: string): string => {
  writeFileSync(join(root, "work", name), text);
  return join(root, "work", name);
};
/** The clock of a file system may stand still for some milliseconds. */
const later = (): void => void Atomics.wait(new Int32Array(new SharedArrayBuffer(4)), 0, 0, 50);
const copies = (): boolean => existsSync(join(root, "data/copies/s"));
/** An ao that finds a file wrong that says so and whose copies do not. */
const CHECKS = [NOTES, 'file=$2; shift 2; grep -q wrong "$file" || exit 0', 'for f in "$@"; do [ "$f" = --against ] || ! grep -q wrong "$f" || exit 0; done', "echo 'sheet Fees: cut off'; exit 1"];

test("a document that the turn left wrong holds its end back once, a new one is looked at beside those of its kind, and the copies go with the turn", () => {
  program(...CHECKS);
  const fees = lay("plans/Fees 2027.xlsx", "good");
  lay("Members.docx", "wrong");
  expect([hook("start"), copies()]).toEqual([ENDED, true]);
  later();
  lay("plans/Fees 2027.xlsx", "wrong");
  const held = hook("stop");
  expect([held.exit, held.err]).toEqual([2, expect.stringMatching(new RegExp(`^${fees}:\nsheet Fees: cut off\n`, "u"))]);
  expect(asked()).toBe(`check ${fees} --against ${root}/data/copies/s/was${fees}\n`);
  expect([hook("stop", { active: true }), copies()]).toEqual([ENDED, false]);
  lay("plans/Fees 2027.xlsx", "good");
  hook("start");
  later();
  const now = lay("Fees 2028.xlsx", "wrong");
  expect(hook("stop").exit).toBe(2);
  expect(asked()).toContain(`check ${now} --against ${root}/data/copies/s/was${fees}\n`);
});

test("a turn that wrote no document, or left one as wrong as it was, ends, and with AO_COPIES=no nothing is copied or looked at", () => {
  program(...CHECKS);
  lay("Fees.xlsx", "wrong");
  hook("start");
  expect([hook("stop"), copies(), asked()]).toEqual([ENDED, false, ""]);
  hook("start");
  later();
  lay("Fees.xlsx", "wrong too");
  expect([hook("stop"), copies()]).toEqual([ENDED, false]);
  const was = asked();
  lay("Fees.xlsx", "good");
  hook("start", { env: { AO_COPIES: "no" } });
  later();
  lay("Fees.xlsx", "wrong");
  expect([copies(), hook("stop"), asked()]).toEqual([false, ENDED, was]);
});

test("a request is told which documents somebody changed, put there or took away since the last turn ended, and not what a turn wrote itself", () => {
  program("exit 0");
  const told = (env = {}): string[] => run("start", { env }).out.split("\n").filter((line) => line.startsWith('"')).toSorted();
  for (const name of ["Fees.xlsx", "plans/Dues.docx", "Old.pptx", "Same.docx"]) lay(name, "one");
  expect(told()).toEqual([]);
  later();
  lay("Fees.xlsx", "Claude's");
  hook("stop");
  later();
  lay("Same.docx", "one");
  expect(told()).toEqual([]);
  hook("stop");
  later();
  lay("Fees.xlsx", "the person's");
  lay("plans/Dues.docx", "the person's");
  lay("Fees FINAL.xlsx", "the person's");
  rmSync(join(root, "work/Old.pptx"));
  expect(told({ AO_COPIES: "no" })).toEqual(['"Fees FINAL.xlsx" is new', '"Fees.xlsx" was changed', '"Old.pptx" is gone', '"plans/Dues.docx" was changed']);
  // Broken off: no stop. What it wrote is its own.
  later();
  lay("Fees.xlsx", "Claude's again");
  expect(told()).toEqual([]);
});
