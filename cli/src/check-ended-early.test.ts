// A document's check that is stopped, or dies, before it looked at all: at the end of a turn what it found by then is
// said, with what it did not look at and the command that does, and a new document is not blamed for what the check of
// one like it had no time to bear out. A close waits for its check longer than a few seconds.
import { spawnSync } from "node:child_process";
import { copyFileSync, mkdirSync, mkdtempSync, realpathSync, rmSync, writeFileSync } from "node:fs";
import { tmpdir } from "node:os";
import { basename, join } from "node:path";
import { afterEach, beforeEach, expect, it } from "vitest";
import { checkApart, firstParts, runsAs } from "./check/apart.ts";
import { copiesDue } from "./check/copies.ts";
import { runAo } from "./cli.ts";
import { limitOf } from "./limit.ts";
import { editBody, removeCopies } from "./testing/files.ts";
import { para } from "./testing/toc.ts";
import { wordFile } from "./testing/word.ts";

let root = "";
let work = "";
const envOf = (limit: string): NodeJS.ProcessEnv => ({ PATH: "", HOME: join(root, "home"), TMPDIR: join(root, "t"), AO_DATA: join(root, "data"), AO_LIMIT_S: limit });

/** A program in ao's place: it writes the parts of a check, a list of what each found, as `says` tells for the file and whether an old one is named, and then ends as `says` tells. */
function standIn(says: string): void {
  const path = join(root, "stand-in.cjs");
  writeFileSync(
    path,
    `const [, , , file, against] = process.argv;
const found = (seen) => ({ key: seen, at: "the text", seen, fix: "", rank: 1 });
const parts = (...all) => all.forEach((seen, part) => require("node:fs").writeSync(3, JSON.stringify({ part, found: seen.map(found) }) + "\\n"));
const [hang, die, answer] = [() => { for (;;); }, () => process.kill(process.pid, "SIGKILL"), () => console.log("Checked.")];
${says}`,
  );
  runsAs([process.execPath, path]);
}

beforeEach(() => {
  root = realpathSync(mkdtempSync(join(tmpdir(), "ao-ended-early-")));
  work = join(root, "work");
  for (const d of ["home", "t", "work"]) mkdirSync(join(root, d));
});
afterEach(() => {
  rmSync(root, { recursive: true, force: true });
  removeCopies();
});

it("is said at a turn's end with what it found, and nothing of a new document that one like it had no time to bear out", async () => {
  const [rules, note] = [join(work, "Rules.docx"), join(work, "Note.docx")];
  const input = JSON.stringify({ session_id: "orchard", cwd: work, hook_event_name: "UserPromptSubmit", prompt: "Tidy the rules." });
  copyFileSync(wordFile("Rules.docx", para("The gate is locked at dusk, and the key hangs in the porch of the mill.")), rules);
  spawnSync("sh", [join(import.meta.dirname, "../../plugin/hooks/start.sh")], { input, env: { ...envOf("2"), PATH: process.env["PATH"] ?? "" }, cwd: work });
  copyFileSync(wordFile("Rules.docx", para("The gate is locked at dusk.")), rules);
  copyFileSync(wordFile("Note.docx", para("Boats lie bottom up in the rack that bears their number.")), note);
  const copies = join(root, "data/copies/orchard");
  writeFileSync(join(copies, "changed"), `${rules}\n${note}\n`);
  standIn(`if (file.endsWith("Note.docx")) { parts(["a stand-in is left"], ["a word is cut"], [], []); answer(); }
else if (against) { parts(["the header is gone"]); die(); }
else { parts([]); hang(); }`);
  expect(await copiesDue("orchard", "Done.", (file) => basename(file), envOf("2"), performance.now())).toEqual([
    "Rules.docx against the file as it was when this request came:",
    "- the text: the header is gone.",
    `The check did not come to its end. Not looked at: what else shows wrong; words and figures the change left as they were; where its pages end. Run it yourself: ao check "Rules.docx" --against "${join(copies, "was", rules)}"`,
    "Note.docx:",
    "- the text: a stand-in is left.",
    'The check did not come to its end. Not looked at: what else shows wrong. Run it yourself: ao check "Note.docx"',
  ]);
  expect(await copiesDue("orchard", "Done.", (file) => basename(file), envOf("2"), performance.now())).toEqual([]);
});

it("is waited for by a close where it takes six seconds", async () => {
  const file = join(work, "Rules.docx");
  copyFileSync(wordFile("Rules.docx", para("The gate is locked at dusk.")), file);
  await runAo(["open", file], envOf("60"));
  editBody(file, (lines) => lines.map((l) => l.replace("at dusk", "at nightfall")));
  standIn(`setTimeout(() => { parts(["the header is gone"], [], [], []); answer(); }, 6000);`);
  expect((await runAo(["save", file], envOf("60"))).exit).toBe(0);
  expect((await runAo(["close", file], envOf("60"))).text).toContain("- the text: the header is gone.");
}, 60_000);

it("says what ao failed at, and that a check broke off, and lays neither on the time", async () => {
  const [file, note, env] = [wordFile("Rules.docx", para("The gate is locked at dusk.")), wordFile("Note.docx", para("The gate is locked at dusk.")), envOf("60")];
  standIn(`require("node:fs").writeSync(3, '{"part":0,"found":[]}\\n{"part":1,"found":null,"failed":true}\\n{"part":2,"found":[]}\\n{"part":3,"found":[]}\\n'); if (file.endsWith("Note.docx")) answer();`);
  const ended = await checkApart(["check", file], { file, against: null }, env, limitOf(env), [process.execPath, join(root, "stand-in.cjs")]);
  expect(ended.text.split("\n").slice(1)).toEqual(["Not checked, as ao failed at it: what else shows wrong. Look at that yourself."]);
  expect((await firstParts(note, null, 4, env, limitOf(env))).missed).toEqual([1]);
  standIn("die();");
  const broke = await checkApart(["check", file], { file, against: null }, env, limitOf(env), [process.execPath, join(root, "stand-in.cjs")]);
  expect(broke.text).toContain("Not checked, as the check broke off: what is gone, the contents list, the references and the looks; ");
});
