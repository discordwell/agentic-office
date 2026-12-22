// Where a Word file's pages end, kept for a day in ao's folder with the bytes they are of: the next open of a file that
// a close left as it is shows them at once and starts no LibreOffice, and one of a file changed since lays it out anew.
// Each command here is a process of its own, as a shell's is: within one, ao keeps its last layouts by itself.
import { spawnSync } from "node:child_process";
import { copyFileSync } from "node:fs";
import { afterEach, expect, it } from "vitest";
import { cannedSoffice, removeCanned } from "./testing/canned-soffice.ts";
import { AO_COMMAND } from "./testing/command.ts";
import { bodyLines, editBody, removeCopies } from "./testing/files.ts";
import { para, textPdf } from "./testing/toc.ts";
import { wordFile } from "./testing/word.ts";

afterEach(() => {
  removeCopies();
  removeCanned();
});

const [NODE = "", ...MAIN] = AO_COMMAND;
/** ao as a command: what it prints. */
function ao(env: NodeJS.ProcessEnv, ...args: string[]): string {
  const run = spawnSync(NODE, [...MAIN, ...args], { encoding: "utf8", env: { ...process.env, ...env } });
  expect(run.status, run.stderr).toBe(0);
  return run.stdout;
}

const EEL = "Eels are weighed at dawn.";
const NET = "Nets are dried on the wall.";
const BOAT = "The boat is tarred in April.";
const eels = (): string => wordFile("Eels.docx", [EEL, NET, BOAT].map((t) => para(t)).join(""));
const marked = (file: string): string[] => bodyLines(file).filter((l) => l.includes("⟨page"));

it("a file closed as it was opened is opened again with the ends of its pages, and drawn no second time", () => {
  const file = eels();
  const { env, sent } = cannedSoffice([textPdf([[EEL, NET], [BOAT]])]);
  const first = ao(env, "open", file);
  const was = marked(file);
  expect(was).toEqual([expect.stringContaining(`${NET} ⟨page 1 ends here⟩`)]);
  ao(env, "close", file);
  const again = ao(env, "open", file);
  expect(marked(file)).toEqual(was);
  expect(again).toBe(first);
  expect(sent()).toHaveLength(1);
});

it("a file a save wrote is opened again with the ends that save drew", () => {
  const file = eels();
  const { env, sent } = cannedSoffice([textPdf([[EEL, NET], [BOAT]]), textPdf([[EEL], [`${NET} Twice.`, BOAT]])]);
  ao(env, "open", file);
  editBody(file, (ls) => ls.map((l) => l.replace("on the wall.", "on the wall. Twice.")));
  ao(env, "save", file, "--close");
  const drawn = sent().length;
  ao(env, "open", file);
  expect(marked(file)).toEqual([expect.stringContaining(`${EEL} ⟨page 1 ends here⟩`)]);
  expect(sent()).toHaveLength(drawn);
});

it("a file another program changed since is laid out anew", () => {
  const file = eels();
  const { env, sent } = cannedSoffice([textPdf([[EEL, NET], [BOAT]]), textPdf([[EEL], [BOAT]])]);
  ao(env, "open", file);
  ao(env, "close", file);
  copyFileSync(wordFile("Eels.docx", [EEL, BOAT].map((t) => para(t)).join("")), file);
  ao(env, "open", file);
  expect(marked(file)).toEqual([expect.stringContaining(`${EEL} ⟨page 1 ends here⟩`)]);
  expect(sent()).toHaveLength(2);
});
