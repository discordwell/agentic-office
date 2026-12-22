// Several ao commands of one shell call, as `ao open a.docx; ao open b.xlsx`, print into one answer, which a harness
// shows whole or not at all, as it does the answer of one command (open-print.ts). Each command notes in ao's folder
// what it printed and into which output; an open that finds the same output written moments ago counts that as printed
// before its own. The calls of a harness each have an output of their own, a pipe or a file. A terminal shows all it is
// given, so nothing is counted there, nor where the system gives a pipe no number.
import { fstatSync, readFileSync, writeFileSync } from "node:fs";
import { join } from "node:path";
import { aoData } from "../build/assets.ts";
import { printed, size, type Before, type Opened } from "./open-print.ts";
import type { Said } from "./verbs.ts";

/** Milliseconds from one command's end to the next one's start, at most, within one shell call. */
const APART = 10_000;

/** What the last command left in ao's folder. `size` is by open-print.ts; `bytes`, what a file written to now holds. */
interface Note {
  readonly out: string;
  readonly at: number;
  readonly size: number;
  readonly bytes: number;
  readonly guides: readonly { readonly kind: Opened["kind"]; readonly name: string; readonly folder: string }[];
}

/** The output this process prints to, and the bytes it holds where it is a file; null for one no other call is told from. */
function output(): { readonly id: string; readonly held: number } | null {
  const s = fstatSync(1);
  if (s.isCharacterDevice() || s.ino === 0) return null;
  return { id: `${s.dev}:${s.ino}`, held: s.isFile() ? s.size : Infinity };
}

function noteOf(path: string): Note | null {
  try {
    return JSON.parse(readFileSync(path, "utf8")) as Note;
  } catch {
    return null;
  }
}

/** The guides a note names, as their folders hold them; one whose folder is closed since is left out. */
const guidesOf = (guides: Note["guides"]): Before["guides"] =>
  new Map(
    guides.flatMap(({ kind, name, folder }) => {
      try {
        const text = readFileSync(join(folder, "README.md"), "utf8").trimEnd();
        return [[kind, { name, text }] as const];
      } catch {
        return [];
      }
    }),
  );

/** The text of a command's answer, an open's in the room the commands before it in the same shell call left. */
export function inOneAnswer(said: Said, env: NodeJS.ProcessEnv): string {
  try {
    return counted(said, join(aoData(env), "last-answer.json"));
  } catch {
    // Neither ao's folder nor the output can be asked: the command prints as if it stood alone.
    return said.text;
  }
}

function counted(said: Said, path: string): string {
  const out = output();
  if (out === null) return said.text;
  const note = noteOf(path);
  const same = note?.out === out.id && out.held >= note.bytes && performance.timeOrigin - note.at < APART;
  const last = same ? note : { size: 0, bytes: 0, guides: [] };
  const opened = said.opened ?? [];
  const text =
    opened.length > 0 && last.size > 0
      ? printed(opened, { taken: last.size, guides: guidesOf(last.guides) })
      : said.text;
  const whole = opened.filter((f) => text.includes(f.guide));
  const now: Note = {
    out: out.id,
    at: Date.now(),
    size: last.size + size([text]),
    bytes: last.bytes + Buffer.byteLength(text, "utf8"),
    guides: [...last.guides, ...whole.map(({ kind, name, folder }) => ({ kind, name, folder }))],
  };
  writeFileSync(path, JSON.stringify(now));
  return text;
}
