// The file as a person gave it: as this session's first ao open found it, whatever wrote it since. A save writes over
// it, and nothing in the folder tells a person that ao keeps it. So the close says once that it is gone from there and
// how to leave it there, and ao save and ao close take --original, a name it is left under, never over a file that
// stands. The folder's state notes which version it was and keeps it from the first save on; a close keeps both for a
// day in ao's folder, beside what ao undo reads (kept-undo.ts), so a close asked for after the folder is gone leaves it
// too. A file ao new made was given by nobody, and a host's store keeps its own versions.
import { cpSync, existsSync, readdirSync, realpathSync, rmSync, statSync, writeFileSync } from "node:fs";
import { basename, dirname, extname, join, resolve } from "node:path";
import { VersionIdSchema } from "@agentic-office/contracts";
import { keptBytes, keptVersions, versionAt, versionsCopied } from "@agentic-office/host/door";
import { aoHost } from "@agentic-office/host/host";
import { readJson, writeJson, type Paths } from "@agentic-office/host/state";
import type { VersionId } from "@agentic-office/types";
import { z } from "zod";
import { aoData } from "../build/assets.ts";
import { closedStates, stateKept } from "./kept-undo.ts";
import { sessionId } from "./sessions.ts";
import type { Said } from "./verbs.ts";

const GivenSchema = z.strictObject({
  /** The session whose first open found it so, null for a command of none. */
  by: z.nullable(z.string()),
  /** Its version then; null for a file ao new made. */
  version: z.nullable(VersionIdSchema),
  /** Whether a save has written over it since. */
  over: z.boolean(),
  /** Whether a close has said that it is gone. */
  told: z.boolean(),
});
type Given = z.infer<typeof GivenSchema>;

/** In the folder's state, and as a close keeps it: the note, and from the first save on the version it names. */
const dirIn = (p: Paths): string => join(p.state, "given");
const at = (p: Paths, dir: string): Paths => ({ ...p, state: dir, versions: dir });
const notePath = (dir: string): string => join(dir, "note.json");
const noteOf = (dir: string): Given | null => readJson(notePath(dir), GivenSchema);

const sessionIn = (env: NodeJS.ProcessEnv): string | null => sessionId(env["CLAUDE_CODE_SESSION_ID"]);
const isKept = (p: Paths): boolean => existsSync(p.state) && existsSync(p.file) && aoHost().store(p.file) === null;

/** Where the file's last close, not a day ago, kept it as it was given; null where none did. */
const closedDir = (p: Paths): string | null => closedStates(p, "given").find((dir) => existsSync(notePath(dir))) ?? null;

/** What the folder's state notes of the file as `by` was given it, noted now where nothing is. */
function noted(p: Paths, by: string | null): Given {
  const dir = dirIn(p);
  const own = noteOf(dir);
  if (own?.by === by && (own.version === null || own.over || keptVersions(p).includes(own.version))) return own;
  const closed = own?.by === by ? null : closedDir(p);
  const before = closed === null ? null : noteOf(closed);
  rmSync(dir, { recursive: true, force: true });
  if (closed !== null && before?.by === by) {
    cpSync(closed, dir, { recursive: true });
    return before;
  }
  const note = { by, version: versionAt(p.file), over: false, told: false };
  writeJson(notePath(dir), note);
  return note;
}

/** Notes that ao new made the file, so nobody gave it. */
export function noteNew(p: Paths, env: NodeJS.ProcessEnv): void {
  if (isKept(p)) writeJson(notePath(dirIn(p)), { by: sessionIn(env), version: null, over: false, told: false });
}

/** A closing folder's file as it was given, kept for a day before the folder goes, unless it still stands as given. */
export function givenKept(p: Paths): void {
  if (!isKept(p)) return;
  const dir = dirIn(p);
  try {
    const note = noteOf(dir);
    if (note === null || note.version === versionAt(p.file)) return;
    if (note.version !== null) versionsCopied(p, at(p, dir), [note.version]);
    stateKept(aoData(process.env), p, "given", (state) => {
      cpSync(dir, state, { recursive: true });
      writeJson(notePath(state), { ...note, over: true });
    });
  } catch {
    // Nothing can be kept: a close asked for later says that ao holds none.
  }
}

interface Was {
  readonly version: VersionId;
  readonly bytes: Uint8Array;
}

/** The file as it was given, from its folder or its last close; "made" for one ao new made, null where none is held. */
function original(p: Paths): Was | "made" | null {
  const dir = existsSync(p.state) ? dirIn(p) : closedDir(p);
  const note = dir === null ? null : noteOf(dir);
  if (dir === null || note === null) return null;
  if (note.version === null) return "made";
  const bytes = keptBytes(at(p, dir), note.version) ?? keptBytes(p, note.version);
  return bytes === null ? null : { version: note.version, bytes };
}

function sameFile(a: string, b: string): boolean {
  const [x, y] = [a, b].map((path) => statSync(path, { throwIfNoEntry: false }));
  return x !== undefined && x.ino === y?.ino && x.dev === y.dev;
}

/** Whether `path` holds `was` already, as a file of its own. */
const holds = (p: Paths, path: string, was: Was): boolean => {
  const s = statSync(path);
  return s.isFile() && s.size === was.bytes.length && !sameFile(path, p.file) && versionAt(path) === was.version;
};

/** The path `name` asks for beside the document, with its extension; or why there can be none. */
function placeFor(p: Paths, name: string, was: Was | null): { readonly path: string } | { readonly refused: string } {
  const dir = dirname(p.file);
  const there = name.includes("/") ? dirname(resolve(name)) : dir;
  if (there !== dir && !(existsSync(there) && realpathSync(there) === realpathSync(dir)))
    return { refused: `--original takes a name in the folder of ${p.name}, with no other folder in it.` };
  const ext = extname(p.name);
  const own = basename(name);
  const path = join(dir, own.toLowerCase().endsWith(ext.toLowerCase()) ? own : `${own}${ext}`);
  if (existsSync(path) && (was === null || !holds(p, path, was)))
    return { refused: `"${basename(path)}" is in the folder already and stays as it is. Give --original a name that is free.` };
  return { path };
}

/** The original left at `path`; what became of it. */
function left(p: Paths, path: string, given: Was | "made" | null): string {
  if (given === "made") return `No original left: ${p.name} was made in this work.`;
  if (given === null) return `No original left: ao holds no earlier ${p.name}.`;
  const now = statSync(p.file, { throwIfNoEntry: false });
  if (now !== undefined && versionAt(p.file) === given.version) return `No original left: ${p.name} is as it was given.`;
  if (!existsSync(path)) writeFileSync(path, given.bytes, { flag: "wx", mode: (now?.mode ?? 0o644) & 0o777 });
  return `Left in the folder: "${basename(path)}", which is ${p.name} as this work first opened it.`;
}

/** Whether a file beside the document is the one given, under another name. */
const copyStands = (p: Paths, was: Was): boolean =>
  readdirSync(dirname(p.file))
    .filter((name) => name !== p.name && extname(name).toLowerCase() === extname(p.name).toLowerCase())
    .map((name) => join(dirname(p.file), name))
    .some((path) => existsSync(path) && holds(p, path, was));

const goneLine = ({ name }: Paths): string =>
  `The folder no longer has ${name} as you got it. If that was someone else's or the only copy, finish by leaving it there: ao close "${name}" --original "${basename(name, extname(name))} (original)"`;

/** A close's answer with a line more under what it keeps and removed: where to go from there stays its last line. */
function withLine(s: Said, line: string): Said {
  const lines = s.text.split("\n");
  const under = lines.findLastIndex((l) => /^(?:For a day ao keeps|Closed|Not closed|Nothing to close)\b/u.test(l));
  lines.splice(under < 0 ? lines.length : under + 1, 0, line);
  return { ...s, text: lines.join("\n") };
}

/** Once, as the folder goes: that the file as it was given is gone too, where no copy of it stands beside the file. */
function saidGone(p: Paths, said: Said, given: Was | "made" | null): Said {
  const dir = existsSync(p.state) ? null : closedDir(p);
  const note = dir === null ? null : noteOf(dir);
  if (dir === null || note === null || note.told || given === null || given === "made") return said;
  if (!existsSync(p.file) || versionAt(p.file) === given.version || copyStands(p, given)) return said;
  writeJson(notePath(dir), { ...note, told: true });
  return withLine(said, goneLine(p));
}

const WRITES = new Set(["save", "bring"]);

/**
 * Before a command that may write over the file as given for the first time: the file kept in the state, and its version
 * on disk; else null. One the folder was not laid out from is not kept there, and no save writes over it.
 */
function firstWrite(p: Paths, by: string | null): VersionId | null {
  const { version, over } = noted(p, by);
  if (version === null || over || !keptVersions(p).includes(version)) return null;
  versionsCopied(p, at(p, dirIn(p)), [version]);
  return versionAt(p.file);
}

/**
 * `work`, a verb on the file, with what it does to the file as it was given: an open notes it; the first save or bring
 * that writes over it keeps it; a save or a close that removes the folder says once that it is gone, or, with a name for
 * it (`as`), leaves it there, and is refused before anything is done where the name cannot be had.
 */
export async function withGiven(
  p: Paths,
  verb: string,
  as: string | undefined,
  env: NodeJS.ProcessEnv,
  work: () => Promise<Said>,
): Promise<Said> {
  const by = sessionIn(env);
  if (verb === "open") {
    const opened = await work();
    if (isKept(p)) noted(p, by);
    return opened;
  }
  if (!WRITES.has(verb) && verb !== "close") return work();
  const before = WRITES.has(verb) && isKept(p) ? firstWrite(p, by) : null;
  const given = original(p);
  const place = as === undefined ? null : placeFor(p, as, given === "made" ? null : given);
  if (place !== null && "refused" in place)
    return { exit: 1, text: `Not ${verb === "save" ? "saved" : "closed"}: ${place.refused}` };
  const said = await work();
  const note = before !== null && versionAt(p.file) !== before ? noteOf(dirIn(p)) : null;
  if (note !== null) writeJson(notePath(dirIn(p)), { ...note, over: true });
  if (place === null) return saidGone(p, said, given);
  return said.exit === 2 ? said : withLine(said, left(p, place.path, given));
}
