// The documents a request may change, as they were when it came. The plugin's hooks copy them before Claude
// works on it (plugin/hooks/start.sh, which says what stands where), and its Stop hook names those that differ
// when the turn ends: what ao check finds in one is said once. One the work made is held against the document it was
// made from, or each it was joined from, where that is plain, else read by itself. One that stands as ao left it was
// looked at by ao's own hand-over.
import { existsSync, statSync } from "node:fs";
import { basename, dirname, extname, join } from "node:path";
import { z } from "zod";
import { versionAt } from "@agentic-office/host/door";
import { pathsOf, readJson, writeJson } from "@agentic-office/host/state";
import { isTold, lessTold, listed, type Finding } from "@agentic-office/service/ao/check";
import { asClosed } from "../kept-undo.ts";
import { limitOf, LIMIT_VAR, type Limit } from "../limit.ts";
import { firstParts, type Parts } from "./apart.ts";
import { AS_IT_CAME, copiesIn, copiesOf, keptIn, linesIn, SaidSchema, type Copy } from "./copy-of.ts";
import { earlierMarkup } from "./earlier-markup.ts";
import { broughtSheets } from "./brought-sheets.ts";
import { broughtSlides } from "./brought-slides.ts";
import { droppedChanges } from "./dropped-changes.ts";
import { againstSource } from "./joined.ts";
import { isGivenIn } from "./given.ts";
import { canRead, isSmall, kindOf } from "./kinds.ts";
import { keepFound, lessOwn } from "./own-made.ts";
import { askedIn, leftBeside } from "./left-beside.ts";
import { Reader, seemsFrom } from "./made-from.ts";
import { notAsTold } from "./not-as-told.ts";
import { leftOut } from "./left-out.ts";
import { findingLines, once } from "@agentic-office/service/ao/found";
import { PARTS, UNDRAWN, type Done } from "./parts.ts";
import type { Lost } from "./since-turn.ts";
import { shownIn, writtenBy } from "./tool-times.ts";
import { isNews, isSure, toldIn, TurnEnd } from "./turn-end.ts";

/** What the check may take of a turn's end, in seconds: a document, where AO_LIMIT_S sets nothing, and all of them, inside
 *  the 120 that plugin/hooks/hooks.json gives the hook; and the documents looked at. */
const CHECK_S = 45;
const TURN_S = 100;
const FILES = 8;
/** What a turn that sure faults alone hold waits for them, in seconds. */
const SURE_S = 10;
/** Documents looked at together: each is a process of its own. */
const TOGETHER = 4;
/** Documents that were there, whose own state a new one of their kind is weighed by. */
const USUAL = 3;

const wordsOf = (f: Finding): string => `${f.at}: ${f.seen}`;
/** As much of a line as shows it where a command cut its end off. */
const SHOWN = 120;

/** What a turn's end leaves to be looked at once the turn is over (after-turn.ts), in the file `rest`. */
export interface Rest {
  /** The reply the turn ended on: what it tells the person is not said again. */
  readonly reply: string;
  /** Each document, with the places in it whose loss the turn was told of. */
  readonly files: readonly { readonly file: string; readonly told: readonly string[] }[];
  /** Where the session's record lies; null where nothing says it. */
  readonly record: string | null;
}
export const RestSchema: z.ZodType<Rest> = z.strictObject({
  reply: z.string(),
  files: z.array(z.strictObject({ file: z.string(), told: z.array(z.string()) })),
  record: z.string().nullable().default(null),
});

/** Whether a PDF is the print of an office file beside it, which is the one looked at. */
const isPrint = (file: string): boolean =>
  extname(file).toLowerCase() === ".pdf" && ["docx", "xlsx", "xlsm", "pptx", "docm", "pptm"].some((e) => existsSync(file.replace(/pdf$/iu, e)));
/** Whether something else than ao wrote what stands there: ao says itself what its own saves left. */
const isOthers = (file: string): boolean => !existsSync(`${file}.ao`) && !isPrint(file) && !asClosed(pathsOf(file));

/** Whether a document is a step on the way: made in another folder than one of its kind that was written after it, and
 *  passed over by the person's words and by the reply. `kept`: the copy of each that was there. */
function isStep(file: string, changed: readonly string[], kept: ReadonlyMap<string, string>, asked: string, reply: string): boolean {
  if (kept.has(file) || `${asked}\n${reply}`.includes(basename(file))) return false;
  const { mtimeMs } = statSync(file);
  return changed.some((to) => dirname(to) !== dirname(file) && kindOf(to) === kindOf(file) && (kept.has(to) || reply.includes(basename(to))) && statSync(to).mtimeMs > mtimeMs);
}

/** What one document is found to hold, and what it was held against, as a head names it. */
interface Looked {
  readonly found: readonly Finding[];
  /** The parts of the check that did not come to an end, by their names. */
  readonly missed: readonly string[];
  /** `stands`: whether the document itself is there still as it was. */
  readonly olds: readonly { readonly said: string; readonly path: string; readonly stands: boolean }[];
}
const namesOf = (file: string): readonly string[] => PARTS[kindOf(file) ?? "docx"];

/** The time a check that begins now has of the turn's end, `most` seconds where AO_LIMIT_S sets nothing. */
function oneOf(turn: Limit, env: NodeJS.ProcessEnv, most: number = CHECK_S): Limit {
  const { seconds } = limitOf({ [LIMIT_VAR]: env[LIMIT_VAR] ?? String(most) });
  return limitOf({ [LIMIT_VAR]: String(Math.max(0.001, Math.min(seconds, turn.left() / 1000))) });
}

const foundIn = (done: readonly Done[]): Finding[] => done.flatMap((d) => d.found ?? []);

/** The parts of a check less what the checks of `like`, documents that were there, say of them too. What a part of
 *  theirs that came to no end would have borne out is not known: such a part counts as not come to its end either. */
function unusual({ done, missed }: Parts, like: readonly Parts[]): Parts {
  const theirs = new Set(foundIn(like.flatMap((l) => l.done)).map((f) => f.key));
  const isOpen = (d: Done): boolean => (d.found ?? []).length > 0 && like.some((l) => l.missed.includes(d.part));
  const weighed = done.filter((d) => !isOpen(d)).map((d) => ({ ...d, found: (d.found ?? []).filter((f) => !theirs.has(f.key)) }));
  return { done: weighed, missed: [...missed, ...done.filter(isOpen).map((d) => d.part)] };
}

/** `dir`: the session's folder of copies, `kept` in it; `env`: with the session's id, by which ao check finds the copies of a joined document's own. */
async function lookedAt(file: string, dir: string, kept: ReadonlyMap<string, string>, nameOf: (file: string) => string, reader: Reader, env: NodeJS.ProcessEnv, turn: Limit, told: () => string): Promise<Looked> {
  const from = await copiesIn(kept, file, reader);
  keepFound(dir, file, from);
  const limit = oneOf(turn, env);
  const partsOf = (now: string, old: string | null): Promise<Parts> => firstParts(now, old, Infinity, env, limit);
  const olds = from.map(({ path, was }) => {
    const stands = was !== file && canRead(was) && versionAt(was) === versionAt(path);
    return { said: was === file ? AS_IT_CAME : nameOf(was), path: stands ? was : path, stands };
  });
  const [first] = from;
  const own = await partsOf(file, from.length > 1 ? null : (first?.path ?? null));
  // What the documents of its kind that were there say of themselves is how this person's documents are.
  const like = first === undefined && foundIn(own.done).length > 0 ? [...kept].filter(([was]) => kindOf(was) === kindOf(file)).slice(0, USUAL) : [];
  const { done, missed } = unusual(own, await Promise.all(like.map(([, at]) => partsOf(at, null))));
  const all = foundIn(done);
  const ofOne = first === undefined || from.length > 1 ? null : first;
  // A new file made from a document is held against that document, and what the session itself had put in there is no loss either.
  const found = ofOne === null ? all : await lessOwn(ofOne.was === file ? all : againstSource(all), { dir, file: ofOne.was, was: ofOne.path }, told, env, limit);
  return { found: [...found, ...(await earlierMarkup(file, from, kept, nameOf, reader)), ...broughtSlides(file, from, kept, nameOf), ...broughtSheets(file, from, kept, nameOf), ...droppedChanges(file, kept, nameOf), ...(await leftOut(file, from, kept, nameOf, reader))], missed: missed.map((k) => namesOf(file)[k] ?? ""), olds };
}

/** The line for what was not looked at: a turn never ends on it without a word. */
function notLooked(name: string, { missed, olds }: Looked): string[] {
  const [old] = olds;
  const against = olds.length === 1 && old?.said === AS_IT_CAME ? ` --against "${old.path}"` : "";
  return missed.length === 0 ? [] : [`The check did not come to its end. Not looked at: ${missed.join("; ")}. Run it yourself: ao check "${name}"${against}`];
}

/** What a first look at a document, with no page drawn, shows: a fault that holds any turn; nothing, in all that there is
 *  to look at; or that there is more to look at. */
async function firstLook(file: string, dir: string, kept: ReadonlyMap<string, string>, reader: Reader, env: NodeJS.ProcessEnv, turn: Limit): Promise<"wrong" | "right" | "open"> {
  const isHere = (from: readonly Copy[]): boolean => [file, ...from.map((o) => o.path)].every(isSmall);
  const weighed = async (): Promise<readonly Copy[]> => {
    const from = await copiesIn(kept, file, reader);
    keepFound(dir, file, from);
    return from;
  };
  // Whether a new workbook keeps a sheet of the one it seems made from takes a second or more of a large one. Its check
  // asks that itself where their names differ, so it begins at once, and the same is weighed here meanwhile.
  const seems = kindOf(file) !== "workbook" || kept.has(file) ? [] : await copiesIn(kept, file, reader, seemsFrom);
  const isAtOnce = seems.length === 1 && seems.every((o) => basename(o.path) !== basename(file)) && !isHere(seems);
  const from = isAtOnce ? seems : await weighed();
  const [{ done }] = await Promise.all([firstParts(file, from.length > 1 ? null : (from[0]?.path ?? null), UNDRAWN[kindOf(file) ?? "docx"], env, oneOf(turn, env, SURE_S), isHere(from)), isAtOnce ? weighed() : null]);
  const found = foundIn(done);
  if (found.some(isSure)) return "wrong";
  return found.length === 0 && done.length === namesOf(file).length && done.every((d) => d.found !== null) ? "right" : "open";
}

/** The documents of session `id`'s request that nobody has looked at as they are now, with what `end` is held for of each.
 *  `start`: performance.now() when the turn's end began. `told`: the places of each document whose loss is said already.
 *  Where sure faults alone hold the turn, a document without one is left on a list, `rest`, for when it is over; so is
 *  each of a turn that is held and not looked at once more, as it may write them again. Of a turn that is over, those of
 *  the list are looked at, which `told` names. */
export async function copiesDue(id: string, reply: string, nameOf: (file: string) => string, env: NodeJS.ProcessEnv, start: number, end: TurnEnd = new TurnEnd(), told: Lost["places"] = new Map()): Promise<string[]> {
  const dir = copiesOf(id, env);
  if (dir === null) return [];
  const [record, left] = [join(end.isOver ? dirname(dir) : dir, "said.json"), new Set(linesIn(join(dir, "left")))];
  const had = readJson(record, SaidSchema) ?? {};
  // A later request does the same again elsewhere under the same key; what stands since an earlier one has the same words.
  const at = statSync(join(dir, "at"), { throwIfNoEntry: false })?.mtimeMs ?? 0;
  const ended = statSync(join(dir, "ended"), { throwIfNoEntry: false })?.mtimeMs ?? 0;
  /** Whether a turn that is over is looked at in `f`: it stands on the list, and nobody wrote it since. */
  const isLeft = (f: string): boolean => told.has(f) && (statSync(f, { throwIfNoEntry: false })?.mtimeMs ?? Infinity) <= ended;
  const [kept, asked] = [keptIn(dir), askedIn(dir)];
  const changed = linesIn(join(dir, "changed")).filter((f) => canRead(f) && kindOf(f) !== null);
  const files = changed
    .filter((f) => (!end.isOver || isLeft(f)) && !left.has(f) && had[f]?.version !== versionAt(f) && isOthers(f) && !isStep(f, changed, kept, asked, reply))
    .slice(0, FILES);
  if (files.length === 0) return [];
  const [reader, out, turn] = [new Reader(env), new Array<string>(), limitOf({ [LIMIT_VAR]: String(TURN_S) }, start)];
  const rest: string[] = [];
  const own = { ...env, CLAUDE_CODE_SESSION_ID: id };
  /** What a check of its own showed the turn that is over, which it left, is no news with the next request. */
  const shown = once(() => (end.isOver && end.record !== null ? shownIn(end.record, at) : ""));
  const saidOf = once(() => `${end.record === null ? "" : toldIn(end.record)}\n${reply}`);
  for (let i = 0; i < files.length; i += TOGETHER) {
    const looked = files.slice(i, i + TOGETHER).filter((f) => !end.isOver || isLeft(f)).map(async (file): Promise<string[]> => {
      const said = had[file]?.at === at ? had[file].said : [];
      const lines = had[file]?.lines ?? [];
      const first = end.forAll || end.isOver ? "wrong" : await firstLook(file, dir, kept, reader, own, turn).catch(() => "open");
      if (first !== "wrong") {
        if (first === "right") had[file] = { version: versionAt(file), at, said, lines };
        else rest.push(file);
        return [];
      }
      // A check that fails says so once, and is not tried again on the same bytes.
      const looked = await lookedAt(file, dir, kept, nameOf, reader, own, turn, saidOf).catch((): Looked => ({ found: [], missed: namesOf(file), olds: [] }));
      if (end.isOver && !isLeft(file)) return [];
      const { missed, olds } = looked;
      const found = lessTold(looked.found, told.get(file) ?? new Set()).filter((f) => !isGivenIn(asked, f));
      const fresh = found.filter((f) => !said.includes(f.key) && !lines.includes(wordsOf(f)) && isNews(f, said) && !isTold(f, reply) && !shown().includes(wordsOf(f).slice(0, SHOWN)));
      had[file] = { version: versionAt(file), at, said: [...new Set([...said, ...found.map((f) => f.key)])], lines: [...new Set([...lines, ...found.map(wordsOf)])] };
      if (!end.isHeldFor(file, fresh, missed.length > 0 && !end.isSecond)) return [];
      const isGone = fresh.some((f) => f.key.startsWith("gone "));
      return [
        olds.length === 0 ? `${nameOf(file)}:` : `${nameOf(file)} against ${listed(olds.map((o) => o.said))}:`,
        ...(fresh.length === 0 ? [] : findingLines(fresh)),
        ...(isGone ? olds.filter((o) => olds.length === 1 || !o.stands).map((o) => `${olds.length === 1 || o.said === AS_IT_CAME ? "The file as it was" : `${o.said} as it was`} is ${o.path}.`) : []),
        ...notLooked(nameOf(file), looked),
      ];
    });
    out.push(...(await Promise.all(looked)).flat());
  }
  await reader.close();
  writeJson(record, had);
  if (end.isHeld && (end.isSecond || !end.forAll)) rest.push(...files.filter((f) => !rest.includes(f)));
  if (rest.length > 0) writeJson(join(dir, "rest"), { reply, files: rest.map((file) => ({ file, told: [...(told.get(file) ?? [])] })), record: end.record } satisfies Rest);
  return out;
}

/** The line for words that the reply of session `id` tells of and that no document has. `record`: where the session's record lies. */
export function untrueDue(id: string, reply: string, record: string | null, nameOf: (file: string) => string, env: NodeJS.ProcessEnv): string[] {
  const dir = copiesOf(id, env);
  if (dir === null) return [];
  const changed = linesIn(join(dir, "changed")).filter((f) => canRead(f) && kindOf(f) !== null && !isPrint(f));
  return notAsTold(changed, [...keptIn(dir).values()], () => (record === null ? [] : writtenBy(record)), reply, nameOf);
}

/** The line for the working files that session `id`'s request left beside the documents it changed, if any. `held`:
 *  whether something else holds the turn. */
export function leftDue(id: string, reply: string, nameOf: (file: string) => string, env: NodeJS.ProcessEnv, held: boolean): string[] {
  const dir = copiesOf(id, env);
  const changed = dir === null ? [] : linesIn(join(dir, "changed")).filter((f) => existsSync(f));
  const left = dir === null || changed.length === 0 ? null : leftBeside(changed, dir, reply, nameOf, held);
  return left === null ? [] : [left];
}
