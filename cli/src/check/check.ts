// ao check: a file as it is now against the file as it was, whoever changed it. Nothing is written but the values a
// workbook's formulas come to, and those only when asked.
import { existsSync, realpathSync } from "node:fs";
import { basename } from "node:path";
import { listed, type Finding } from "@agentic-office/service/ao/check";
import { sameFile } from "@agentic-office/service/core";
import { brought, givenTo } from "@agentic-office/host/door";
import { pathsOf, type Paths } from "@agentic-office/host/state";
import { noAnswerIn } from "@agentic-office/host/soffice";
import type { Limit } from "../limit.ts";
import { seedOf } from "../look.ts";
import { sessionId } from "../sessions.ts";
import type { Said } from "../verbs.ts";
import { bookParts } from "./book.ts";
import { asTurnLeft, copiesFor, wasTold } from "./copy-of.ts";
import { deckParts } from "./deck.ts";
import { lessGiven } from "./given.ts";
import { againstSource, crossedOf, lessCrossed, together, type Old } from "./joined.ts";
import { keepsSheetOf } from "./kept-sheet.ts";
import { bytesOf, kindOf } from "./kinds.ts";
import { lessMadeBefore } from "./own-made.ts";
import { type FileKind, byExcel, findingLines, LATER, MAYBE_OTHERS } from "@agentic-office/service/ao/found";
import { PARTS, type Done, type Names, type Part } from "./parts.ts";
import { pdfParts } from "./pdf.ts";
import { officeParts } from "./under-password.ts";
import { valuesStored } from "./values.ts";
import { wordParts } from "./word.ts";

export interface CheckAsk {
  /** The file as it was; null: as ao open found it, while its folder is there, or as the plugin's hook copied it. */
  readonly against: string | null;
  /** Store the values a workbook's formulas come to first. */
  readonly values: boolean;
}

const said = (exit: Said["exit"], ...lines: readonly string[]): Said => ({ exit, text: lines.join("\n") });

type PartsOf = (old: Uint8Array | null, bytes: Uint8Array, env: NodeJS.ProcessEnv, limit: Limit, joined: boolean, names?: Names) => readonly Part[];
const office = (kind: FileKind, partsOf: PartsOf): PartsOf => (old, bytes, ...rest) => officeParts(kind, old, bytes, (was) => partsOf(was, bytes, ...rest));
const PARTS_OF: Readonly<Record<FileKind, PartsOf>> = { workbook: office("workbook", bookParts), pptx: office("pptx", deckParts), pdf: pdfParts, docx: office("docx", wordParts) };

const stops = (found: readonly Finding[] | null): boolean => found?.some((f) => f.rank === 0) === true;

/** What a part finds in a file its program stops at, where ids and names may stand twice; null where it cannot be read for them. */
const readable = async (find: Part): Promise<readonly Finding[] | null> => {
  try {
    return await find();
  } catch {
    return null;
  }
};

/** Each part of the check of `bytes`, against `old` where it is known; one that would begin past the limit does not. `names`: what the two files are called. */
export async function* checked(kind: FileKind, old: Uint8Array | null, bytes: Uint8Array, env: NodeJS.ProcessEnv, limit: Limit, names?: Names): AsyncGenerator<Done> {
  let stopped = false;
  for (const [part, find] of PARTS_OF[kind](old, bytes, env, limit, false, names).entries()) {
    try {
      const found = limit.left() <= 0 ? null : await (stopped ? readable(find) : find());
      stopped ||= stops(found);
      yield { part, found: found === null ? null : await lessGiven(found, old === null ? [] : [old], env, limit) };
    } catch (error) {
      console.error(`ao check: ${PARTS[kind][part] ?? ""}: ${String(error)}`);
      yield { part, found: null, failed: true };
    }
  }
}

/** The same against each document that it was joined from. */
async function* checkedJoined(kind: FileKind, olds: readonly Old[], bytes: Uint8Array, env: NodeJS.ProcessEnv, limit: Limit): AsyncGenerator<Done> {
  const checks = olds.map((old) => PARTS_OF[kind](old.bytes, bytes, env, limit, true));
  const crossed = kind === "docx" ? crossedOf(olds, bytes) : [];
  for (const part of PARTS[kind].keys()) {
    const each: (readonly Finding[] | null)[] = [];
    for (const parts of checks) each.push(limit.left() > 0 ? ((await parts[part]?.()) ?? null) : null);
    const all = together(olds, each);
    const found = all === null ? null : [...(part === 0 ? crossed : []), ...lessCrossed(all, crossed)];
    yield { part, found: found === null ? null : await lessGiven(found, olds.map((o) => o.bytes), env, limit) };
  }
}

async function* checkedAgainst(kind: FileKind, olds: readonly Old[], { file, bytes }: { readonly file: string; readonly bytes: Uint8Array }, env: NodeJS.ProcessEnv, limit: Limit): AsyncGenerator<Done> {
  const [old] = olds;
  if (olds.length > 1) return yield* checkedJoined(kind, olds, bytes, env, limit);
  const names = { was: old?.name ?? "", now: basename(file), file };
  for await (const d of checked(kind, old?.bytes ?? null, bytes, env, limit, names)) yield { ...d, found: old?.source === true && d.found !== null ? againstSource(d.found) : d.found };
}

/** The same against the file as it was, less what this session itself had put in before. */
async function* checkedAsItWas(kind: FileKind, olds: readonly Old[], now: { readonly file: string; readonly bytes: Uint8Array }, env: NodeJS.ProcessEnv, limit: Limit): AsyncGenerator<Done> {
  const [old, ...more] = olds;
  for await (const d of checkedAgainst(kind, olds, now, env, limit))
    yield d.found === null || old === undefined || more.length > 0 ? d : { ...d, found: await lessMadeBefore(d.found, now.file, old.bytes, env, limit) };
}

/** What the file as it was is called, and whether all that differs from it is this work's own. */
interface Against {
  readonly said: string;
  readonly own: boolean;
  /** It is the file as the session's last turn left it; and the end of a turn named something in it. */
  readonly left?: boolean;
  readonly told?: boolean;
  /** It is one earlier state of the file, whose own faults are not named: no source that the file was made from. */
  readonly older?: boolean;
  /** Not a byte of its parts differs. */
  readonly same?: boolean;
}

/** A check's answer from the parts that came to an end. `stored`: what is said first, such as what --values stored. `why`: why parts of it did not come to an end, where that is not the time. */
export function answerOf(name: string, against: Against | null, kind: FileKind, done: readonly Done[], stored: readonly string[], seconds: number, why: string | null = null): Said {
  const found = done.flatMap((d) => d.found ?? []);
  const ended = new Set(done.flatMap((d) => (d.found === null ? [] : [d.part])));
  const failed = new Set(done.flatMap((d) => (d.failed === true ? [d.part] : [])));
  const [broken, slow] = [true, false].map((x) => PARTS[kind].filter((_, i) => !ended.has(i) && failed.has(i) === x)) as [string[], string[]];
  const notChecked = (parts: readonly string[], cause: string, longer: string): string[] =>
    parts.length === 0 ? [] : [`Not checked${cause}: ${parts.join("; ")}. Look at ${parts.length === 1 ? "that" : "those"} yourself${longer}.`];
  const [cause, longer] = why === null ? [` within ao's ${seconds} s`, `, or give the check longer: AO_LIMIT_S=${seconds * 5} before the command`] : [`, as ${why}`, ""];
  const late = [...notChecked(broken, ", as ao failed at it", ""), ...notChecked(slow, cause, longer)];
  const file = `${name}${against === null ? "" : ` against ${against.said}`}`;
  if (found.length > 0) return said(1, ...stored, `${file}, the worst first:`, ...findingLines(found), ...(against === null || against.own ? [] : [MAYBE_OTHERS]), ...late);
  if (late.length > 0) return said(1, ...stored, `${file}: nothing to mend found in what was checked.`, ...late);
  // As after a script that failed before it saved.
  if (against?.left === true && against.same === true) return said(0, ...stored, `${file}: nothing in it has changed since your last answer.`);
  if (against?.left === true) return said(0, ...stored, `${file}: nothing to mend found in what changed since your last answer.${against.told === true ? " What was open then is not named again." : ""}`);
  if (against?.same === true) return said(0, ...stored, `${file}: the two files are the same, so there is no change to check.`);
  return said(0, ...stored, `${file}: nothing to mend found${against?.older === true ? " in what changed; older faults are not named" : ""}.`);
}

const OPENED = "the file as ao open found it";

/** The file as it was where no command names it: the last one that no save of this session wrote, as its folder
 *  keeps it, or a copy, which for a new file is that of the document it was made from, or of each it was joined from. */
async function asItWas(p: Paths, env: NodeJS.ProcessEnv): Promise<readonly Old[]> {
  const [given, opened] = [givenTo(p, sessionId(env["CLAUDE_CODE_SESSION_ID"])), seedOf(p)];
  if (given !== null) return [{ bytes: given.bytes, name: p.name, said: given.later ? LATER : OPENED, own: true }];
  if (opened !== null) return [{ bytes: opened.bytes, name: p.name, said: OPENED }];
  return (await copiesFor(p.file, env)).map((c) => ({ bytes: bytesOf(c.path), name: basename(c.path), said: c.said, ...(c.source ? { source: true } : {}) }));
}

/** Each part of the check of `file` against the file as it was, where no command names that, as it ends. */
export async function* checkedByItself(file: string, kind: FileKind, env: NodeJS.ProcessEnv, limit: Limit): AsyncGenerator<Done> {
  yield* checkedAsItWas(kind, await asItWas(pathsOf(file), env), { file, bytes: bytesOf(file) }, env, limit);
}

/** `told`: called with each part as it ends. */
export async function aoCheck(file: string, { against, values }: CheckAsk, env: NodeJS.ProcessEnv, limit: Limit, told: (done: Done) => void = () => undefined): Promise<Said> {
  const p = pathsOf(file);
  if (against !== null) await brought([pathsOf(against).file]);
  for (const path of [p.file, ...(against === null ? [] : [against])]) if (!existsSync(path)) return said(2, `ao: no file ${path}`);
  const kind = kindOf(p.name);
  if (kind === null) return said(2, `ao check: ${file} is no Word file, workbook, deck or PDF`);
  if (against !== null && kindOf(against) !== kind)
    return said(2, `ao check: ${against} is no earlier ${p.name}: name the file as it was, of the same kind`);
  if (values && kind !== "workbook") return said(2, `ao check: --values stores the values of a workbook's formulas, and ${file} is none`);
  // A file written over in place and held against its own path shows nothing of what the change took from it.
  const itself = against !== null && realpathSync(against) === realpathSync(p.file);
  const named: Old | null = against === null || itself ? null : { bytes: bytesOf(against), name: basename(against), said: basename(against) };
  const bytes = bytesOf(p.file);
  const another = named !== null && kind === "workbook" && named.said !== p.name && !keepsSheetOf(named.bytes, bytes);
  const olds = named === null ? await asItWas(p, env) : another ? [] : [named];
  const apart = another ? [`${p.name} keeps no sheet of ${named.said}, so it is looked at by itself.`] : [];
  const alone = itself && olds.length === 0 ? [`${p.name} is that very file, not the file as it was: nothing says what the change took from it. Name a copy from before the change, if there is one.`] : [];
  const stored = [...alone, ...apart, ...(values ? [await valuesStored(p, olds.length === 1 ? (olds[0]?.bytes ?? null) : null, env, limit)] : [])];
  const done: Done[] = [];
  for await (const each of checkedAsItWas(kind, olds, { file: p.file, bytes: values ? bytesOf(p.file) : bytes }, env, limit)) {
    const d: Done = { ...each, found: values && each.found !== null ? each.found.map(byExcel) : each.found };
    done.push(d);
    told(d);
  }
  return answerOf(p.name, olds.length === 0 ? null : { said: listed(olds.map((o) => o.said)), own: olds.every((o) => o.own === true), older: olds.length === 1 && olds[0]?.source !== true, left: olds.some((o) => asTurnLeft(p, o.bytes, env)), told: wasTold(p, env), same: !values && olds.every((o) => sameFile(bytes, o.bytes)) }, kind, done, stored, limit.seconds, noAnswerIn(limit) ?? (done.some((d) => stops(d.found)) ? "the file does not open as it should" : null));
}
