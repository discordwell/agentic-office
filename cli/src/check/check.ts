// ao check: a file as it is now against the file as it was, whoever changed it. Nothing is written but the values a
// workbook's formulas come to, and those only when asked.
import { existsSync, readFileSync, realpathSync } from "node:fs";
import { basename } from "node:path";
import type { Finding } from "@agentic-office/service/ao/check";
import { brought } from "@agentic-office/host/door";
import { pathsOf, type Paths } from "@agentic-office/host/state";
import type { Limit } from "../limit.ts";
import { seedOf } from "../look.ts";
import type { Said } from "../verbs.ts";
import { bookParts } from "./book.ts";
import { copyBytes } from "./copy-of.ts";
import { deckParts } from "./deck.ts";
import { PARTS, type Done, type FileKind, type Part } from "./parts.ts";
import { pdfParts } from "./pdf.ts";
import { findingLines } from "./say.ts";
import { valuesStored } from "./values.ts";
import { wordParts } from "./word.ts";

export interface CheckAsk {
  /** The file as it was; null: as ao open found it, while its folder is there, or as the plugin's hook copied it. */
  readonly against: string | null;
  /** Store the values a workbook's formulas come to first. */
  readonly values: boolean;
}

const said = (exit: Said["exit"], ...lines: readonly string[]): Said => ({ exit, text: lines.join("\n") });
export const bytesOf = (path: string): Uint8Array => new Uint8Array(readFileSync(path));

/** What a file is by its name; null for one no check takes. */
export const kindOf = (path: string): FileKind | null =>
  /\.xls[xm]$/iu.test(path) ? "workbook" : ((/\.(docx|pptx|pdf)$/iu.exec(path)?.[1]?.toLowerCase() as FileKind | undefined) ?? null);

function partsOf(kind: FileKind, old: Uint8Array | null, bytes: Uint8Array, env: NodeJS.ProcessEnv, limit: Limit): readonly Part[] {
  if (kind === "workbook") return bookParts(old, bytes, env, limit);
  if (kind === "pptx") return deckParts(old, bytes, env, limit);
  return kind === "pdf" ? pdfParts(old, bytes, env, limit) : wordParts(old, bytes, env, limit);
}

/** Each part of the check of `bytes`, against `old` where it is known; one that would begin past the limit does not. */
export async function* checked(kind: FileKind, old: Uint8Array | null, bytes: Uint8Array, env: NodeJS.ProcessEnv, limit: Limit): AsyncGenerator<Done> {
  for (const [part, find] of partsOf(kind, old, bytes, env, limit).entries()) yield { part, found: limit.left() > 0 ? await find() : null };
}

/** A check's answer from the parts that came to an end. `stored`: what is said first, such as what --values stored. */
export function answerOf(name: string, against: string | null, kind: FileKind, done: readonly Done[], stored: readonly string[], seconds: number): Said {
  const found = done.flatMap((d) => d.found ?? []);
  const ended = new Set(done.flatMap((d) => (d.found === null ? [] : [d.part])));
  const missed = PARTS[kind].filter((_, i) => !ended.has(i));
  const late = missed.length === 0 ? [] : [`Not checked within ao's ${seconds} s: ${missed.join("; ")}. Look at ${missed.length === 1 ? "that" : "those"} yourself, or give the check longer: AO_LIMIT_S=${seconds * 5} before the command.`];
  const file = `${name}${against === null ? "" : ` against ${basename(against)}`}`;
  if (found.length > 0) return said(1, ...stored, `${file}, the worst first:`, ...findingLines(found), ...late);
  if (missed.length > 0) return said(1, ...stored, `${file}: nothing to mend found in what was checked.`, ...late);
  return said(0, ...stored, `${file}: nothing to mend found.`);
}

/** What to do about formulas with no value once --values has stored those ao works out. */
const byExcel = (f: Finding): Finding =>
  f.key === "no stored values" ? { ...f, fix: "Open it in Excel and save it, or say in your reply that Excel fills them when it opens the file" } : f;

/** The file as it was where no command names it, and what an answer calls it: as its folder keeps it, or a copy. */
function asItWas(p: Paths, env: NodeJS.ProcessEnv): { readonly bytes: Uint8Array; readonly said: string } | null {
  const opened = seedOf(p);
  if (opened !== null) return { bytes: opened.bytes, said: "the file as ao open found it" };
  const copy = copyBytes(p, env);
  return copy === null ? null : { bytes: copy, said: "the file as it was when this request came" };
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
  const given = against === null ? null : bytesOf(against);
  // A file written over in place and held against its own path shows nothing of what the change took from it.
  const itself = against !== null && realpathSync(against) === realpathSync(p.file);
  const known = given === null || itself ? asItWas(p, env) : null;
  const old = known?.bytes ?? (itself ? null : given);
  const alone = itself && known === null ? [`${p.name} is that very file, not the file as it was: nothing says what the change took from it. Name a copy from before the change, if there is one.`] : [];
  const stored = [...alone, ...(values ? [await valuesStored(p, old, env, limit)] : [])];
  const done: Done[] = [];
  for await (const { part, found } of checked(kind, old, bytesOf(p.file), env, limit)) {
    const d: Done = { part, found: values && found !== null ? found.map(byExcel) : found };
    done.push(d);
    told(d);
  }
  return answerOf(p.name, known === null ? (itself ? null : against) : known.said, kind, done, stored, limit.seconds);
}
