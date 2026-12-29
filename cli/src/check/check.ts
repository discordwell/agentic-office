// ao check: what a finished file shows wrong, whatever wrote it, and where: a file that does not open whole, formulas with
// no value stored and errors in cells, text that a cell, a note's box or a chart cuts off, pieces of a slide past their
// place or over each other, tables and pages of a Word file that end badly. It says nothing of a file with none of these,
// and with `against` nothing of what that file had already. Only `values` writes.
import { existsSync, readFileSync } from "node:fs";
import type { OpenDocument } from "@agentic-office/contracts";
import { pathsOf } from "@agentic-office/host/state";
import type { BookRead } from "@agentic-office/service/ao/check";
import { bookFaults, faultSaid, newSince, opensWhole, tableFaults, unreadXml, type Fault } from "@agentic-office/service/ao/found";
import { DEFAULT_LIMITS, openPackage } from "@agentic-office/service/core";
import { modelOf } from "@agentic-office/service/folder/xlsx";
import type { Limit } from "../limit.ts";
import { shutBy, shutFile } from "../shut-file.ts";
import type { Said } from "../verbs.ts";
import { deckFaults } from "./deck.ts";
import { valuesStored } from "./values.ts";
import { pageFaults } from "./word-pages.ts";

export interface CheckAsked {
  /** The file as it was before the work, or those it may be made from. */
  readonly against: readonly string[];
  /** Whether a workbook's formulas are worked out and their values stored first. */
  readonly values: boolean;
}

type Kind = "Word" | "Excel" | "PowerPoint";
const PACKAGE = { Word: "wordprocessing", Excel: "spreadsheet", PowerPoint: "presentation" } as const;
const bytesOf = (path: string): Uint8Array => new Uint8Array(readFileSync(path));
const kindOf = (path: string): Kind | null => (/\.docx$/iu.test(path) ? "Word" : /\.xls[xm]$/iu.test(path) ? "Excel" : /\.pptx$/iu.test(path) ? "PowerPoint" : null);

/** Why a file does not open, as the rest of a sentence that its name starts; null where ao reads all its parts. */
function shutSaid(path: string, bytes: Uint8Array, kind: Kind): string | null {
  const early = shutFile(path);
  if (early !== null) return early;
  const read = openPackage(bytes, DEFAULT_LIMITS, [PACKAGE[kind]]);
  if (!read.ok) return shutBy(path, read.refusal);
  const why = unreadXml(read.doc);
  return why === null ? null : `is damaged: ${why}`;
}

const docIn = (bytes: Uint8Array | null, kind: Kind): OpenDocument | null => {
  const read = bytes === null ? null : openPackage(bytes, DEFAULT_LIMITS, [PACKAGE[kind]]);
  return read?.ok === true ? read.doc : null;
};
const bookIn = (bytes: Uint8Array | null): BookRead | null => {
  const read = bytes === null ? null : modelOf(bytes);
  return typeof read === "string" ? null : read;
};

export async function aoCheck(file: string, { against, values }: CheckAsked, env: NodeJS.ProcessEnv, limit: Limit): Promise<Said> {
  const [kind, p] = [kindOf(file), pathsOf(file)];
  if (kind === null) return { exit: 2, text: `ao check looks at Word files, workbooks and decks, and ${file} is none.` };
  if (values && kind !== "Excel") return { exit: 2, text: `ao check --values works out a workbook's formulas, and ${file} is none.` };
  const missing = [file, ...against].find((f) => !existsSync(f));
  if (missing !== undefined) return { exit: 2, text: `ao: no file ${missing}` };
  const [bytes, olds] = [bytesOf(file), against.map(bytesOf)];
  const shut = shutSaid(file, bytes, kind);
  if (shut !== null) return { exit: 1, text: `${p.name} ${shut}.` };
  const stored = values ? await valuesStored(p, env, limit, bookIn(olds[0] ?? null)) : null;
  const found = await leastIn(kind, stored === null ? bytes : bytesOf(file), olds, env, limit);
  if (typeof found === "string") return { exit: 1, text: `${p.name} does not open: ${found}` };
  return { exit: found.length === 0 ? 0 : 1, text: [...(stored === null ? [] : [stored]), ...found.map(faultSaid)].join("\n") };
}

/** What is wrong beside the one of the older files that leaves the least to say. */
async function leastIn(kind: Kind, bytes: Uint8Array, olds: readonly Uint8Array[], env: NodeJS.ProcessEnv, limit: Limit): Promise<Fault[] | string> {
  let least = await faultsIn(kind, bytes, olds[0] ?? null, env, limit);
  for (const was of olds.slice(1)) {
    if (typeof least === "string" || least.length === 0) break;
    const found = await faultsIn(kind, bytes, was, env, limit);
    if (found.length < least.length) least = found;
  }
  return least;
}

/** A string is why ao does not read the file. */
async function faultsIn(kind: Kind, bytes: Uint8Array, was: Uint8Array | null, env: NodeJS.ProcessEnv, limit: Limit): Promise<Fault[] | string> {
  const [doc, had] = [docIn(bytes, kind), docIn(was, kind)];
  const opens = doc === null ? [] : newSince(opensWhole(doc, kind), had === null ? [] : opensWhole(had, kind));
  if (kind === "Word") return [...opens, ...tableFaults(bytes, was), ...(await pageFaults(bytes, was, env, limit))];
  if (kind === "PowerPoint") {
    const found = deckFaults(bytes, was);
    return typeof found === "string" ? found : [...opens, ...found];
  }
  const now = modelOf(bytes);
  return typeof now === "string" ? now : [...opens, ...bookFaults(now, bookIn(was))];
}
