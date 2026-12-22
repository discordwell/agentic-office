// ao check: a file as it is now against the file as it was, whoever changed it. Nothing is written but the values a
// workbook's formulas come to, and those only when asked.
import { existsSync, readFileSync } from "node:fs";
import { basename } from "node:path";
import { plural } from "@agentic-office/contracts/view";
import type { Finding } from "@agentic-office/service/ao/check";
import { pathsOf } from "@agentic-office/host/state";
import type { Limit } from "../limit.ts";
import type { Said } from "../verbs.ts";
import { bookFound } from "./book.ts";
import { deckFound } from "./deck.ts";
import { pdfFound } from "./pdf.ts";
import { findingLines } from "./say.ts";
import { valuesStored } from "./values.ts";
import { wordFound } from "./word.ts";

export interface CheckAsk {
  /** The file as it was; null: the one ao kept, if any. */
  readonly against: string | null;
  /** Store the values a workbook's formulas come to first. */
  readonly values: boolean;
}

const said = (exit: Said["exit"], ...lines: readonly string[]): Said => ({ exit, text: lines.join("\n") });
const bytesOf = (path: string): Uint8Array => new Uint8Array(readFileSync(path));
const kindOf = (path: string): string => (/\.xls[xm]$/iu.test(path) ? "workbook" : (/\.(docx|pptx|pdf)$/iu.exec(path)?.[1] ?? "").toLowerCase());

/** What a person would mind in `bytes`, against `old` where it is known. */
export async function findingsOf(name: string, old: Uint8Array | null, bytes: Uint8Array, env: NodeJS.ProcessEnv, limit: Limit): Promise<Finding[]> {
  const kind = kindOf(name);
  if (kind === "workbook") return bookFound(old, bytes, env, limit);
  if (kind === "pptx") return deckFound(old, bytes, env);
  if (kind === "pdf") return pdfFound(old, bytes, env, limit);
  return wordFound(old, bytes);
}

export async function aoCheck(file: string, { against, values }: CheckAsk, env: NodeJS.ProcessEnv, limit: Limit): Promise<Said> {
  const p = pathsOf(file);
  for (const path of [p.file, ...(against === null ? [] : [against])]) if (!existsSync(path)) return said(2, `ao: no file ${path}`);
  if (kindOf(p.name) === "") return said(2, `ao check: ${file} is no Word file, workbook, deck or PDF`);
  if (against !== null && kindOf(against) !== kindOf(p.name))
    return said(2, `ao check: ${against} is no earlier ${p.name}: name the file as it was, of the same kind`);
  if (values && kindOf(p.name) !== "workbook") return said(2, `ao check: --values stores the values of a workbook's formulas, and ${file} is none`);
  const old = against === null ? null : bytesOf(against);
  const stored = values ? [await valuesStored(p, old, env, limit)] : [];
  const found = await findingsOf(p.name, old, bytesOf(p.file), env, limit);
  const beside = against === null ? "" : ` against ${basename(against)}`;
  if (found.length === 0) return said(0, ...stored, `${p.name}${beside}: nothing to mend found.`);
  return said(1, ...stored, `${p.name}${beside}: ${plural(found.length, "thing")} a person would mind, the worst first:`, ...findingLines(found));
}
