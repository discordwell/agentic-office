// A Word file's pages as ao look's converter lays them out, read as text: the file as it reads with its pending
// changes accepted (the clean look, word-look.ts). The same bytes are laid out once, however many of a save's checks
// ask for them.
import { createHash } from "node:crypto";
import { pdfiumEngine, type PdfiumEngine } from "@agentic-office/runtime/pdf";
import { wordLook } from "@agentic-office/service/print";
import { linesOfPages, officeConverter } from "@agentic-office/service/render";
import { aoHost } from "@agentic-office/host/host";
import type { Limit } from "./limit.ts";
import type { PageText } from "./page-lines.ts";

/** What a line on these pages says of them first, as the program that draws them ends a page by its own rules. */
export const LAID_BY = "as LibreOffice lays the pages out";

/** A file's pages, or why there are none: null where no converter is there. */
export type LaidOut =
  | { readonly ok: true; readonly pages: readonly PageText[] }
  | { readonly ok: false; readonly why: string | null };

/** The layouts asked for last, by the converter and the file's bytes: a save's own, and the file's before it. */
const asked = new Map<string, Promise<LaidOut>>();
const KEPT = 4;
const keyOf = (bytes: Uint8Array, env: NodeJS.ProcessEnv): string =>
  [env["SOFFICE"], env["PATH"], createHash("sha256").update(bytes).digest("hex")].join("\n");

function keep(key: string, pages: Promise<LaidOut>): void {
  asked.delete(key);
  asked.set(key, pages);
  for (const old of [...asked.keys()].slice(0, -KEPT)) asked.delete(old);
}

/** Each page's lines, their feet and tops, or why the file was not laid out. */
export function laidOut(
  name: string,
  bytes: Uint8Array,
  env: NodeJS.ProcessEnv,
  limit: Limit,
): Promise<LaidOut> {
  const key = keyOf(bytes, env);
  const had = asked.get(key);
  if (had !== undefined) return had;
  const pages = layOut(name, bytes, env, limit);
  keep(key, pages);
  // What this call could not lay out, another may.
  void pages.then((r) => {
    if (!r.ok && asked.get(key) === pages) asked.delete(key);
  });
  return pages;
}

/** The pages alone; null with no converter, or a layout refused or past the call's limit. */
export async function laidPages(
  name: string,
  bytes: Uint8Array,
  env: NodeJS.ProcessEnv,
  limit: Limit,
): Promise<readonly PageText[] | null> {
  const r = await laidOut(name, bytes, env, limit);
  return r.ok ? r.pages : null;
}

/** `now`, whose words are `was`'s but for page numbers written into them, taken to lay out as it does. */
export function laysOutAs(now: Uint8Array, was: Uint8Array, env: NodeJS.ProcessEnv): void {
  const pages = asked.get(keyOf(was, env));
  if (pages !== undefined) keep(keyOf(now, env), pages);
}

async function layOut(
  name: string,
  bytes: Uint8Array,
  env: NodeJS.ProcessEnv,
  limit: Limit,
): Promise<LaidOut> {
  const transport = aoHost().converter(env, limit);
  if (transport === null) return { ok: false, why: null };
  const engines: PdfiumEngine[] = [];
  const engine = (k: number): PdfiumEngine => (engines[k] ??= pdfiumEngine());
  try {
    const clean = wordLook(bytes, "clean");
    const drawn = await linesOfPages(
      { name, bytes: typeof clean === "string" ? bytes : clean },
      { converter: officeConverter(transport), engine },
      limit.left(),
    );
    return drawn.ok ? { ok: true, pages: drawn.value } : { ok: false, why: drawn.refusal.code };
  } catch (error) {
    return { ok: false, why: error instanceof Error ? error.message : String(error) };
  } finally {
    await Promise.all(engines.map((e) => e.close()));
  }
}
