// A Word file's pages, read as text, as the program that lays out a save's pages ends them (page-drawer.ts): the file as
// it reads with its pending changes accepted (the clean look, word-look.ts). The same bytes are laid out once, however
// many of a save's checks ask for them.
import { createHash } from "node:crypto";
import { pdfiumEngine, type PdfiumEngine } from "@agentic-office/runtime/pdf";
import { wordFacesOff, wordLook, type FaceOff } from "@agentic-office/service/print";
import { linesOfPages } from "@agentic-office/service/render";
import type { ConvertInput, OfficeConverter } from "@agentic-office/contracts/render";
import type { Paths } from "@agentic-office/host/state";
import type { Limit } from "./limit.ts";
import { LIBRE, ownFailed, pageDrawer, type PageDrawer } from "./page-drawer.ts";
import type { PageText } from "./page-lines.ts";

/** What a line on these pages says of them first, as each program ends a page by its own rules. */
export const laidBy = (by: string): string => `as ${by} lays the pages out`;

/** A file's pages and the program that laid them out. */
export interface LaidPages {
  readonly pages: readonly PageText[];
  readonly by: string;
  /** The faces that set a good part of its words and were drawn in other widths: its pages end elsewhere in them. */
  readonly off: readonly string[];
}

/** They, or why there are none: null where no program is there. */
export type LaidOut =
  | ({ readonly ok: true } & LaidPages)
  | { readonly ok: false; readonly why: string | null };

/** The layouts asked for last, by the program and the file's bytes: a save's own, and the file's before it. */
const asked = new Map<string, Promise<LaidOut>>();
const KEPT = 4;
const keyOf = (bytes: Uint8Array, env: NodeJS.ProcessEnv, by: string): string =>
  [by, env["SOFFICE"], env["PATH"], createHash("sha256").update(bytes).digest("hex")].join("\n");

function keep(key: string, pages: Promise<LaidOut>): void {
  asked.delete(key);
  asked.set(key, pages);
  for (const old of [...asked.keys()].slice(0, -KEPT)) asked.delete(old);
}

/** Each page's lines, their feet and tops, or why the file was not laid out. `libre`: by LibreOffice alone. */
export function laidOut(
  p: Paths,
  bytes: Uint8Array,
  env: NodeJS.ProcessEnv,
  limit: Limit,
  libre = false,
): Promise<LaidOut> {
  const drawer = pageDrawer(p, env, limit, libre);
  if (drawer === null) return Promise.resolve({ ok: false, why: null });
  const key = keyOf(bytes, env, drawer.by);
  const had = asked.get(key);
  if (had !== undefined) return had;
  const pages = layOut(p, bytes, drawer).then((r) => {
    if (r.ok || drawer.by === LIBRE) return r;
    ownFailed(p);
    return laidOut(p, bytes, env, limit, true);
  });
  keep(key, pages);
  // What this call could not lay out, another may.
  void pages.then((r) => {
    if (!r.ok && asked.get(key) === pages) asked.delete(key);
  });
  return pages;
}

/** The pages alone; null with no program, or a layout refused or past the call's limit. */
export async function laidPages(
  p: Paths,
  bytes: Uint8Array,
  env: NodeJS.ProcessEnv,
  limit: Limit,
  libre = false,
): Promise<LaidPages | null> {
  const r = await laidOut(p, bytes, env, limit, libre);
  return r.ok ? r : null;
}

/** `now`, whose words are `was`'s but for page numbers written into them, taken to lay out as it does. */
export function laysOutAs(now: Uint8Array, was: Uint8Array, env: NodeJS.ProcessEnv, by: string): void {
  const pages = asked.get(keyOf(was, env, by));
  if (pages !== undefined) keep(keyOf(now, env, by), pages);
}

/** What LibreOffice's pages, as read, say of the file. */
export const laidIn = (read: PagesRead): LaidPages => ({
  pages: read.pages,
  by: LIBRE,
  off: read.off.filter(movesPages).map((f) => f.named),
});

async function layOut(p: Paths, bytes: Uint8Array, { by, converter, ms }: PageDrawer): Promise<LaidOut> {
  const clean = wordLook(bytes, "clean");
  const read = await pagesRead({ name: p.name, bytes: typeof clean === "string" ? bytes : clean }, converter, ms());
  return typeof read === "string"
    ? { ok: false, why: read }
    : { ok: true, ...laidIn(read), by };
}

/** A face that sets less than this share of a file's letters, its headings' say, moves no page's end. */
const PART = 0.1;
export const movesPages = (f: FaceOff): boolean => f.share >= PART;

interface PagesRead {
  readonly pages: readonly PageText[];
  readonly off: readonly FaceOff[];
}

/** The engines the last layout read its pages with, kept warm for the save's next one: the file as it was opened. */
let warm: PdfiumEngine[] = [];
let ending: ReturnType<typeof setTimeout> | undefined;
/** How long they are kept once no layout is at work: a server may be asked for none for hours. */
const WARM_MS = 5_000;

const ended = async (engines: readonly PdfiumEngine[]): Promise<void> => {
  await Promise.all(engines.map((e) => e.close()));
};

/** What `read` gives, with engines no other layout uses, the k-th made as it first asks for it. */
async function withEngines<T>(read: (engine: (k: number) => PdfiumEngine) => Promise<T>): Promise<T> {
  clearTimeout(ending);
  const engines = warm;
  warm = [];
  try {
    return await read((k) => (engines[k] ??= pdfiumEngine()));
  } finally {
    // Those of a layout that was at work beside this one.
    const others = warm;
    warm = engines;
    clearTimeout(ending);
    ending = setTimeout(() => void ended(warm.splice(0)), WARM_MS).unref();
    await ended(others);
  }
}

/** The lines of a Word file's pages, every one, and the faces its words were not drawn in; or why there are none. */
export async function pagesRead(
  file: ConvertInput,
  converter: OfficeConverter,
  ms: number,
): Promise<PagesRead | string> {
  try {
    const drawing = withEngines((engine) => {
      engine(0).start();
      return linesOfPages(file, { converter, engine }, ms);
    });
    // Counted while the converter draws, which this thread waits for; what fails of it is told after the drawing's own.
    const counting = Promise.try(() => wordFacesOff(file.bytes));
    counting.catch(() => undefined);
    const drawn = await drawing;
    if (!drawn.ok) return drawn.refusal.code;
    return { pages: drawn.value.pages, off: (await counting)(drawn.value.fonts) };
  } catch (error) {
    return error instanceof Error ? error.message : String(error);
  }
}
