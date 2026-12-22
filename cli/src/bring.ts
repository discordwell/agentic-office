// ao bring: the tracked changes and comments of other copies of a Word file brought into it, each under its own
// author and date with the extent its copy gives it (core/bring), checked before anything is written; a PDF's copies
// bring their notes (pdf/bring.ts). Refused while
// the file's folder holds edits no save took. The result is written as one version with an undo record, so ao undo
// takes it back, and the folder is laid out again from it: the answer is the receipt, then what open prints.
import { existsSync, readFileSync } from "node:fs";
import { basename, resolve } from "node:path";
import { bringReceipt } from "@agentic-office/service/ao";
import {
  bringCopies,
  DEFAULT_LIMITS,
  openPackage,
  savePackage,
  type CopyFile,
} from "@agentic-office/service/core";
import { AO_AUTHOR, asking, openTurn } from "@agentic-office/host/session";
import { dateNow } from "@agentic-office/host/sidecar";
import { pathsOf, readHost } from "@agentic-office/host/state";
import { filesUnder } from "@agentic-office/host/store";
import { pdfBring } from "./pdf/bring.ts";
import { aoOpen, type Said } from "./verbs.ts";
import { versionWritten } from "./versions.ts";

const said = (exit: Said["exit"], ...lines: string[]): Said => ({ exit, text: lines.join("\n") });

const isPdf = (path: string): boolean => /\.pdf$/iu.test(path);

/** Why the call cannot run, or null. */
function refused(file: string, copies: readonly string[]): string | null {
  const p = pathsOf(file);
  if (!existsSync(p.file)) return `ao: no file ${p.file}`;
  const pdf = isPdf(p.name);
  if (!pdf && !/\.docx$/iu.test(p.name))
    return `ao bring: it brings changes into a Word file (.docx) and notes into a PDF (.pdf), and ${p.name} is neither`;
  for (const c of copies) {
    if (!existsSync(c)) return `ao: no file ${c}`;
    if (pdf && !isPdf(c)) return `ao bring: it brings notes from other copies of a PDF (.pdf), and ${c} is not one`;
    if (!pdf && !/\.docx$/iu.test(c))
      return `ao bring: it brings changes from Word files (.docx), and ${c} is not one`;
    if (resolve(c) === p.file) return `ao bring: ${c} is the file itself; name the other copies`;
  }
  return null;
}

/** The edits a save did not take in the file's folder, or none when it has no folder. */
async function edits(file: string): Promise<string[]> {
  const p = pathsOf(file);
  const host = readHost(p);
  if (host === null || filesUnder(p.folder).length === 0) return [];
  const t = await openTurn(p, host);
  const out = await asking(t);
  await t.close();
  return out;
}

/** The merged file written as the folder's next version, with an undo record, its folder laid out first if none. */
async function written(file: string, bytes: Uint8Array): Promise<Said | null> {
  const p = pathsOf(file);
  if (readHost(p) === null || filesUnder(p.folder).length === 0) {
    const first = await aoOpen(file);
    if (first.exit !== 0) return first;
  }
  return versionWritten(file, bytes, "Not brought");
}

/**
 * `only`: words that name the changes and comments to bring (core/bring/only.ts), none bringing them all; `author`:
 * whose the comments that say left-out changes are, else the folder's author, else "Agent"; of a PDF, whose notes to
 * bring, none bringing everyone's.
 */
export async function aoBring(
  file: string,
  copies: readonly string[],
  only: readonly string[] = [],
  author: string | null = null,
  env: NodeJS.ProcessEnv = {},
): Promise<Said> {
  const why = refused(file, copies);
  if (why !== null) return said(2, why);
  if (isPdf(file)) return pdfBring(file, copies, only, author, env);
  const p = pathsOf(file);
  const left = await edits(file);
  if (left.length > 0)
    return said(
      1,
      `Not brought: ${p.folder}/ holds edits no save took: ${left.join(", ")}. Run ao save first, or ao open --fresh to drop them; nothing was written.`,
    );
  const read = (path: string) => openPackage(new Uint8Array(readFileSync(path)), DEFAULT_LIMITS);
  const mine = read(p.file);
  if (!mine.ok) return said(2, `ao: ${p.name} does not open: ${mine.refusal.detail}`);
  const others: CopyFile[] = [];
  for (const c of copies) {
    const o = read(c);
    if (!o.ok) return said(2, `ao: ${c} does not open: ${o.refusal.detail}`);
    others.push({ name: basename(c), doc: o.doc });
  }
  const stamp = { author: author ?? readHost(p)?.author ?? AO_AUTHOR, date: dateNow() };
  const r = bringCopies(mine.doc, others, stamp, only);
  if (!r.ok)
    return said(
      1,
      bringReceipt(p.name, r.report, "refused"),
      `Nothing was written: the bring's own check found that ${r.why}.`,
    );
  if (r.doc === null) return said(0, bringReceipt(p.name, r.report, "nothing"));
  const failed = await written(file, savePackage(r.doc));
  if (failed !== null) return failed;
  const open = await aoOpen(file);
  if (open.exit !== 0) return open;
  const lines = open.text.split("\n");
  const at = lines.findIndex((l) => l.startsWith(`${p.folder}/ holds the document`));
  return said(0, bringReceipt(p.name, r.report, "written"), "", ...lines.slice(Math.max(at, 0)));
}
