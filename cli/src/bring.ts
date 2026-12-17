// ao bring: the tracked changes and comments of other copies of a Word file brought into it, each under its own
// author and date with the extent its copy gives it (core/bring), checked before anything is written. Refused while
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
import { aoHost } from "@agentic-office/host/host";
import { openTurn, unsaved } from "@agentic-office/host/session";
import { pathsOf, readHost, readUndos, writeUndos } from "@agentic-office/host/state";
import { filesUnder } from "@agentic-office/host/store";
import { aoOpen, type Said } from "./verbs.ts";

const said = (exit: Said["exit"], ...lines: string[]): Said => ({ exit, text: lines.join("\n") });

/** Why the call cannot run, or null. */
function refused(file: string, copies: readonly string[]): string | null {
  const p = pathsOf(file);
  if (!existsSync(p.file)) return `ao: no file ${p.file}`;
  if (!/\.docx$/iu.test(p.name))
    return `ao bring: it brings changes into a Word file (.docx), and ${p.name} is not one`;
  for (const c of copies) {
    if (!existsSync(c)) return `ao: no file ${c}`;
    if (!/\.docx$/iu.test(c))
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
  const out = await unsaved(t);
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
  const host = readHost(p);
  if (host === null) return said(2, `ao: no folder for ${p.name}`);
  const t = await openTurn(p, host);
  t.door.release();
  const before = t.door.onDisk().version;
  await t.close();
  const w = await t.door.commitWrite({
    file: t.file,
    baseVersion: before,
    bytes,
    via: "tool",
    actor: aoHost().actor(host.author),
    provenance: null,
  });
  if ("staleBase" in w)
    return said(
      1,
      `Not brought: ${p.name} changed on disk while ao read it, and nothing was written.`,
    );
  writeUndos(p, [...readUndos(p), { before, after: w.committed }]);
  return null;
}

export async function aoBring(file: string, copies: readonly string[]): Promise<Said> {
  const why = refused(file, copies);
  if (why !== null) return said(2, why);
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
  const r = bringCopies(mine.doc, others);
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
