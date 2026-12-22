// What of an agent's scratch files ao knows as such: scripts and what running them leaves, pictures ao drew, copies of
// the document and unpacked ones. A close takes those away; any other file may be one a person wants (scratch.ts).
import { closeSync, existsSync, openSync, readSync } from "node:fs";
import { dirname, join } from "node:path";
import { keptVersions, versionAt } from "@agentic-office/host/door";
import type { Paths } from "@agentic-office/host/state";
import type { VersionId } from "@agentic-office/types";
import { aosOwn, entriesOf, type Own } from "./own-folder.ts";
import { drawnByAo } from "./picture-shows.ts";
import { drawnOut, stampOf } from "./scratch-drawn.ts";

/** Every file under `dir`, by its path there, a link as itself; none of a folder ao may not read, nor of ao's own. */
export function listed(dir: string, own: Own = aosOwn(), under = ""): string[] {
  const at = join(dir, under);
  if (own(at)) return [];
  return entriesOf(at).flatMap((e) => {
    const path = under === "" ? e.name : `${under}/${e.name}`;
    if (e.isDirectory()) return listed(dir, own, path);
    return e.isSymbolicLink() && own(join(dir, path)) ? [] : [path];
  });
}

export const SCRIPT: RegExp = /\.(?:[cm]?[jt]s|py|sh|bash|zsh|rb|pl|r|awk|sed|jq|bat|ps1)$/iu;
/** What a script's run, a tool's or an installer's leaves. */
export const LEFT_BY_RUNS: RegExp =
  /\.(?:pyc|log|err|out|diff|patch|tmp)$|(?:^|\/)(?:(?:__pycache__|node_modules|\.?venv)\/|\.~lock\.[^/]*#$|package(?:-lock)?\.json$)/iu;
/** The parts of an unpacked Word file, workbook or deck, from the folder it was unpacked in. */
const TYPES = "[Content_Types].xml";
const PART = /^(?:\[Content_Types\]\.xml$|(?:_rels|docProps|word|xl|ppt|customXml)\/)/u;

/** The first bytes of a file, enough to tell what it is. */
function startOf(path: string): string {
  const at = openSync(path, "r");
  try {
    const head = Buffer.alloc(4);
    return head.toString("latin1", 0, readSync(at, head, 0, head.length, 0));
  } finally {
    closeSync(at);
  }
}

/** Whether ao knows a file of `dir` as scratch, by its path in `files`, those the folder holds. */
export function knownAsScratch(p: Paths, dir: string, files: readonly string[]): (path: string) => boolean {
  const drawn = drawnOut(p);
  const unpacked = files.filter((f) => f === TYPES || f.endsWith(`/${TYPES}`)).map((f) => f.slice(0, -TYPES.length));
  let versions: ReadonlySet<VersionId> | null = null;
  const ofDocument = (path: string): boolean => {
    versions ??= new Set([...keptVersions(p), ...(existsSync(p.file) ? [versionAt(p.file)] : [])]);
    return versions.has(versionAt(path));
  };
  const byContent = (path: string): boolean => {
    try {
      if (drawn.get(path) === stampOf(path) || drawnByAo(path)) return true;
      const start = startOf(path);
      return start.startsWith("#!") || (/^(?:PK|%PDF)/u.test(start) && ofDocument(path));
    } catch {
      // A file ao may not read, or a link to nothing.
      return false;
    }
  };
  const known = (path: string): boolean => {
    // The folder and the pages of a document opened there go with the document.
    const document = /^(.+?)\.(?:ao|pages)\//u.exec(path)?.[1];
    if (document !== undefined) return !files.includes(document) || known(document);
    return (
      SCRIPT.test(path) ||
      LEFT_BY_RUNS.test(path) ||
      unpacked.some((at) => path.startsWith(at) && PART.test(path.slice(at.length))) ||
      byContent(join(dir, path))
    );
  };
  return known;
}
