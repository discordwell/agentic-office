// ao's own folders, with its records of sessions, what ao undo goes back to and its unpacked parts. One may stand among
// an agent's scratch files, where AO_DATA, HOME or TMPDIR names a folder there: a close then names nothing in it as
// left, and takes nothing out of it.
import { existsSync, readdirSync, realpathSync, type Dirent } from "node:fs";
import { basename, join } from "node:path";
import { AO_MARK, aoFolders } from "../build/assets.ts";

/** The names of those that are ao's wherever they stand, as another command's HOME or TMPDIR may differ from this one's. */
const NAMED = /^(?:agentic-office(?:-\d+)?|ao-anchor(?:s|ed))$/u;

/** A path as the disk has it, past links and another case; none where nothing is there. */
function realOf(path: string): string[] {
  try {
    return [realpathSync.native(path)];
  } catch {
    return [];
  }
}

export type Own = (dir: string) => boolean;

/** Whether a folder, or a link to one, is ao's own. */
export function aosOwn(env: NodeJS.ProcessEnv = process.env): Own {
  const mine = new Set(aoFolders(env).flatMap(realOf));
  return (dir) => NAMED.test(basename(dir)) || existsSync(join(dir, AO_MARK)) || realOf(dir).some((d) => mine.has(d));
}

/** What a folder holds; none of one ao may not read. */
export function entriesOf(dir: string): Dirent[] {
  try {
    return readdirSync(dir, { withFileTypes: true });
  } catch {
    return [];
  }
}

/** Whether `dir` is ao's own, or one of ao's lies in it. */
export const holdsOwn = (dir: string, own: Own): boolean =>
  own(dir) || entriesOf(dir).some((e) => (e.isDirectory() ? holdsOwn(join(dir, e.name), own) : e.isSymbolicLink() && own(join(dir, e.name))));

/** The fewest paths that hold all of `dir` but what is ao's own. */
export function besidesOwn(dir: string, own: Own): string[] {
  if (own(dir)) return [];
  if (!holdsOwn(dir, own)) return [dir];
  return entriesOf(dir).flatMap((e) => (e.isDirectory() || e.isSymbolicLink() ? besidesOwn(join(dir, e.name), own) : [join(dir, e.name)]));
}
