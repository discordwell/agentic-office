// What somebody writes into a document while ao itself looks at it. A command that makes a document and has ao check or
// draw it goes on for seconds after it wrote, with the document open on the person's screen, and the plugin's hooks see
// a command's start and its end alone (plugin/hooks/during.sh). So ao keeps the document as it found it and as it is
// when the look is done, laid out as that hook does, for the turn's end (since-turn.ts, meanwhile.ts).
import { copyFileSync, existsSync, mkdirSync, readFileSync, statSync, utimesSync, writeFileSync } from "node:fs";
import { dirname, join, resolve } from "node:path";
import { ownCopies } from "./copy-of.ts";
import { kindOf } from "./kinds.ts";

/** The largest document kept, in bytes, and the changes of a turn, as the hooks have them. */
const MOST = 50 * 1024 * 1024;
const CHANGES = 9;

/** In a change's folder: ao saw it made while one command ran, whose times say nothing against it. */
const INSIDE = "inside";
export const isInside = (change: string): boolean => existsSync(join(change, INSIDE));

const holds = (path: string, bytes: Uint8Array): boolean => existsSync(path) && readFileSync(path).equals(bytes);

function keep(dir: string, file: string, found: Uint8Array): void {
  // What the person changes once more, with nothing written by the work between, is one change.
  const change = Array.from({ length: CHANGES }, (_, k) => join(dir, "typed", String(k + 1))).find((d) => !existsSync(d) || holds(join(d, "b", file), found));
  if (change === undefined) return;
  const [a, b] = [join(change, "a", file), join(change, "b", file)];
  for (const path of [a, b]) mkdirSync(dirname(path), { recursive: true });
  if (!existsSync(a)) writeFileSync(a, found);
  copyFileSync(file, b);
  const { atime, mtime } = statSync(file);
  utimesSync(b, atime, mtime);
  writeFileSync(join(change, INSIDE), "");
  writeFileSync(join(change, "changed"), `${file}\n`);
}

/** `look`'s answer; what was written to the document meanwhile, which ao writes nothing to, is kept. */
export async function watched<T>(named: string, env: NodeJS.ProcessEnv, look: () => Promise<T>): Promise<T> {
  const [file, dir] = [resolve(named), ownCopies(env)];
  if (dir === null || kindOf(file) === null || !existsSync(file) || statSync(file).size > MOST) return look();
  const [found, at] = [readFileSync(file), statSync(file).mtimeMs];
  try {
    return await look();
  } finally {
    if (existsSync(file) && statSync(file).mtimeMs !== at && !holds(file, found)) keep(dir, file, found);
  }
}
