// Working files a request's work left beside the documents it changed, such as a script or what it read: named in the
// answer of a turn's end that something else holds, for no turn is held for them.
import { readdirSync, statSync } from "node:fs";
import { basename, dirname, join } from "node:path";
import { aosOwn } from "../own-folder.ts";
import { kindOf } from "./kinds.ts";

const NAMED = 5;

/** The line that names them; none where the reply names each. `since`: a file whose time is the request's. */
export function leftBeside(documents: readonly string[], since: string, reply: string): string[] {
  const from = statSync(since).mtimeMs;
  // Where a disk keeps no time of making, it reads as 0.
  const isNew = (path: string): boolean => statSync(path).birthtimeMs > from;
  const own = aosOwn();
  const files = [...new Set(documents.map((d) => dirname(d)))]
    .filter((d) => !own(d))
    .flatMap((d) => readdirSync(d, { withFileTypes: true }).filter((e) => e.isFile() && !/^[.~]/u.test(e.name) && kindOf(e.name) === null).map((e) => join(d, e.name)))
    .filter((path) => isNew(path) && !reply.includes(basename(path)))
    .map((path) => basename(path));
  if (files.length === 0) return [];
  const more = files.length - NAMED;
  return [`New beside ${documents.length === 1 ? "it" : "them"}, and not named in your reply: ${files.slice(0, NAMED).join(", ")}${more > 0 ? ` and ${more} more` : ""}. Take away what you made only for the work.`];
}
