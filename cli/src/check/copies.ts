// The documents a request may change, as they were when it came. The plugin's second form copies them before Claude
// works on it (plugin-check/hooks/start.sh, which says what stands where), and its Stop hook names those that differ
// when the turn ends: what ao check finds in one is said once. One the work made is held against the document it was
// made from, where that is plain, else read by itself. One that stands as ao left it was looked at by ao's own hand-over.
import { existsSync } from "node:fs";
import { extname, join } from "node:path";
import { z } from "zod";
import { versionAt } from "@agentic-office/host/door";
import { pathsOf, readJson, writeJson } from "@agentic-office/host/state";
import { isTold, type Finding } from "@agentic-office/service/ao/check";
import { asClosed } from "../kept-undo.ts";
import { limitOf, LIMIT_VAR } from "../limit.ts";
import { firstParts } from "./apart.ts";
import { AS_IT_CAME, copiesOf, copyIn, keptIn, linesIn } from "./copy-of.ts";
import { kindOf } from "./kinds.ts";
import { findingLines } from "./say.ts";

/** What the check may take of a turn's end, a document, in seconds, where AO_LIMIT_S sets nothing, and the documents looked at. */
const CHECK_S = 20;
const FILES = 8;
/** Documents looked at together: each is a process of its own. */
const TOGETHER = 4;
/** Documents that were there, whose own state a new one of their kind is weighed by. */
const USUAL = 3;

const SaidSchema = z.record(z.string(), z.strictObject({ version: z.string(), said: z.array(z.string()) }));

/** Whether a PDF is the print of an office file beside it, which is the one looked at. */
const isPrint = (file: string): boolean =>
  extname(file).toLowerCase() === ".pdf" && ["docx", "xlsx", "xlsm", "pptx"].some((e) => existsSync(file.replace(/pdf$/iu, e)));
/** Whether something else than ao wrote what stands there: ao says itself what its own saves left. */
const isOthers = (file: string): boolean => !existsSync(`${file}.ao`) && !isPrint(file) && !asClosed(pathsOf(file));

/** What one document is found to hold, and what it was held against, as a head names it; `old` null where nothing was. */
interface Looked {
  readonly found: readonly Finding[];
  readonly old: { readonly said: string; readonly path: string } | null;
}

async function lookedAt(file: string, kept: ReadonlyMap<string, string>, nameOf: (file: string) => string, env: NodeJS.ProcessEnv): Promise<Looked> {
  const findings = async (now: string, old: string | null): Promise<Finding[]> =>
    (await firstParts(now, old, Infinity, env, limitOf({ [LIMIT_VAR]: env[LIMIT_VAR] ?? String(CHECK_S) }))).flatMap((d) => d.found ?? []);
  const copy = await copyIn(kept, file, env);
  if (copy?.was === file) return { found: await findings(file, copy.path), old: { said: AS_IT_CAME, path: copy.path } };
  if (copy !== null) {
    const stands = existsSync(copy.was) && versionAt(copy.was) === versionAt(copy.path);
    return { found: await findings(file, copy.path), old: { said: nameOf(copy.was), path: stands ? copy.was : copy.path } };
  }
  const found = await findings(file, null);
  // What the documents of its kind that were there say of themselves is how this person's documents are.
  const like = [...kept].filter(([was]) => kindOf(was) === kindOf(file)).slice(0, USUAL);
  const usual = found.length === 0 ? [] : await Promise.all(like.map(([, at]) => findings(at, null)));
  const theirs = new Set(usual.flat().map((f) => f.key));
  return { found: found.filter((f) => !theirs.has(f.key)), old: null };
}

/** The documents of session `id`'s request that nobody has looked at as they are now, with what is due of each, as lines. */
export async function copiesDue(id: string, reply: string, nameOf: (file: string) => string, env: NodeJS.ProcessEnv): Promise<string[]> {
  const dir = copiesOf(id, env);
  if (dir === null) return [];
  const [record, left] = [join(dir, "said.json"), new Set(linesIn(join(dir, "left")))];
  const had = readJson(record, SaidSchema) ?? {};
  const files = linesIn(join(dir, "changed"))
    .filter((f) => existsSync(f) && kindOf(f) !== null && !left.has(f) && had[f]?.version !== versionAt(f) && isOthers(f))
    .slice(0, FILES);
  const kept = files.length === 0 ? new Map<string, string>() : keptIn(dir);
  const out: string[] = [];
  for (let i = 0; i < files.length; i += TOGETHER) {
    const looked = files.slice(i, i + TOGETHER).map(async (file): Promise<string[]> => {
      // A check that fails says nothing of the work, and is not tried again on the same bytes.
      const { found, old } = await lookedAt(file, kept, nameOf, env).catch((): Looked => ({ found: [], old: null }));
      const said = had[file]?.said ?? [];
      const fresh = found.filter((f) => !said.includes(f.key) && !isTold(f, reply));
      had[file] = { version: versionAt(file), said: [...new Set([...said, ...found.map((f) => f.key)])] };
      if (fresh.length === 0) return [];
      const isGone = fresh.some((f) => f.key.startsWith("gone "));
      return [
        old === null ? `${nameOf(file)}:` : `${nameOf(file)} against ${old.said}:`,
        ...findingLines(fresh),
        ...(old !== null && isGone ? [`The file as it was is ${old.path}.`] : []),
      ];
    });
    out.push(...(await Promise.all(looked)).flat());
  }
  if (files.length > 0) writeJson(record, had);
  return out;
}
