// The lists (.csv, .tsv) that a workbook's values may come from: those that lie beside it, and those that were given with
// the request.
import { existsSync, readdirSync, readFileSync, statSync } from "node:fs";
import { basename, join, resolve } from "node:path";
import type { Beside } from "@agentic-office/service/ao/found";
import { notesHere } from "./copy-of.ts";

const LIST = /\.[ct]sv$/iu;
/** Lists read, and the most bytes of one. */
const LISTS = 20;
const LIST_BYTES = 4_000_000;

/** The lists beside the workbook at `file`, and those of the folders that a session's request came with. */
export function givenLists(file: string | null, env: NodeJS.ProcessEnv): ReturnType<Beside["lists"]> {
  const folder = file === null ? null : resolve(file, "..");
  const beside = folder === null || !existsSync(folder) ? [] : readdirSync(folder, { withFileTypes: true }).flatMap((e) => (e.isFile() && LIST.test(e.name) ? [join(folder, e.name)] : []));
  return [...new Set([...beside, ...notesHere(env).filter((at) => LIST.test(at))])].filter((at) => statSync(at).size <= LIST_BYTES).slice(0, LISTS).map((at) => ({ name: basename(at), bytes: new Uint8Array(readFileSync(at)) }));
}

