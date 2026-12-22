// ao open on a legacy or OpenDocument file. Where a host's store holds the file, it opens as its OOXML twin beside
// it, which the host finds, or converts and saves; ao then opens the twin. On disk there is no twin, and the
// format's open says what ao lays out.
import { basename } from "node:path";
import { aoHost } from "@agentic-office/host/host";
import type { Limit } from "./limit.ts";
import { pathsOf } from "@agentic-office/host/state";
import { above } from "./open-print.ts";
import type { Said } from "./verbs.ts";

const CONVERTED = /\.(?:doc|xls|ppt|odt|ods|odp)$/iu;

/** The open of `file`'s twin, its first line naming both files; null when `file` has no twin to open. */
export async function twinOpen(
  file: string,
  limit: Limit,
  open: (twin: string) => Promise<Said>,
): Promise<Said | null> {
  if (!CONVERTED.test(file)) return null;
  const abs = pathsOf(file).file;
  await aoHost().ready([abs]);
  const twin = await aoHost().twin(abs, limit);
  if (twin === null) return null;
  if ("refused" in twin) return { exit: 1, text: twin.refused };
  const said = await open(twin.path);
  const [name, copy] = [basename(abs), basename(twin.path)];
  const line = twin.made
    ? `${name} opens as ${copy}, a copy converted and saved beside it now; ${name} is unchanged.`
    : `${name} opens as ${copy}, its copy beside it.`;
  return above([line], said);
}
