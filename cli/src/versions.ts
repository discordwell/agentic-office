// New bytes of a Word file written beside the core's save as the folder's next version, with an undo record so that
// ao undo takes them back: a bring's merge (bring.ts), or a save that made comments their changes (verbs.ts).
import { aoHost } from "@agentic-office/host/host";
import { openTurn } from "@agentic-office/host/session";
import { pathsOf, readHost, readUndos, writeUndos } from "@agentic-office/host/state";
import type { Said } from "./verbs.ts";

/** Null once written; else why not. `not`: the refusal's first words. The file's folder must be laid out. */
export async function versionWritten(
  file: string,
  bytes: Uint8Array,
  not: string,
): Promise<Said | null> {
  const p = pathsOf(file);
  const host = readHost(p);
  if (host === null) return { exit: 2, text: `ao: no folder for ${p.name}` };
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
    return {
      exit: 1,
      text: `${not}: ${p.name} changed on disk while ao read it, and nothing was written.`,
    };
  writeUndos(p, [...readUndos(p), { before, after: w.committed }]);
  return null;
}
