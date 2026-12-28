// ao open of a workbook changed outside ao: each formula the change left with a stale result is worked out again, as
// a save works out those it reaches, and written to the file before the folder is laid out, so neither the folder
// nor the next save holds a stale result. The open names the formulas whose results changed.
import { readFileSync } from "node:fs";
import { valuesChanged } from "@agentic-office/service/ao/xlsx";
import { replaceParts, savePackage } from "@agentic-office/service/core";
import { staleWorkedOut } from "@agentic-office/service/core/calc";
import type { VersionId } from "@agentic-office/types";
import { DiskVersionDoor } from "@agentic-office/host/door";
import { aoHost } from "@agentic-office/host/host";
import type { Limit } from "../limit.ts";
import { aoPorts } from "../ports.ts";
import type { HostRecord, Paths } from "@agentic-office/host/state";
import { modelOf } from "@agentic-office/service/folder/xlsx";

/** The share of the call's time left that each of the two evaluations may take, so the layout after has the rest. */
const SHARE = 3;

/**
 * The line the open prints after the file changed on disk since version `base` was laid out: the formulas it worked
 * out again and wrote, or why it could not; null when none was stale, or when `base` is no longer kept.
 */
export async function workedOutAgain(
  p: Paths,
  host: HostRecord,
  base: VersionId,
  env: NodeJS.ProcessEnv,
  limit: Limit,
): Promise<string | null> {
  const door = new DiskVersionDoor(p, host.file, null);
  const disk = door.onDisk().version;
  const was = await door.read(host.file, base).catch(() => null);
  const now = modelOf(new Uint8Array(readFileSync(p.file)));
  const old = was === null ? "gone" : modelOf(was.bytes);
  if (typeof now === "string" || typeof old === "string") return null;
  const ports = aoPorts(env, null, limit);
  try {
    const calculator = ports.of("xlsx").calculator;
    const r = await staleWorkedOut(now, old, calculator, Math.floor(limit.left() / SHARE));
    if (r.notRun !== null)
      return `Formulas not worked out again, as the engine did not finish (${r.notRun}): a save works out those it reaches.`;
    if (r.written.length === 0) return null;
    const replaced = replaceParts(now.doc, r.edits);
    if (!replaced.ok) throw new Error(`${p.name}: ${replaced.refusal.detail}`);
    const bytes = savePackage(replaced.doc);
    const actor = aoHost().actor(host.author);
    const input = { file: host.file, baseVersion: disk, bytes, actor, provenance: null };
    await door.commitWrite({ ...input, via: "tool" });
    const after = modelOf(bytes);
    const changed = typeof after === "string" ? null : valuesChanged(now.model, after.model, []);
    return `Formulas worked out again and written to the file, since the change left their stored results stale: ${changed ?? `${r.written.length} formula cells`}.`;
  } finally {
    await ports.close();
  }
}
