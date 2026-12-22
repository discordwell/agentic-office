// After a save puts pages into a file: the lines that run in its pages' margins, given to the new pages and counted on
// on the others (core/pdf/running), in a version of the file of their own.
import { readFileSync } from "node:fs";
import { changePdfWords, type PdfWords } from "@agentic-office/service/session/pdf";
import { pageFile, runningSaid, type PageOrder } from "@agentic-office/service/ao/pdf";
import { planRunning, type RunPlan } from "@agentic-office/service/core/pdf/running";
import { DiskVersionDoor } from "@agentic-office/host/door";
import type { HostRecord, Paths } from "@agentic-office/host/state";
import type { Ports } from "../ports.ts";
import { committed, openingOf } from "./words-save.ts";

/** The running lines of a file whose pages are now as `order` lists them; `before`: how many it had. */
export async function saveRunning(
  p: Paths,
  host: HostRecord,
  order: PageOrder,
  before: number,
  ports: Ports,
  env: NodeJS.ProcessEnv,
): Promise<{ readonly written: boolean; readonly lines: readonly string[] }> {
  if (order.list.every((l) => l.own !== null)) return { written: false, lines: [] };
  const version = new DiskVersionDoor(p, host.file, null).onDisk().version;
  let said: Pick<RunPlan, "keeps" | "stale" | "missing"> = { keeps: [], stale: [], missing: [] };
  const r: PdfWords = await changePdfWords(
    { bytes: new Uint8Array(readFileSync(p.file)), version },
    (model) => {
      const plan = planRunning(model, order.list, before);
      said = plan;
      return { changed: [], fresh: [], running: plan.pages };
    },
    openingOf(p, ports, env),
  );
  if (r.k === "failed" || r.k === "refused")
    return { written: false, lines: [`The header and footer lines of the pages are as they were: ${r.k === "failed" ? r.why : "the file's rights forbid a change of its text"}.`] };
  const written = r.k === "written" && (await committed(p, host, r));
  return { written, lines: runningSaid(r.run, said, (page) => pageFile(page, order.list.length)) };
}
