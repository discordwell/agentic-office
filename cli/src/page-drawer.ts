// Which program lays out the pages a save speaks of. LibreOffice, but for the person's own program from the time a look
// of the same session asked it for the file and it drew it: there it is known to be there, allowed and answering. No
// save is the first to ask it, as that can start it, wake the display and have macOS ask the person at the screen. A
// save gives it less time than a look does, and goes back to LibreOffice for good once it does not answer.
import { existsSync, rmSync } from "node:fs";
import { join } from "node:path";
import { z } from "zod";
import type { OfficeConverter } from "@agentic-office/contracts/render";
import { aoHost } from "@agentic-office/host/host";
import { readJson, writeJson, type Paths } from "@agentic-office/host/state";
import { officeConverter } from "@agentic-office/service/render";
import type { Limit } from "./limit.ts";
import { sessionId } from "./sessions.ts";

export const LIBRE = "LibreOffice";

export interface PageDrawer {
  /** The program's name, as a line on its pages gives it. */
  readonly by: string;
  readonly converter: OfficeConverter;
  /** The milliseconds it has. */
  readonly ms: () => number;
}

/** A save waits this long for the person's own program. */
const OWN_MS = 20_000;

/** The session a look of which the person's own program drew the file for. */
const DrewSchema = z.strictObject({ session: z.nullable(z.string()) });
const pathOf = (p: Paths): string => join(p.state, "drawn-in-own.json");
/** The session of a command; null for one run by hand. */
export const sessionOf = (env: NodeJS.ProcessEnv): string | null => sessionId(env["CLAUDE_CODE_SESSION_ID"]);

/** Notes that the person's own program drew the file as a look asked, for the saves after it. */
export function ownDrew(p: Paths, env: NodeJS.ProcessEnv): void {
  if (existsSync(p.host)) writeJson(pathOf(p), { session: sessionOf(env) });
}

/** The saves after go back to LibreOffice. */
export const ownFailed = (p: Paths): void => rmSync(pathOf(p), { force: true });

/** The program the saves of this session have lay the file out; null where there is none. `libre`: LibreOffice alone. */
export function pageDrawer(p: Paths, env: NodeJS.ProcessEnv, limit: Limit, libre: boolean): PageDrawer | null {
  const drew = libre ? null : readJson(pathOf(p), DrewSchema);
  const own = drew !== null && drew.session === sessionOf(env) ? aoHost().program?.(p.file, env) : undefined;
  if (typeof own === "object" && "converter" in own)
    return { by: own.name, converter: own.converter, ms: () => Math.min(OWN_MS, limit.left()) };
  const transport = aoHost().converter(env, limit);
  return transport === null
    ? null
    : { by: LIBRE, converter: officeConverter(transport), ms: () => limit.left() };
}
