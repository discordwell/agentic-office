// Which program draws a look of a Word file, a workbook or a deck: LibreOffice, the quick one, or the program a person
// here opens the file in, when --in office asks for it or there is no LibreOffice. That program draws the file as it
// opens there, tracked changes and comments marked, so what ao adjusts for LibreOffice's drawing is left as it is.
import { aoHost } from "@agentic-office/host/host";
import type { OfficeConverter } from "@agentic-office/contracts/render";
import { officeConverter } from "@agentic-office/service/render";
import type { Limit } from "./limit.ts";

export interface Drawer {
  readonly converter: OfficeConverter;
  /** The person's own program's name; null: LibreOffice. */
  readonly own: string | null;
  /** The answer's first lines, which program drew the pages; none where LibreOffice does and nothing else was asked. */
  readonly said: readonly string[];
  /** Lines near its end: that the person's own program is here too, where LibreOffice drew the pages unasked. */
  readonly also: readonly string[];
}

/** Why no person's own program draws a file where the host has nobody at the machine. */
export const NOBODY = "no person opens files at this machine";

/** The line a look's answer names the person's own program by. */
export const drawnBy = (program: string): string => `Drawn by ${program}, as the file opens there.`;

/** Whether LibreOffice draws the look after all: the program refused with `code`, as one that opens nothing now does. */
export const drawnAfterAll = (code: string, env: NodeJS.ProcessEnv, limit: Limit): boolean =>
  code === "unreachable" && aoHost().converter(env, limit) !== null;

/**
 * The drawer of the file at `path`, or why there is none. `inOffice`: the look asked for the person's own program;
 * `stuck`: why that program, asked once, opens nothing now.
 */
export function drawerOf(
  path: string,
  env: NodeJS.ProcessEnv,
  limit: Limit,
  inOffice: boolean,
  stuck?: string,
): Drawer | string {
  const transport = aoHost().converter(env, limit);
  const own = stuck?.replace(/\.$/u, "") ?? aoHost().program?.(path, env) ?? NOBODY;
  if (transport !== null && !inOffice) {
    const here =
      typeof own === "string"
        ? []
        : [`${own.name} is here: ao look "${path}" --in office draws the file as it opens there.`];
    return { converter: officeConverter(transport), own: null, said: [], also: here };
  }
  if (typeof own !== "string" && "converter" in own)
    return { converter: own.converter, own: own.name, said: [drawnBy(own.name)], also: [] };
  const why = typeof own === "string" ? own : `${own.name} draws PDFs alone`;
  if (transport !== null)
    return {
      converter: officeConverter(transport),
      own: null,
      said: [`${why}: LibreOffice drew this.`],
      also: [],
    };
  return `${aoHost().noConverter()}${inOffice ? `, and ${why}` : ""}`;
}
