// Which program draws a look of a Word file, a workbook or a deck: LibreOffice, the quick one, or the program a person
// here opens the file in, when --in office asks for it or there is no LibreOffice. That program draws the file as it
// opens there, tracked changes and comments marked, so what ao adjusts for LibreOffice's drawing is left as it is.
import { existsSync, readFileSync } from "node:fs";
import { join } from "node:path";
import { aoHost } from "@agentic-office/host/host";
import { pathsOf, writeAtomic, type Paths } from "@agentic-office/host/state";
import type { OfficeConverter } from "@agentic-office/contracts/render";
import { sofficeOf } from "@agentic-office/host/soffice";
import { pdfiumEngine } from "@agentic-office/runtime/pdf";
import {
  officeConverter,
  screenConverter,
  wordConverter,
  type ConvertTransport,
  type TurnedPictures,
} from "@agentic-office/service/render";
import { keptConversions } from "./kept-conversions.ts";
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

/** The pictures of a file with a folder that were turned to screen colours, kept beside its state until ao close. */
function turnedOf(p: Paths): TurnedPictures | null {
  if (!existsSync(p.host)) return null;
  const at = (stamp: string): string => join(p.state, `screen-${stamp.replace(":", "-")}.png`);
  return {
    get: (stamp) => (existsSync(at(stamp)) ? new Uint8Array(readFileSync(at(stamp))) : null),
    put: (stamp, png) => writeAtomic(at(stamp), png),
  };
}

/** The document a LibreOffice draws, and the environment it is found by. */
interface DrawnFile {
  readonly p: Paths;
  readonly env: NodeJS.ProcessEnv;
}

/**
 * LibreOffice as it draws pages somebody sees: a picture in print colours reaches it in the screen colours its profile
 * gives it, and a Word file as a copy it draws as Word shows the file (render/word-copy.ts). Where `file` is given, the
 * pictures are turned once a session, and it answers from the conversions kept of it (kept-conversions.ts).
 */
export function libreOffice(transport: ConvertTransport, file: DrawnFile | null = null): OfficeConverter {
  const kept = file === null ? transport : keptConversions(transport, file.p, sofficeOf(file.env));
  return screenConverter(wordConverter(officeConverter(kept)), () => pdfiumEngine(), file === null ? null : turnedOf(file.p));
}

/** LibreOffice for one document; null: there is none. */
export function libreOf(p: Paths, env: NodeJS.ProcessEnv, limit: Limit): OfficeConverter | null {
  const transport = aoHost().converter(env, limit);
  return transport === null ? null : libreOffice(transport, { p, env });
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
  const converter = libreOf(pathsOf(path), env, limit);
  const own = stuck?.replace(/\.$/u, "") ?? aoHost().program?.(path, env) ?? NOBODY;
  if (converter !== null && !inOffice) {
    const here =
      typeof own === "string"
        ? []
        : [`${own.name} is here: ao look "${path}" --in office draws the file as it opens there.`];
    return { converter, own: null, said: [], also: here };
  }
  if (typeof own !== "string" && "converter" in own)
    return { converter: own.converter, own: own.name, said: [drawnBy(own.name)], also: [] };
  const why = typeof own === "string" ? own : `${own.name} draws PDFs alone`;
  if (converter !== null)
    return {
      converter,
      own: null,
      said: [`${why}: LibreOffice drew this.`],
      also: [],
    };
  return `${aoHost().noConverter()}${inOffice ? `, and ${why}` : ""}`;
}
