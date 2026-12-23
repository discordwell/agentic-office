// A Word table wider than its page's text, said by the save that leaves it so and by ao look: its width, the room the
// text has, how many of its columns fall off the page, and the widths that fit it, or its section's page turned to
// landscape. A save names those it made so, not one the file had. Look names the session's own, and any whose columns
// fall off the page; a file's own table that only stands out past the margin is as its author set it. What stands of
// the session's own at the end of the work is handed over from the record of the file's faults.
import {
  brokenTables,
  DEFAULT_LIMITS,
  openPackage,
  readDocument,
  wideTables,
  type BrokenTable,
  type TableFit,
  type WideTable,
} from "@agentic-office/service/core";
import type { LineAt } from "@agentic-office/contracts/folder";
import { widthsWord } from "@agentic-office/contracts/marks";
import type { BodyLine } from "./page-lines.ts";
import type { StillFault } from "./still-faults.ts";

/** What the body's tables hold that a page shows wrong. */
export interface BodyTables {
  readonly wide: readonly WideTable[];
  /** Those with words a column breaks (narrow-columns.ts). */
  readonly broken: readonly BrokenTable[];
  /** How many tables the body holds. */
  readonly tables: number;
}

/** Read of the file's bytes; nothing for bytes that do not open. */
export function wideIn(bytes: Uint8Array | null): BodyTables {
  const opened = bytes === null ? null : openPackage(bytes, DEFAULT_LIMITS);
  if (opened === null || !opened.ok) return { wide: [], broken: [], tables: 0 };
  const wdoc = readDocument(opened.doc);
  const body = wdoc.stories.find((s) => s.scope === "body")?.blocks ?? [];
  return { wide: wideTables(wdoc), broken: brokenTables(wdoc), tables: body.filter((b) => b.k === "tbl").length };
}

/** The wide tables of `now` that `was` holds none of as wide: one wide before its page changed is as it was,
 *  and so is one whose width another program rounded. */
export function madeWide(now: readonly WideTable[], was: readonly WideTable[]): Set<WideTable> {
  const left = was.map((t) => t.width);
  return new Set(
    now.filter((t) => {
      const at = left.findIndex((w) => Math.abs(w - t.width) < 1);
      if (at >= 0) left.splice(at, 1);
      return at < 0;
    }),
  );
}

const pt = (points: number): string => `${Math.round(points)} pt`;
const setTo = (f: TableFit): string => `[${widthsWord([...f.widths])}] in place of its line's widths`;
const TURN = "landscape in place of portrait on its section's line";

/** What to write so the table fits: its columns fitted, or its section's page turned, as its longest words allow. */
function wayOf(t: WideTable): string {
  const { fit, turned, columns } = t;
  if (columns) return `${fit.whole ? `${setTo(fit)} fits it, or ` : ""}a section of its own in one column gives it room`;
  const holds = turned !== null && t.width <= turned.room;
  if (fit.whole)
    return `${setTo(fit)} fits it${holds ? `, or ${TURN} gives it ${pt(turned.room)}` : ""}`;
  if (turned !== null && (holds || turned.whole))
    return `its longest words need more room than the page has: ${TURN} gives it ${pt(turned.room)}${holds ? "" : `, with ${setTo(turned)}`}`;
  return `${setTo(turned ?? fit)}${turned === null ? "" : `, with ${TURN},`} fits it with its longest words broken: smaller words, or its columns in two tables, keep them whole`;
}

/** What a reader sees of a wide table, after the words that name it. */
export function wideSeen(t: WideTable): string {
  if (t.columns) return `is ${pt(t.width)} wide where the text's columns are ${pt(t.fit.room)}, so it runs ${pt(t.past)} past the one it stands in`;
  const runs =
    t.lost === 0
      ? `it runs ${pt(t.past)} past the right margin`
      : `its last ${t.lost === 1 ? "column runs" : `${t.lost} columns run`} off the page`;
  return `is ${pt(t.width)} wide where the page's text is ${pt(t.fit.room)}, so ${runs}`;
}
const noteOf = (t: WideTable): string => `${wideSeen(t)}: ${wayOf(t)}.`;

/** The ⟦table⟧ line's anchor of the body's table `at`, from 0, where the folder shows each table it holds; else null. */
export function tableAnchor(lines: readonly BodyLine[], at: number, tables: number): string | null {
  const shown = lines.filter((l) => l.table !== undefined);
  return shown.length === tables ? (shown[at]?.anchor ?? null) : null;
}

/** The receipt's lines for the tables of `now` that the save from `was` left wider than their page's text. */
export function savedWide(
  was: Uint8Array,
  now: BodyTables,
  lines: readonly BodyLine[],
  lineOf: (anchor: string) => LineAt | null,
): string[] {
  if (now.wide.length === 0) return [];
  const made = [...madeWide(now.wide, wideIn(was).wide)].map((t) => {
    const anchor = tableAnchor(lines, t.at, now.tables);
    const at = anchor === null ? null : lineOf(anchor);
    const name = at === null ? `table ${t.at + 1} of the body` : `${at.file} line ${at.line}: the table`;
    return `- ${name} ${noteOf(t)}`;
  });
  return made.length === 0 ? [] : ["Wider than its page, as saved:", ...made];
}

/** How far past the margin a table whose columns all stand on the page is a fault a person sees: 1 cm. */
export const FAR = 28;

/** The tables of `now` that the session left with columns off the page or far past the margin. `seed`: as lookWide. */
export function wideLeft(
  seed: Uint8Array | null,
  now: BodyTables,
  lines: readonly BodyLine[],
  lineOf: (anchor: string) => LineAt | null,
): StillFault[] {
  if (seed === null || !now.wide.some((t) => t.lost > 0 || t.past >= FAR)) return [];
  return [...madeWide(now.wide, wideIn(seed).wide)].flatMap((t): StillFault[] => {
    if (t.lost === 0 && t.past < FAR) return [];
    const anchor = tableAnchor(lines, t.at, now.tables);
    const at = anchor === null ? null : lineOf(anchor);
    return [
      {
        key: `wide ${anchor ?? t.at}`,
        at: at === null ? `table ${t.at + 1} of the body` : `${at.file} line ${at.line}, the table`,
        seen: `it ${wideSeen(t)}`,
        fix: wayOf(t),
        rank: t.lost > 0 ? 1 : 3,
        named: true,
        line: `the table ${noteOf(t)}`,
      },
    ];
  });
}

/** The look's notes on the wide tables of `now`. `seed`: the file as the session first laid it out, null for none. */
export function lookWide(
  seed: Uint8Array | null,
  now: BodyTables,
  lines: readonly BodyLine[],
): string[] {
  const { wide, tables } = now;
  if (wide.length === 0) return [];
  const made = seed === null ? new Set<WideTable>() : madeWide(wide, wideIn(seed).wide);
  return wide
    .filter((t) => t.lost > 0 || made.has(t))
    .map((t) => {
      const anchor = tableAnchor(lines, t.at, tables);
      return `${anchor === null ? `table ${t.at + 1}` : `table {${anchor}}`} ${noteOf(t)}`;
    });
}
