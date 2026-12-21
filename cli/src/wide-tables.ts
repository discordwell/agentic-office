// A Word table wider than its page's text, said by the save that leaves it so and by ao look: its width, the room the
// text has, how many of its columns fall off the page, and the widths that fit it, or its section's page turned to
// landscape. A save names those it made so, not one the file had. Look names the session's own, and any whose columns
// fall off the page; a file's own table that only stands out past the margin is as its author set it.
import {
  DEFAULT_LIMITS,
  openPackage,
  readDocument,
  wideTables,
  type TableFit,
  type WideTable,
} from "@agentic-office/service/core";
import type { LineAt } from "@agentic-office/contracts/folder";
import { widthsWord } from "@agentic-office/contracts/marks";
import type { BodyLine } from "./page-lines.ts";

/** The body's wide tables and how many tables it holds; none for bytes that do not open. */
function wideIn(bytes: Uint8Array | null): { readonly wide: WideTable[]; readonly tables: number } {
  const opened = bytes === null ? null : openPackage(bytes, DEFAULT_LIMITS);
  if (opened === null || !opened.ok) return { wide: [], tables: 0 };
  const wdoc = readDocument(opened.doc);
  const body = wdoc.stories.find((s) => s.scope === "body")?.blocks ?? [];
  return { wide: wideTables(wdoc), tables: body.filter((b) => b.k === "tbl").length };
}

const keyOf = (t: WideTable): string => `${t.width}/${t.fit.room}`;
/** The wide tables of `now` that `was` holds none of at their width and room. */
function madeWide(now: readonly WideTable[], was: readonly WideTable[]): Set<WideTable> {
  const left = was.map(keyOf);
  return new Set(
    now.filter((t) => {
      const at = left.indexOf(keyOf(t));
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
  const { fit, turned } = t;
  const holds = turned !== null && t.width <= turned.room;
  if (fit.whole)
    return `${setTo(fit)} fits it${holds ? `, or ${TURN} gives it ${pt(turned.room)}` : ""}`;
  if (turned !== null && (holds || turned.whole))
    return `its longest words need more room than the page has: ${TURN} gives it ${pt(turned.room)}${holds ? "" : `, with ${setTo(turned)}`}`;
  return `${setTo(turned ?? fit)}${turned === null ? "" : `, with ${TURN},`} fits it with its longest words broken: fewer columns or smaller words keep them whole`;
}

/** A wide table's note after the words that name it. */
function noteOf(t: WideTable): string {
  const runs =
    t.lost === 0
      ? `it runs ${pt(t.past)} past the right margin`
      : `its last ${t.lost === 1 ? "column runs" : `${t.lost} columns run`} off the page`;
  return `is ${pt(t.width)} wide where the page's text is ${pt(t.fit.room)}, so ${runs}: ${wayOf(t)}.`;
}

/** The table's ⟦table⟧ line's anchor, where the folder shows each table the body holds; else null. */
function anchorOf(lines: readonly BodyLine[], t: WideTable, tables: number): string | null {
  const shown = lines.filter((l) => l.table !== undefined);
  return shown.length === tables ? (shown[t.at]?.anchor ?? null) : null;
}

/** The receipt's lines for the tables the save from `was` to `now` left wider than their page's text. */
export function savedWide(
  was: Uint8Array,
  now: Uint8Array,
  lines: readonly BodyLine[],
  lineOf: (anchor: string) => LineAt | null,
): string[] {
  const { wide, tables } = wideIn(now);
  if (wide.length === 0) return [];
  const made = [...madeWide(wide, wideIn(was).wide)].map((t) => {
    const anchor = anchorOf(lines, t, tables);
    const at = anchor === null ? null : lineOf(anchor);
    const name = at === null ? `table ${t.at + 1} of the body` : `${at.file} line ${at.line}: the table`;
    return `- ${name} ${noteOf(t)}`;
  });
  return made.length === 0 ? [] : ["Wider than its page, as saved:", ...made];
}

/** The look's notes on the wide tables of `now`. `seed`: the file as the session first laid it out, null for none. */
export function lookWide(
  seed: Uint8Array | null,
  now: Uint8Array,
  lines: readonly BodyLine[],
): string[] {
  const { wide, tables } = wideIn(now);
  if (wide.length === 0) return [];
  const made = seed === null ? new Set<WideTable>() : madeWide(wide, wideIn(seed).wide);
  return wide
    .filter((t) => t.lost > 0 || made.has(t))
    .map((t) => {
      const anchor = anchorOf(lines, t, tables);
      return `${anchor === null ? `table ${t.at + 1}` : `table {${anchor}}`} ${noteOf(t)}`;
    });
}
