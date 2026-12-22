// styles.md's lines that are no style's line: the file's properties have their own reader, and ao's own lines are
// written anew by each layout (own-lines.ts). Any other changed line is refused, not dropped, at the line it is on or,
// taken out, at the one that now stands where it was.
import { STYLE_LINES_ONLY, type FolderProblem } from "@agentic-office/contracts/folder";
import { isPropertiesLine, WORDS } from "../render/properties.ts";
import { ownLines, placeOf } from "./own-lines.ts";
import { problem, readOnly } from "./problems.ts";
import { EDITING_SAID } from "./properties.ts";
import type { Row } from "./styles.ts";

const STYLES = "styles.md";

/** The lines of `text` no reader takes, each with its index there: no heading, style's row, properties or own line. */
function others(
  text: string,
  rows: readonly Row[],
  own: ReadonlySet<number>,
): { l: string; k: number }[] {
  const lines = new Set(rows.map((r) => r.line - 1));
  const read = (l: string, k: number): boolean =>
    k === 0 || lines.has(k) || own.has(k) || l.trim() === "" || isPropertiesLine(l);
  return text.split("\n").flatMap((l, k) => (read(l, k) ? [] : [{ l, k }]));
}

/** The first line no reader takes that the agent changed, added or took out, refused with what goes where. */
export function otherLines(
  was: string,
  now: string,
  had: readonly Row[],
  rows: readonly Row[],
): FolderProblem[] {
  const oa = others(was, had, ownLines(was, was).at);
  const ob = others(now, rows, ownLines(was, now).at);
  const at = ob.findIndex((o, k) => o.l !== oa[k]?.l);
  const k = at >= 0 ? at : ob.length < oa.length ? ob.length : -1;
  if (k < 0) return [];
  const a = oa[k];
  // Taken out: the agent's lines from here on are the base's from the next one.
  const out = ob.length < oa.length && ob.slice(k).every((o, j) => o.l === oa[k + j + 1]?.l);
  const b = out ? undefined : ob[k];
  const line = b !== undefined ? b.k + 1 : placeOf(was.split("\n"), now.split("\n"), a?.k ?? 0);
  const said = b?.l.toLowerCase().includes(WORDS.editing) === true ? EDITING_SAID : STYLE_LINES_ONLY;
  return [problem(readOnly(said), { file: STYLES, line }, b?.l ?? null, a?.l ?? null)];
}
