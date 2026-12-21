// styles.md's lines that are no style's line: the file's properties and the "Set by hand:" line have their own
// readers, and ao's help lines are its own, written anew by each layout, so taking one out asks nothing. Any other
// changed line (a table's, or a help line edited) is refused, not dropped, at the line it is on or, taken out, at the
// one that now stands where it was.
import type { FolderProblem } from "@agentic-office/contracts/folder";
import { isPropertiesLine } from "../render/properties.ts";
import { helpLead } from "../render/styles.ts";
import { BY_HAND } from "./by-hand.ts";
import { problem, readOnly } from "./problems.ts";
import type { Row } from "./styles.ts";

const STYLES = "styles.md";

const OTHER_LINE =
  "Only a style's line here takes a change. A table's style and look go on its ⟦table⟧ line in the body, as [Table Grid · kept on one page], and words' font, size and colour on their own line, as [words]{<font> N pt}.";

const read = (l: string): boolean =>
  l.trim() === "" || isPropertiesLine(l) || l.startsWith(BY_HAND);

/**
 * The lines of `text` no reader takes, each with its index there: neither its heading, a style's row, a read line nor
 * a help line whose start `kept` holds no line of.
 */
function others(
  text: string,
  rows: readonly Row[],
  kept: readonly string[],
): { l: string; k: number }[] {
  const lines = new Set(rows.map((r) => r.line));
  const leads = new Set(kept.map(helpLead));
  const gone = (l: string): boolean => helpLead(l) !== null && !leads.has(helpLead(l));
  return text
    .split("\n")
    .flatMap((l, k) => (k === 0 || lines.has(k + 1) || read(l) || gone(l) ? [] : [{ l, k }]));
}

/** Where line `k` of `a`, taken out, was in `b`: the line now holding the first line after it that `b` keeps. */
function placeOf(a: readonly string[], b: readonly string[], k: number): number {
  const kept = a.slice(k + 1).filter((l) => l.trim() !== "");
  const next = kept.map((l) => b.indexOf(l)).find((i) => i >= 0);
  const last = b.length - (b.at(-1) === "" ? 1 : 0);
  return next === undefined ? Math.max(last, 1) : next + 1;
}

/** The first line no reader takes that the agent changed, added or took out, refused with what goes where. */
export function otherLines(
  was: string,
  now: string,
  had: readonly Row[],
  rows: readonly Row[],
): FolderProblem[] {
  const [a0, b0] = [was.split("\n"), now.split("\n")];
  const [oa, ob] = [others(was, had, b0), others(now, rows, b0)];
  const at = ob.findIndex((o, k) => o.l !== oa[k]?.l);
  const k = at >= 0 ? at : ob.length < oa.length ? ob.length : -1;
  if (k < 0) return [];
  const a = oa[k];
  // Taken out: the agent's lines from here on are the base's from the next one.
  const out = ob.length < oa.length && ob.slice(k).every((o, j) => o.l === oa[k + j + 1]?.l);
  const b = out ? undefined : ob[k];
  const line = b !== undefined ? b.k + 1 : placeOf(a0, b0, a?.k ?? 0);
  return [problem(readOnly(OTHER_LINE), { file: STYLES, line }, b?.l ?? null, a?.l ?? null)];
}
