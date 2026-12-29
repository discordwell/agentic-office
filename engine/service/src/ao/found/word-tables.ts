// The tables of a Word file whose columns are set wrong, for a file whatever wrote it: one that runs off its page
// (wide-tables.ts), and words that a column is too narrow for, which Word breaks in two (narrow-columns.ts).
import { DEFAULT_LIMITS, openPackage, readDocument, textContent, type BrokenTable, type TableFit, type WideTable } from "../../core/index.ts";
import { cut } from "../check/index.ts";
import type { Fault } from "./fault.ts";
import { brokenSeen, madeBroken } from "./narrow-columns.ts";
import { FAR, madeWide, wideIn, wideSeen } from "./wide-tables.ts";

const pt = (points: number): string => `${Math.round(points)} pt`;
const set = ({ widths }: Pick<TableFit, "widths">): string => `Set its columns to ${widths.map((w) => Math.round(w)).join(", ")} pt`;

const brokenFix = ({ widths, needs, text }: BrokenTable): string =>
  widths !== null ? `${set({ widths })}, which keeps every word whole` : `Its longest words need ${pt(needs)} side by side and the page's text is ${pt(text)}: turn its page to landscape, or set its words smaller`;

function wideFix({ fit, turned, width, columns }: WideTable): string {
  if (columns) return `${fit.whole ? `${set(fit)}, which fits the column, or give` : "Give"} it a section of its own in one column`;
  if (fit.whole) return `${set(fit)}, which fits the page`;
  if (turned !== null && width <= turned.room) return "Turn its page to landscape";
  return `${turned === null ? set(fit) : `Turn its page to landscape and ${set(turned).replace(/^S/u, "s")}`}${turned?.whole === true ? "" : ", and its words smaller, to fit the page"}`;
}

/** Each table of the text by the words of its first row that has any. */
function namesIn(bytes: Uint8Array): string[] {
  const opened = openPackage(bytes, DEFAULT_LIMITS);
  const body = opened.ok ? readDocument(opened.doc).stories.find((s) => s.scope === "body") : undefined;
  const wordsAt = (at: number): string => (body === undefined ? "" : textContent(body.named.t, at).replace(/\s+/gu, " ").trim());
  const names = (body?.blocks ?? []).flatMap((b) => (b.k === "tbl" ? [b.rows.map((r) => r.cells.map((c) => wordsAt(c.at)).filter((w) => w !== "").join(" | ")).find((w) => w !== "") ?? ""] : []));
  return names.map((n, k) => (n === "" ? `table ${k + 1}` : `the table "${cut(n)}"`));
}

/** `was`: the file as it was, whose own are left out; null for none, where one that only stands out past the margin may be as its author set it. */
export function tableFaults(now: Uint8Array, was: Uint8Array | null): Fault[] {
  const [is, had] = [wideIn(now), wideIn(was)];
  const wide = [...madeWide(is.wide.filter((t) => t.lost > 0 || (was !== null && t.past >= FAR)), had.wide)];
  const broken = madeBroken(is, () => had);
  if (wide.length + broken.length === 0) return [];
  const names = namesIn(now);
  const on = (k: number, seen: string, fix: string): Fault => ({ at: names[k] ?? "", seen: `it${seen}`, fix, sign: `${names[k] ?? ""}${seen}`, place: `table ${k}` });
  return [...wide.map((t) => on(t.at, ` ${wideSeen(t)}`, wideFix(t))), ...broken.map((t) => on(t.at, `s ${brokenSeen(t)}`, brokenFix(t)))];
}
