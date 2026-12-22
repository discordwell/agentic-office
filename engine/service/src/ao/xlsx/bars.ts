// The bars of a sheet's lines. A bare ` | ` parts cells, in a row's line and in a cell's: `A2: Jan | 10 | 200` is three
// cells from A2 on. A bar that is a cell's own text is `\|`, or stands after a ' that keeps the text as typed, or in a
// formula's quoted text.
import { formulaPart } from "./text.ts";

/** A cell's or a range's address, `B6:` or `B6:B9:`, with a space or nothing after it. */
const ADDRESS = /^\s*([A-Za-z]{1,3}\d{1,7})(?::([A-Za-z]{1,3}\d{1,7}))?:(?= |$)/u;

/** Whether the bar at `k` parts cells: a space or an end on either side of it, or another cell's address after it. */
const parting = (s: string, k: number): boolean =>
  (/^\s?$/u.test(s[k - 1] ?? "") && /^\s?$/u.test(s[k + 1] ?? "")) || ADDRESS.test(s.slice(k + 1, k + 32));

/** The places of the bars that part a line's cells. */
function barsOf(s: string): number[] {
  const out: number[] = [];
  let [from, quoted, valued] = [0, false, false];
  for (let k = 0; k < s.length; k++) {
    if (s[k] === "\\") k++;
    else if (s[k] === "→" && !quoted) valued = true;
    else if (s[k] === '"' && !valued && s.slice(from, k).trimStart().startsWith("=")) quoted = !quoted;
    else if (s[k] === "|" && !quoted && parting(s, k)) {
      out.push(k);
      [from, valued] = [k + 1, false];
    }
  }
  return out;
}

/** A typed text's cells, where bars part it, a bar at its start and one at its end left off; null where none does. */
export function barParts(text: string): string[] | null {
  const s = text.trim();
  if (s.startsWith("'")) return null;
  const bars = barsOf(s);
  if (bars.length === 0) return null;
  const parts = [...bars, s.length].map((k, n) => s.slice(n === 0 ? 0 : (bars[n - 1] ?? 0) + 1, k).trim());
  return parts.slice(bars[0] === 0 ? 1 : 0, bars.at(-1) === s.length - 1 ? -1 : undefined);
}

/** Text with each bar that would part it escaped, as a cell's line shows it; a formula's own bars stand in quotes. */
export function barsShown(text: string): string {
  if (text.startsWith("'")) return text;
  const own = text.startsWith("=") ? formulaPart(text) : "";
  const s = text.slice(own.length);
  const bars = new Set(barsOf(s));
  return own + s.split("").map((ch, k) => (bars.has(k) ? "\\|" : ch)).join("");
}

/** The address a part starts with, and the text after it; null where it starts with none. */
export function partAddress(part: string): { readonly from: string; readonly to: string | null; readonly text: string } | null {
  const m = ADDRESS.exec(part);
  return m === null ? null : { from: (m[1] ?? "").toUpperCase(), to: m[2]?.toUpperCase() ?? null, text: part.slice(m[0].length).trim() };
}

/** A cell's text for a row's line, which parts at every bar with no \\ before it: each such bar escaped. */
export const barsKept = (text: string): string => text.replace(/\\[^]|\|/gu, (m) => (m === "|" ? "\\|" : m));
