// theme.md's colours lines: a theme colour changed there changes on every slide, piece, chart and table that draws it,
// as a change to PowerPoint's theme colours does; the rest of theme.md is read only.
import { change, q, type Change, type Problem } from "./change.ts";
import { isFlagLine } from "./line-says.ts";
import { pictureTyped } from "./picture-elsewhere.ts";

export interface ThemeColours {
  /** The master the theme's line names, when the deck has more than one theme. */
  readonly master: string | null;
  /** The colours line's number in theme.md, from 1. */
  readonly line: number;
  readonly colours: ReadonlyMap<string, string>;
}

const THEME = /^theme ".*?"(?: \(master "(.*)", \d+ slides?\))?: /u;
const COLOURS = /^colours: (.*)$/u;
const HEX = /^#?([0-9A-Fa-f]{6})$/u;

/** Each theme's colours line in theme.md, in order, with the master its theme line names. */
export function themesOf(text: string): ThemeColours[] {
  const out: ThemeColours[] = [];
  let master: string | null = null;
  text.split("\n").forEach((l, i) => {
    const t = THEME.exec(l);
    if (t !== null) master = t[1] ?? null;
    const c = COLOURS.exec(l);
    if (c === null) return;
    const colours = new Map(
      (c[1] ?? "").split(" · ").flatMap((pair) => {
        const [slot, value] = pair.trim().split(/\s+/u);
        return slot === undefined || value === undefined ? [] : [[slot, value] as const];
      }),
    );
    out.push({ master, line: i + 1, colours });
  });
  return out;
}

/** theme.md's lines other than its colours lines: a changed one is named, since a save does not read it. */
function otherLines(base: string, now: string, master: string, problems: Problem[]): void {
  const other = (t: string): string[] => t.split("\n").filter((l) => !COLOURS.test(l));
  const had = new Set(other(base));
  const lines = now.split("\n");
  const changed = (l: string): boolean => !COLOURS.test(l) && !isFlagLine(l) && !had.has(l);
  const picture = pictureTyped(lines, changed, master);
  if (picture !== null) problems.push({ at: { file: "theme.md", line: picture.line }, why: picture.why, back: true });
  const line = lines.findIndex((l, i) => changed(l) && !(picture?.lines.includes(i + 1) ?? false));
  if (line >= 0)
    problems.push({
      at: { file: "theme.md", line: line + 1 },
      why: "theme.md is read only but for each theme's colours line: change a theme's colour there, a piece's own colours on its line",
      back: true,
    });
}

/**
 * Each theme whose colours line changed: one op of its changed slots, each with the colour it holds now. `master`:
 * master.md as the folder laid it out, where a picture typed here goes.
 */
export function themeChanges(
  base: string,
  now: string | undefined,
  master: string,
  problems: Problem[],
): Change[] {
  if (now === undefined || now === base) return [];
  otherLines(base, now, master, problems);
  const was = themesOf(base);
  return themesOf(now).flatMap((t, i) => {
    const old = was[i];
    if (old === undefined) return [];
    const at = { file: "theme.md", line: t.line };
    const to: Record<string, string> = {};
    const expect: Record<string, string> = {};
    for (const [slot, value] of t.colours) {
      const before = old.colours.get(slot);
      if (before === undefined || value.toUpperCase() === before.toUpperCase()) continue;
      const hex = HEX.exec(value)?.[1];
      if (hex === undefined) {
        problems.push({ at, why: `${q(value)} is no colour for ${slot}: write six hex digits` });
        continue;
      }
      to[slot] = hex.toUpperCase();
      expect[slot] = before;
    }
    const slots = Object.keys(to);
    if (slots.length === 0) return [];
    const what = `theme colours ${slots.map((s) => `${s} ${expect[s] ?? ""} to ${to[s] ?? ""}`).join(", ")}`;
    const op = { theme: to, expect, ...(old.master === null ? {} : { master: old.master }) };
    return [change(at, what, "deck.style", op, [], null)];
  });
}
