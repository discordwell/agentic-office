// What a deck's open prints, and the agent's lines a new layout keeps. Open prints the guide, deck.md and theme.md,
// then each slide file in order while they fit in one answer (open-print.ts), then lists the rest, so one read is the
// whole start of most decks. A save's layout keeps each line it did not write as the agent wrote it.
import { readFileSync } from "node:fs";
import { join } from "node:path";
import type { Paths } from "@agentic-office/host/state";
import { blockHeads } from "@agentic-office/service/ao/deck";
import { numbered, openedSaid, size, within, type Shown } from "../open-print.ts";
import type { Said } from "../verbs.ts";
import { workingLine } from "../working.ts";
import type { At, Change } from "./change.ts";
import { knownOf, type DeckBase, type Layout } from "./folder.ts";
import { blockAt, keyedBack } from "./kept-key.ts";
import { keptPieceLine } from "./kept-line.ts";
import { isMasterRemove } from "./diff-master.ts";
import { withMasterLines } from "./held-master.ts";
import { mastersNamed } from "./master-named.ts";
import { MASTER_MD } from "./master-text.ts";
import { deckSums } from "./left-untrue.ts";
import { movedAnchors } from "./moved.ts";
import { takesWords } from "./placeholder-form.ts";
import type { Sent } from "./send.ts";

/** The title a slide file's deck.md line gives it. */
function titled(deck: string, path: string): string {
  const line = deck.split("\n").find((l) => l.startsWith(`${path} · `));
  return line === undefined ? path : line;
}

/** deck.md, theme.md and each slide's file in order while they fit in `room`, then the names of the other slide files. */
function shownIn(p: Paths, layout: Layout, room: number): Shown {
  const text = (path: string): string => readFileSync(join(p.folder, path), "utf8");
  const deck = text("deck.md");
  const head = [
    "deck.md:",
    ...numbered(deck),
    "",
    "theme.md:",
    ...numbered(text("theme.md")),
    ...mastersNamed(layout.masters),
  ];
  const slides = [...layout.files.keys()].filter((path) => path.startsWith("slides/"));
  const tailOf = (rest: readonly string[]): string[] =>
    rest.length === 0
      ? []
      : [
          "",
          `The other ${rest.length} slide files, to read when you need them:`,
          ...rest.map((path) => `  ${titled(deck, path)}`),
        ];
  const body: string[] = [];
  let shown = 0;
  for (const path of slides) {
    const part = ["", `${path}:`, ...numbered(text(path))];
    if (size([...head, ...body, ...part, ...tailOf(slides.slice(shown + 1))]) > room) break;
    body.push(...part);
    shown++;
  }
  const rest = slides.slice(shown);
  const then =
    rest.length === 0
      ? "deck.md, theme.md and every slide's file"
      : shown === 0
        ? "deck.md and theme.md"
        : `deck.md, theme.md and the files of slides 1 to ${shown}`;
  const lines = [...head, ...body, ...tailOf(rest)];
  return { then: `, then ${then}`, lines: within(lines, room, p.folder, ["deck.md", "theme.md", ...slides]) };
}

export const deckOpened = (p: Paths, layout: Layout, ...first: readonly string[]): Said =>
  openedSaid({
    kind: "pptx",
    name: p.name,
    folder: p.folder,
    first,
    holds: `${p.folder}/ holds the deck as text.`,
    working: workingLine(p),
    guide: readFileSync(join(p.folder, "README.md"), "utf8").trimEnd(),
    text: (room) => shownIn(p, layout, room),
    last: deckSums(layout.base),
  });

/**
 * A new slide's run of lines re-formed for the slide its add made, as the parser read it (new-lines.ts underBlocks): a
 * placeholder's line that starts a block (`content: pieces · row`) is that block's line, but one of words alone
 * (`subtitle: pieces`), which stays as written; a line written at the left edge that starts no block (`heads`, by
 * number), and every line after it up to one that does, goes one level in. `first`: the run's first line's number.
 */
function asMade(run: readonly string[], first: number, heads: ReadonlySet<number>): string[] {
  let under = false;
  return run.map((l, i) => {
    const left = /^\S/u.test(l);
    if (i === 0 || heads.has(first + i)) {
      under = false;
      const [, name = "", form] = /^([A-Za-z][\w ]*): ((?:pieces|chart|drawing)\b.*)$/u.exec(l) ?? [];
      return form === undefined || takesWords(name) ? l : form;
    }
    under ||= left;
    return under && l !== "" ? `  ${l}` : l;
  });
}

/** A setting line of deck.md or theme.md: a property, the slide size, the footer, or a theme's colours. */
const SETTING = /^(title|author|language|slide size|footer|slide numbers|colours):/u;

/**
 * deck.md or theme.md laid out fresh, with each setting line of the agent's that was not written in place of the fresh
 * line of the same number and key; the rest of the fresh file stays, so its slide list names the files as they are.
 */
function withSettings(fresh: string, mine: string, lines: readonly number[]): string {
  const out = fresh.split("\n");
  const agent = mine.split("\n");
  for (const n of lines) {
    const key = SETTING.exec(agent[n - 1] ?? "")?.[1];
    if (key !== undefined && SETTING.exec(out[n - 1] ?? "")?.[1] === key)
      out[n - 1] = agent[n - 1] ?? "";
  }
  return out.join("\n");
}

/**
 * The text of a fresh file with the agent's lines that were not written put back: an anchored line in place of the
 * fresh line with its anchor (a piece's line laid onto it, kept-line.ts, against `base`, the file the folder showed),
 * any other after the fresh line holding the anchor nearest above it in the agent's file, a run of lines in their
 * order; an anchored line the agent wrote under another piece (`moved`) goes there too, out of the fresh line's place.
 * With `made`, the lines that start its blocks, the agent's file was a new slide's, whose lines hold no anchor
 * but a new piece's the save made: a run in the block of such a piece, or under a placeholder the slide's add filled,
 * goes with that piece; the others after the slide's pieces, before its notes, in the form of the slide its add made.
 */
function withKept(
  fresh: string,
  mine: string,
  lines: readonly number[],
  base: string,
  made: ReadonlySet<number> | null,
  moved: ReadonlySet<string>,
): string {
  const out = fresh.replace(/\n$/u, "").split("\n");
  const agent = mine.split("\n");
  const shown = base.split("\n");
  const runs: { first: number; lines: string[] }[] = [];
  for (const n of [...new Set(lines)].sort((a, b) => a - b)) {
    const l = agent[n - 1];
    if (l === undefined) continue;
    const last = runs.at(-1);
    if (last !== undefined && last.first + last.lines.length === n) last.lines.push(l);
    else runs.push({ first: n, lines: [l] });
  }
  const anchored = made === null ? agent : placesAnchored(out, agent);
  for (const run of runs) {
    if (made !== null && !withPiece(out, agent, anchored, run.first, made)) {
      const notes = out.findIndex((x) => /^notes\b/u.test(x));
      out.splice(notes < 0 ? out.length : notes, 0, ...asMade(run.lines, run.first, made));
      continue;
    }
    let after = -1;
    for (const [i, l] of run.lines.entries()) {
      // A new slide's line typed at the left edge under its piece's goes under it, as it was read.
      const under = made !== null && !made.has(run.first + i) && /^\S/u.test(l) ? `  ${l}` : l;
      after = placeKept(out, anchored, shown, run.first + i, under, after, moved);
    }
  }
  return `${out.join("\n")}\n`;
}

/**
 * The anchors a line names: a table row's, each of its cells'; the notes line's, its notes'; any other line's, the one
 * it starts with.
 */
function anchorsOf(l: string): string[] {
  if (l.trimStart().startsWith("|"))
    return [...l.matchAll(/\| \{([a-z0-9]+)\}/gu)].map((m) => m[1] ?? "");
  const own = /^(?:\s*#?\s*|notes )\{([a-z0-9]+)\}/u.exec(l)?.[1];
  return own === undefined ? [] : [own];
}

const shares = (anchors: readonly string[], l: string): boolean =>
  anchorsOf(l).some((x) => anchors.includes(x));

/** The index of the line that heads agent's line n's block: the last of `heads`, which start one, at or above it. */
const headAt = (agent: readonly string[], n: number, heads: ReadonlySet<number>): number =>
  agent.findLastIndex((_, k) => k < n && heads.has(k + 1));

/**
 * A new slide's file with each placeholder's line (`content: chart column`) given the anchor of the placeholder the
 * slide's add filled, as the new layout names it.
 */
function placesAnchored(out: readonly string[], agent: readonly string[]): string[] {
  return agent.map((l) => {
    const name = /^([A-Za-z][\w ]*):(?: |$)/u.exec(l)?.[1];
    const line = new RegExp(`^\\{[a-z0-9]+\\} ${name ?? ""}(?: · |:|$)`, "u");
    const a = name === undefined ? [] : anchorsOf(out.find((x) => line.test(x)) ?? "");
    return a.length === 0 ? l : `{${a[0] ?? ""}} ${l}`;
  });
}

/**
 * Whether agent's line n, on a new slide's file, goes with the piece the new layout holds of its block: a new piece
 * the save made, whose line carries its anchor (new-piece.ts), or, for a line under it, a placeholder the slide's add
 * filled. A placeholder's own line not written goes as a new piece's, in the form of the slide its add made.
 */
function withPiece(
  out: readonly string[],
  agent: readonly string[],
  anchored: readonly string[],
  n: number,
  heads: ReadonlySet<number>,
): boolean {
  const k = headAt(agent, n, heads);
  const a = k < 0 ? [] : anchorsOf(anchored[k] ?? "");
  if (a.length === 0 || !out.some((x) => shares(a, x))) return false;
  return k < n - 1 || anchorsOf(agent[k] ?? "").length > 0;
}

/** Where a line at `depth` put back under line `k` goes: after its block, or above the line of it that holds `below`. */
function endUnder(out: readonly string[], k: number, depth: number, below: readonly string[]): number {
  const of = (i: number): number => (out[i] ?? "").search(/\S|$/u);
  // A line out from the one above it (a new piece's after a table's row) goes after that line's whole block.
  const floor = Math.min(of(k), depth);
  let end = k + 1;
  while (end < out.length && of(end) > floor) end++;
  // One typed above the block's first line with an anchor, a card before a row's first, stays above that line.
  const first = depth > of(k) ? out.findIndex((y, i) => i > k && i < end && shares(below, y)) : -1;
  return first < 0 ? end : first;
}

/**
 * Agent's line n put back: in place of the fresh line with its anchor (-1), laid onto it against the line `shown` holds
 * with that anchor, a row's in place of the row that shares a cell's; a line that sets one thing of the piece above it
 * in place of the fresh line that sets it (kept-key.ts); else just after `after`, where the line above it in its run went, else after
 * the fresh line holding the anchor nearest above it and the lines under that, or the lines of its block where the line
 * is further out (a new piece's line after a table's rows and `alt:`); where it went. A line moved under
 * another piece takes the place it was written in, its fresh line taken out.
 */
function placeKept(
  out: string[],
  agent: readonly string[],
  shown: readonly string[],
  n: number,
  l: string,
  last: number,
  moved: ReadonlySet<string>,
): number {
  const a = anchorsOf(l);
  const fresh = a.length === 0 ? -1 : out.findIndex((x) => shares(a, x));
  const away = fresh >= 0 && a.some((x) => moved.has(x));
  if (away) out.splice(fresh, 1);
  const at = away ? -1 : fresh;
  const after = away && last > fresh ? last - 1 : last;
  const depth = (s: string): number => s.length - s.trimStart().length;
  // A piece's line that a paragraph's anchor heads goes above the block that holds the paragraph, which keeps its lines.
  if (at >= 0 && depth(l) === 0 && depth(out[at] ?? "") > 0) {
    const head = out.findLastIndex((x, i) => i < at && x.trim() !== "" && depth(x) === 0);
    const k = head < 0 ? at : head;
    out.splice(k, 0, l);
    return k;
  }
  if (at >= 0) {
    const was = shown.find((x) => anchorsOf(x)[0] === a[0]);
    out[at] = keptPieceLine(was, l, out[at] ?? "");
    return -1;
  }
  const above = agent
    .slice(0, n - 1)
    .reverse()
    .map(anchorsOf)
    .find((xs) => xs.length > 0 && out.some((y) => shares(xs, y)));
  const k = above === undefined ? 0 : out.findIndex((y) => shares(above, y));
  const below = agent.slice(n).map(anchorsOf).find((xs) => xs.length > 0 && out.some((y) => shares(xs, y)));
  const end = above === undefined ? k + 1 : endUnder(out, k, depth(l), below ?? []);
  const keyed = above === undefined ? null : keyedBack(out, blockAt(out, k, depth(l)), agent, n, l);
  if (keyed !== null) return keyed;
  if (after >= 0) {
    out.splice(after + 1, 0, l);
    return after + 1;
  }
  out.splice(end, 0, l);
  return end;
}

/** The lines of each agent's file that a save named as not written, with the lines of the block each came from. */
function keptLinesOf(ats: readonly At[]): Map<string, number[]> {
  const out = new Map<string, number[]>();
  for (const at of ats) {
    if (at.line === null) continue;
    out.set(at.file, [...(out.get(at.file) ?? []), at.line, ...(at.lines ?? [])]);
  }
  return out;
}

/**
 * A refused change whose line the agent wrote, which the new layout keeps; a refused deletion's line is the base's, and
 * a copy's paragraph goes onto the copy's own line for it (copy-lines.ts).
 */
const keepsLine = (c: Change): boolean =>
  c.copied === undefined &&
  c.tool !== "doc.delete" &&
  !isMasterRemove(c) &&
  c.op.remove !== true &&
  !["delete", "deleteRow", "deleteColumn"].some((k) => k in c.op);

/**
 * A new slide's file the save kept but made no slide of, named again when the save numbered the slides' files again:
 * the number of the file of the slide it followed, then the rest of its own name, so it still sorts right after that
 * slide. A name that would not sort there, or that a file of the layout has, is left as it was.
 */
function inPlace(
  file: string,
  now: ReadonlyMap<string, string>,
  laidOf: (f: string) => string | undefined,
  layout: Layout,
): string {
  const mine = [...now.keys()].filter((f) => f.startsWith("slides/")).sort();
  const prev = mine
    .slice(0, mine.indexOf(file))
    .reverse()
    .map(laidOf)
    .find((f) => f !== undefined);
  if (prev === undefined) return file;
  const laid = [...layout.files.keys()].filter((f) => f.startsWith("slides/")).sort();
  const next = laid[laid.indexOf(prev) + 1];
  const fits = (f: string): boolean =>
    f > prev && (next === undefined || f < next) && !laid.includes(f);
  if (fits(file)) return file;
  const rest = /^slides\/\d*(.*)$/u.exec(file)?.[1] ?? "";
  const name = `slides/${/^slides\/(\d*)/u.exec(prev)?.[1] ?? ""}${/^[a-z]/iu.test(rest) ? "" : "a"}${rest}`;
  return fits(name) ? name : file;
}

/** The slide a file's head line names, by anchor. */
const headIn = (text: string): string | undefined => /^#\s*\{([a-z0-9]+)\}/u.exec(text)?.[1];

/**
 * The agent's files a save keeps lines of, laid onto the new layout's file of the same slide; `moved`, a new slide's
 * file named again (inPlace), by the name the agent gave it. A file of `whole`, refused whole, and a slide's file
 * written anew for a new slide the save did not add, stay as the agent wrote them.
 */
export function keptFiles(
  now: ReadonlyMap<string, string>,
  base: DeckBase,
  layout: Layout,
  sent: Sent,
  problemAts: readonly Change["at"][],
  whole: ReadonlyMap<string, string> = new Map(),
): { files: Map<string, string>; moved: Map<string, string> } {
  const ats = [
    ...sent.refused.filter((r) => keepsLine(r.change)).map((r) => r.change.at),
    ...problemAts,
  ];
  const out = new Map<string, string>();
  const moved = new Map<string, string>();
  const fileOfSlide = new Map(layout.base.slides.map((s) => [s.anchor, s.file] as const));
  const laidOf = (f: string): string | undefined =>
    fileOfSlide.get(sent.made.get(f) ?? headIn(now.get(f) ?? "") ?? "");
  for (const [file, lines] of keptLinesOf(ats)) {
    const mine = now.get(file);
    if (mine === undefined) continue;
    // deck.md and theme.md are laid out again whole, so the slide list names the files as they are now; a setting line
    // not written stays as the agent wrote it.
    if (file === "deck.md" || file === "theme.md") {
      const fresh = layout.files.get(file)?.text;
      if (fresh !== undefined) out.set(file, withSettings(fresh, mine, lines));
      continue;
    }
    if (file === MASTER_MD) {
      const fresh = layout.files.get(file)?.text;
      if (fresh !== undefined) out.set(file, withMasterLines(fresh, mine, lines));
      continue;
    }
    // A slide's file written anew was a new slide's: its lines go to the slide the add made.
    const made = sent.made.get(file);
    const was = made === undefined ? base.slides.find((s) => s.file === file)?.anchor : undefined;
    const head = headIn(mine);
    if (made === undefined && was !== undefined && fileOfSlide.get(head ?? "") === undefined) {
      out.set(fileOfSlide.get(was) ?? file, mine);
      continue;
    }
    const anchor = was ?? made ?? head;
    const to = anchor === undefined ? undefined : fileOfSlide.get(anchor);
    const fresh = out.get(to ?? "") ?? layout.files.get(to ?? "")?.text ?? "";
    if (to === undefined) {
      const name = base.files[file] === undefined ? inPlace(file, now, laidOf, layout) : file;
      if (name !== file) moved.set(file, name);
      out.set(name, mine);
    } else
      out.set(
        to,
        withKept(
          fresh,
          mine,
          lines,
          base.files[file] ?? "",
          made === undefined ? null : blockHeads(mine, base.layouts),
          movedAnchors(mine, base.files[file] ?? "", knownOf(base)),
        ),
      );
  }
  for (const [file, text] of whole) out.set(laidOf(file) ?? file, text);
  return { files: out, moved };
}
