// A body file's lines grouped by the block they show: a block's own line with its `more` lines, and the ↳ lines that
// hang on it. Levelling and the rewrite after a save ("A save applied") work on these raw texts, since a person's
// version and the agent's edits are compared line for line, not parsed twice.
import type { FolderFile } from "@agentic-office/contracts/folder";
import type { AnchorId, AnyTarget } from "@agentic-office/types";

export interface Group {
  /** null: a line with no anchor, which the agent wrote. */
  readonly anchor: AnchorId | null;
  /** The block's line and its `more` lines, as written. */
  readonly lines: readonly string[];
  /** The ↳ lines after it. */
  readonly attach: readonly string[];
  /** Its first line's number in the file, from 1. */
  readonly line: number;
}

/** A block's line: spaces or tabs before its anchor are no part of it (parse/line.ts). */
const ANCHORED = /^[ \t]*\{([0-9a-z]{6})\}(\+?)( |$)/u;
const ATTACH = /^\s+↳/u;

/** A folder holds Word documents only, so every target its results name is a block's anchor. */
export const wordAnchor = (t: AnyTarget): AnchorId => t as AnchorId;

export function anchorOf(line: string): AnchorId | null {
  const m = ANCHORED.exec(line);
  return m === null || m[2] === "+" ? null : ((m[1] ?? null) as AnchorId | null);
}

/** Each file's lines, cut once: a long table's cells each ask for the line they show on. */
const LINES = new WeakMap<FolderFile, readonly string[]>();

/** The anchor the line at `at` starts with, in these files. */
export function anchorAt(
  files: readonly FolderFile[],
  at: { readonly file: string; readonly line: number },
): AnchorId | null {
  const file = files.find((f) => f.path === at.file);
  if (file === undefined) return null;
  const lines = LINES.get(file) ?? file.text.split("\n");
  LINES.set(file, lines);
  return anchorOf(lines[at.line - 1] ?? "");
}

export function groupsOf(text: string): Group[] {
  const out: { anchor: AnchorId | null; lines: string[]; attach: string[]; line: number }[] = [];
  for (const [i, raw] of text.split("\n").entries()) {
    const line = raw.replace(/\r$/u, "");
    if (line.trim() === "") continue;
    const last = out.at(-1);
    const m = ANCHORED.exec(line);
    if (ATTACH.test(line) && last !== undefined) last.attach.push(line);
    else if (m !== null && m[2] === "+" && last !== undefined && last.anchor === m[1])
      last.lines.push(line);
    else
      out.push({
        anchor: m === null || m[2] === "+" ? null : (m[1] as AnchorId),
        lines: [line],
        attach: [],
        line: i + 1,
      });
  }
  return out;
}

/** A group's block lines as one text, trailing spaces taken off, since they are no change. */
export const groupText = (g: Group): string => g.lines.map((l) => l.replace(/ +$/u, "")).join("\n");

export const fileText = (groups: readonly Group[]): string =>
  groups.flatMap((g) => [...g.lines, ...g.attach].map((l) => `${l}\n`)).join("");

/** Each anchored group of a file, by its anchor; the first wins when an anchor is on two lines. */
export function byAnchor(groups: readonly Group[]): Map<AnchorId, Group> {
  const out = new Map<AnchorId, Group>();
  for (const g of groups) if (g.anchor !== null && !out.has(g.anchor)) out.set(g.anchor, g);
  return out;
}
