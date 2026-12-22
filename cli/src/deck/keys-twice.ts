// A key typed twice in one piece of a `pieces` block, which draws one label, one heading and one figure a piece. The key
// the piece starts with, typed again after another key, starts the next piece, whose dash was left out; any other is a
// line of the piece's text in bold, where it stands. The block was refused whole for it.
import { allPieces, parseSlide, type ItemNode } from "@agentic-office/service/ao/deck";
import type { Noted } from "./change.ts";
import { knownOf, type DeckBase } from "./folder.ts";

const ONCE: ReadonlySet<string> = new Set(["label", "heading", "stat"]);
const LINE = /^\s*([a-z]+): ?(.*)$/u;

/** The lines of `lines` read so, by index, each with what it is read as. */
function again(it: ItemNode, lines: readonly string[]): Map<number, string> {
  const out = new Map<number, string>();
  const gap = /^\s*/u.exec(lines[it.line - 1] ?? "")?.[0] ?? "";
  const starts = it.fields[0]?.key;
  let seen = new Set<string>();
  for (const f of it.fields) {
    const [, key, words = ""] = LINE.exec(lines[f.line - 1] ?? "") ?? [];
    if (!ONCE.has(f.key) || !seen.has(f.key) || key !== f.key || words.trim() === "") seen.add(f.key);
    else if (f.key === starts && seen.size > 1) {
      seen = new Set([f.key]);
      out.set(f.line - 1, `${gap}- ${f.key}: ${words}`);
    } else out.set(f.line - 1, `${gap}  text: ${words.includes("**") ? words : `**${words.trim()}**`}`);
  }
  return out;
}

export function keysTwice(base: DeckBase, files: ReadonlyMap<string, string>): { readonly files: ReadonlyMap<string, string>; readonly noted: readonly Noted[] } {
  const out = new Map(files);
  const noted: Noted[] = [];
  for (const [file, text] of files) {
    if (!file.startsWith("slides/") || text === base.files[file]) continue;
    const lines = text.split("\n");
    const items = allPieces(parseSlide(text, knownOf(base), base.layouts).pieces).flatMap((p) => p.items);
    const read = new Map(items.flatMap((it) => [...again(it, lines)]));
    if (read.size === 0) continue;
    out.set(file, lines.map((l, k) => read.get(k) ?? l).join("\n"));
    const [k, is = ""] = [...read][0] ?? [0];
    const more = read.size === 1 ? "" : `, and ${read.size - 1} more such line${read.size === 2 ? "" : "s"}`;
    noted.push({ at: { file, line: k + 1 }, note: `\`${(lines[k] ?? "").trim()}\` is read as \`${is.trim()}\`${more}: a piece takes one label, one heading and one stat, and each piece starts with \`- \`` });
  }
  return { files: out, noted };
}
