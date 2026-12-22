// A deleted block's object, such as a note mark, that a line the save refused now holds: the deletion waits with that
// line, so a save never deletes the object while the line that would keep it is not written.
import type { FolderLine } from "@agentic-office/contracts/folder";
import { atomText } from "@agentic-office/contracts/marks";
import type { AnchorId } from "@agentic-office/types";
import { NOTES_FILE } from "../parse/file.ts";
import type { BaseView } from "./base.ts";
import type { Collect } from "./collect.ts";
import { problem } from "./problems.ts";
import type { Seq } from "./seq.ts";

const atomsOf = (l: FolderLine): string[] =>
  l.kind === "block" ? l.text.flatMap((t) => (t.t === "atom" ? [t.token] : [])) : [];

export function holdSources(
  view: BaseView,
  now: ReadonlyMap<string, readonly FolderLine[]>,
  seqs: readonly Seq[],
  out: Collect,
): void {
  const lines = [...now.values()].flat();
  // A line typed with no anchor and read as its block's keeps that block too.
  const read = seqs.flatMap((q) => q.entries.flatMap((e) => (e.base === null ? [] : [e.base.anchor])));
  const typed = lines.flatMap((l) => (l.kind === "attach" || l.anchor === "new" ? [] : [l.anchor]));
  const kept = new Set([...typed, ...read]);
  const source = new Map<string, AnchorId>();
  // A note's own line goes with its mark, which is held on the body's line (new-notes.ts).
  for (const e of view.entries.values())
    if (!kept.has(e.anchor) && e.group !== NOTES_FILE) for (const a of atomsOf(e.line)) source.set(a, e.anchor);
  if (source.size === 0) return;
  // A snapshot: the loop adds problems of its own.
  for (const p of out.problems.slice()) {
    const at = p.at;
    const line =
      at === null ? undefined : lines.find((l) => l.at.file === at.file && l.at.line === at.line);
    const moved = line === undefined ? [] : atomsOf(line).filter((a) => source.has(a));
    const from = source.get(moved[0] ?? "");
    if (from === undefined) continue;
    const marks = moved.map(atomText).join(" and ");
    const said = `{${from}} was not deleted, since it holds ${marks}, which a save cannot move to this line: keep ${marks} on {${from}}'s line, or take ${moved.length === 1 ? "it" : "them"} out of this line to delete ${moved.length === 1 ? "it" : "them"} with {${from}}.`;
    const held = problem(
      { code: "read_only_changed", capability: null, said },
      at,
      p.wrote,
      p.instead,
    );
    out.problems.push(held);
    out.pinned.set(held, from);
  }
}
