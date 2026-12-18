// The agent's lines as the diff read them, which the read-back compares with the rendering: each anchor the diff
// put back on a retyped line, a copied anchor taken off the copy, each typed label dropped, and each clause number an
// outline made a list's own (diff/outline.ts). The diff's notes
// carry no anchor, so a retyped line with no change of its own is the base block no line names that is most like it,
// as the diff's pairing found.
import type { InlineToken } from "@agentic-office/contracts";
import type { FolderLine, FolderNote, LineAt } from "@agentic-office/contracts/folder";
import type { AnchorId } from "@agentic-office/types";
import {
  likeness,
  numberedLine,
  outlined,
  readFolderFile,
  withoutTypedLabel,
} from "../docx/diff/index.ts";
import type { ReadDoc } from "./read.ts";

type Editable = Extract<FolderLine, { kind: "block" | "row" }>;
interface Unnamed {
  readonly anchor: AnchorId;
  readonly line: Editable;
}

const key = (at: LineAt): string => `${at.file}:${at.line}`;

/** A line read as the save read it (diff/lists.ts): "1. " is a numbered item, and a typed label it dropped is not text. */
function unlabelled(l: FolderLine): FolderLine {
  if (l.kind !== "block") return l;
  const numbered = numberedLine(l, null);
  if (numbered !== null) return numbered;
  return { ...l, label: null, text: withoutTypedLabel(l.text)?.text ?? l.text };
}

/** The base's lines that no line of the agent's names and no change deletes: the blocks retyped lines are. */
function unnamed(d: ReadDoc, named: ReadonlySet<string>): Unnamed[] {
  const gone = new Set(d.changes.flatMap((c) => (c.c === "deleted" ? c.anchors : [])));
  return d.doc.base.files
    .flatMap((f) => (f.editable ? readFolderFile(f, f.text).lines : []))
    .flatMap((l) =>
      (l.kind === "block" || l.kind === "row") &&
      l.anchor !== "new" &&
      !named.has(l.anchor) &&
      !gone.has(l.anchor)
        ? [{ anchor: l.anchor, line: l }]
        : [],
    );
}

/** The unnamed block of the line's kind most like it, taken from `left`. */
function take(left: Unnamed[], line: Editable): AnchorId | undefined {
  let best: Unnamed | undefined;
  for (const x of left) {
    if ((x.line.kind === "row") !== (line.kind === "row")) continue;
    if (best === undefined || likeness(line, x.line) > likeness(line, best.line)) best = x;
  }
  if (best !== undefined) left.splice(left.indexOf(best), 1);
  return best?.anchor;
}

/**
 * A line without the references of the notes deleted in notes.md, which the save took off it (diff/new-notes.ts). A new
 * note's notes.md lines are left out: the core writes a note where its reference stands, which is not their order.
 */
function unnoted(l: FolderLine, d: ReadDoc): FolderLine {
  const gone = d.newNotes.dropped;
  if (gone.size === 0) return l;
  const keep = (ts: readonly InlineToken[]): InlineToken[] =>
    ts.filter((t) => !(t.t === "atom" && gone.has(t.token)));
  if (l.kind === "block") return { ...l, text: keep(l.text) };
  return l.kind === "row" ? { ...l, cells: l.cells.map((c) => c.map(keep)) } : l;
}

export function restored(d: ReadDoc): Map<string, readonly FolderLine[]> {
  const notedAt = (note: FolderNote["note"]): Set<string> =>
    new Set(d.notes.flatMap((n) => (n.note === note ? [key(n.at)] : [])));
  const [dropped, copies, retyped] = [
    notedAt("label_dropped"),
    notedAt("anchor_twice_repaired"),
    notedAt("anchor_restored"),
  ];
  // A change names the block it changed, and a cell's paragraph is shown on its row's line.
  const changed = new Map<string, AnchorId>();
  for (const c of d.changes)
    if (c.c === "text" || c.c === "format")
      changed.set(key(c.at), d.doc.heldBy.get(c.anchor) ?? c.anchor);
  const named = [...d.lines.values()]
    .flat()
    .flatMap((l) => (l.kind === "attach" ? [] : [l.anchor]));
  const left = unnamed(d, new Set([...named, ...changed.values()]));
  const out = new Map<string, readonly FolderLine[]>();
  for (const [path, lines] of d.lines)
    out.set(
      path,
      lines
        .flatMap((l): FolderLine[] => (d.newNotes.lines.has(key(l.at)) ? [] : [unnoted(l, d)]))
        .map((l): FolderLine => {
          const taken = d.outlined.get(key(l.at));
          const line =
            l.kind === "block" && taken !== undefined
              ? outlined(l, taken.level)
              : dropped.has(key(l.at))
                ? unlabelled(l)
                : l;
          if (line.kind !== "block" && line.kind !== "row") return line;
          if (copies.has(key(l.at))) return { ...line, anchor: "new" };
          if (line.anchor !== "new") return line;
          const a =
            changed.get(key(l.at)) ?? (retyped.has(key(l.at)) ? take(left, line) : undefined);
          return a === undefined ? line : { ...line, anchor: a };
        }),
    );
  return out;
}
