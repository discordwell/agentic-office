// The agent's lines as the diff read them, which the read-back compares with the rendering: each anchor the diff
// put back on a retyped line, a copied anchor taken off the copy, and each typed label dropped. The diff's notes
// carry no anchor, so a retyped line with no change of its own is the base block no line names that is most like it,
// as the diff's pairing found.
import type { FolderLine, FolderNote, LineAt } from "@agentic-office/contracts/folder";
import type { AnchorId } from "@agentic-office/types";
import { likeness, numberedLine, readFolderFile, withoutTypedLabel } from "../docx/diff/index.ts";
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
      lines.map((l): FolderLine => {
        const line = dropped.has(key(l.at)) ? unlabelled(l) : l;
        if (line.kind !== "block" && line.kind !== "row") return line;
        if (copies.has(key(l.at))) return { ...line, anchor: "new" };
        if (line.anchor !== "new") return line;
        const a = changed.get(key(l.at)) ?? (retyped.has(key(l.at)) ? take(left, line) : undefined);
        return a === undefined ? line : { ...line, anchor: a };
      }),
    );
  return out;
}
