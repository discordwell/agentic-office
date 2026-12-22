// The agent's lines as the diff read them, which the read-back compares with the rendering: each anchor the diff
// put back on a retyped line, a copied anchor taken off the copy, each typed label dropped, and each clause number an
// outline made a list's own (diff/outline.ts). The diff's notes
// carry no anchor, so a retyped line with no change of its own is the base block no line names that is most like it,
// as the diff's pairing found. A typed label dropped is said in the save's result only where the saved line shows
// another (typedLabels).
import type { InlineToken } from "@agentic-office/contracts";
import type { FolderLine, FolderNote, LineAt } from "@agentic-office/contracts/folder";
import type { AnchorId } from "@agentic-office/types";
import {
  likeness,
  numberedLine,
  outlined,
  readFolderFile,
  typedForm,
  withoutTypedLabel,
} from "../docx/diff/index.ts";
import type { ReadDoc } from "./read.ts";
import type { TypedLabels } from "./read-lines.ts";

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

/**
 * A line as the save reads it: a clause an outline numbered in its outline, one numbered by hand between a list's items
 * as no item, whether written "- 47A." or "47A.", a new heading with the number its list gives it in ⟨ ⟩, and one whose
 * typed label the save took off without it.
 */
function asRead(l: FolderLine, d: ReadDoc, dropped: ReadonlySet<string>): FolderLine {
  const at = key(l.at);
  const [taken, lettered] = [d.outlined.get(at), d.lettered.get(at)];
  const headed = d.headed.get(at);
  if (l.kind === "block" && headed !== undefined) return { ...headed, anchor: l.anchor };
  if (l.kind === "block" && lettered !== undefined) return { ...l, marker: null, text: lettered };
  if (l.kind === "block" && taken !== undefined) return outlined(l, taken.level);
  return dropped.has(at) ? unlabelled(l) : l;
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
          const line = asRead(l, d, dropped);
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

/**
 * The number or bullet typed on each line whose words the save took it off (label_dropped), in its ⟨…⟩
 * (label_computed), or the clause number an outline took, by "file:line": the read-back finds which label its saved
 * line shows (read-lines.ts labelShown). A "1." typed before the words sets no number of its own (diff/lists.ts
 * typedForm): the document numbers its line, so it is left out.
 */
export function typedLabels(d: ReadDoc): Map<string, string> {
  const dropped = new Set(d.notes.flatMap((n) => (n.note === "label_dropped" ? [key(n.at)] : [])));
  const out = new Map(
    d.notes.flatMap((n) => (n.note === "label_computed" ? [[key(n.at), n.typed] as const] : [])),
  );
  for (const l of [...d.lines.values()].flat()) {
    if (l.kind !== "block" || !dropped.has(key(l.at))) continue;
    const [first, ...rest] = l.text;
    const text =
      first?.t === "text" ? [{ ...first, text: first.text.trimStart() }, ...rest] : l.text;
    const typed = d.outlined.get(key(l.at))?.label ?? withoutTypedLabel(text)?.label ?? l.label;
    if (typed !== null && typedForm(typed) !== undefined) out.set(key(l.at), typed);
  }
  return out;
}

/** The labels typed on the lines of a save that changed nothing, and those their blocks have. */
export function labelsKept(d: ReadDoc): TypedLabels {
  const labels = typedLabels(d);
  const now = new Map<string, string | null>();
  for (const l of [...d.lines.values()].flat()) {
    if (l.kind !== "block" || !labels.has(key(l.at))) continue;
    const b = d.doc.base.blocks.get(l.anchor as AnchorId)?.block;
    if (b !== undefined && "list" in b) now.set(key(l.at), b.list?.label ?? null);
  }
  return { labels, now };
}

/** A label's text for telling two apart: its case and the sign that ends it are the list's to set. */
const plain = (label: string | null): string | null =>
  label === null ? null : label.toLowerCase().replace(/[\s.:)]+$/u, "").replace(/\s+/gu, " ");

/**
 * The notes a save's result says: one of a label typed only where the saved line does not show it, with the one the
 * line shows, and none where a list style's tag gave the line its label (diff/relist.ts).
 */
export function saidNotes(notes: readonly FolderNote[], typed: TypedLabels): FolderNote[] {
  const tagged = new Set(notes.flatMap((n) => (n.note === "list_tag_read" ? [key(n.at)] : [])));
  return notes.flatMap((n): FolderNote[] => {
    if (n.note !== "label_dropped" && n.note !== "label_computed") return [n];
    const at = key(n.at);
    const now = typed.now.get(at);
    const alike = plain(now ?? null);
    if (tagged.has(at) || (alike !== null && alike === plain(typed.labels.get(at) ?? null))) return [];
    return n.note === "label_computed" && now !== undefined ? [{ ...n, now }] : [n];
  });
}
