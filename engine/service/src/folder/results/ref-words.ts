// A cross-reference led to the clause its typed number names (set_ref), as its receipt line says it: what it read, and
// the clause it leads to with the number that had before the save, since the agent may have typed that one; or, where
// it leads there already and showed an older number, the one it reads now; words that are a reference now, with the
// clause it leads to. One that shows the typed number of itself, as
// the numbers a save changes are written into every reference, says nothing.
import type { Applied } from "@agentic-office/contracts";
import type { FolderBase } from "@agentic-office/contracts/folder";
import { refShown } from "@agentic-office/contracts/marks";
import type { AnchorId, SetRef } from "@agentic-office/types";
import { shortWords } from "./face-words.ts";

const labelIn = (base: FolderBase, anchor: AnchorId): string | null => {
  const b = base.blocks.get(anchor)?.block;
  return b !== undefined && "list" in b ? (b.list?.label ?? null) : null;
};

/** `receipts`: those of the change the operation is of. */
export function refWords(base: FolderBase, op: SetRef, receipts: readonly Applied[]): string {
  const notes = receipts.flatMap((r) => r.notes.flatMap((n) => (n.note === "ref_led" ? [n] : [])));
  const led = notes.find(
    (n) => (n.anchor === op.anchor || op.anchor.startsWith("@")) && op.shown.startsWith(n.shown.split(" ")[0] ?? ""),
  );
  if (led === undefined) return "";
  if (led.to === null) return `its ${op.page === true ? "page number" : "reference"} "${led.was}" reads "${led.shown}" now`;
  const was = labelIn(base, led.to);
  const before = was === null || led.words.startsWith(`${was} `) ? "" : `, which was ${was} before this save`;
  // The numbers its own references show stand in it as they read.
  const words = led.words.replace(/⟦field REF[^⟦⟧]*⟧/gu, (t) => refShown(t) ?? t);
  const to = `"${shortWords(words)}"`;
  return led.was === null
    ? `its "${led.shown}" is a live reference to ${to} now${before}`
    : `its reference "${led.was}" leads to ${to} now${before}`;
}
