// What a turn did to a PDF's notes, read from its base and its draft: each note added, changed or removed, with its
// page and what it sits on, for the receipt, the card and the claim. Read, never taken from the ops.
import type { PdfViewSwitches } from "@agentic-office/contracts";
import type { AnchorId, ObjRef } from "@agentic-office/types";
import { noteLineOf } from "../projection/index.ts";
import type { PdfModel } from "../read/index.ts";

export interface NoteChange {
  readonly anchor: AnchorId;
  readonly ref: ObjRef;
  readonly page: number;
  readonly change: "added" | "changed" | "removed";
  readonly kind: PdfModel["notes"][number]["kind"];
  readonly text: string | null;
  /** The field it sits on, `{anchor} name`, the black box it is about, or the words under it, quoted; null for none. */
  readonly on: string | null;
}

function changeOf(
  model: PdfModel,
  n: PdfModel["notes"][number],
  change: NoteChange["change"],
  arm: PdfViewSwitches,
): NoteChange {
  const line = noteLineOf(model, n, arm);
  const on =
    line.field !== null
      ? `{${line.field.anchor}} ${line.field.name}`
      : line.box !== null
        ? `the black box {${line.box}}`
        : line.on === null
          ? null
          : `"${line.on}"`;
  return { anchor: n.anchor, ref: n.ref, page: line.page, change, kind: n.kind, text: n.text, on };
}

export function noteChanges(base: PdfModel, now: PdfModel, arm: PdfViewSwitches): NoteChange[] {
  const was = new Map(base.notes.map((n) => [n.ref, n]));
  const is = new Set(now.notes.map((n) => n.ref));
  return [
    ...now.notes.flatMap((n) => {
      const old = was.get(n.ref);
      if (old === undefined) return [changeOf(now, n, "added", arm)];
      return old.text === n.text ? [] : [changeOf(now, n, "changed", arm)];
    }),
    ...base.notes.filter((n) => !is.has(n.ref)).map((n) => changeOf(base, n, "removed", arm)),
  ];
}
