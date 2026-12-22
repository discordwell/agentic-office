// The item lines of a sequence: which lines are items, at what level, and the document's block each stands for.
import type { ProjectedBlock } from "@agentic-office/contracts";
import type { Entry } from "./seq.ts";

/** The block a line stands for: its base, or with `moved` a moved line's own block, whose list a new item joins too. */
export const blockOf = (e: Entry | undefined, moved: boolean): ProjectedBlock | undefined =>
  e?.base?.block ?? (moved ? e?.from?.block : undefined);

export const isItemLine = (e: Entry | undefined): boolean =>
  e?.line.kind === "block" && e.line.marker?.m === "item";

/** An item line's level, from 1; 0 for any other line. */
export const levelOf = (e: Entry | undefined): number =>
  e?.line.kind === "block" && e.line.marker?.m === "item" ? e.line.marker.level : 0;
