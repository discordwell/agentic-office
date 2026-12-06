// doc.read as the model reads it: the header, the blocks of the window, and the END line that says complete
// or gives the next call. Every call it names is rendered for the caller's surface.
import type { CallRenderer } from "@agentic-office/tools";
import type { Projection, ProjectionFooter } from "../projection.ts";
import { blockLines } from "./blocks.ts";
import { headerLines } from "./lines.ts";
import { storyAt } from "./places.ts";

function range(f: ProjectionFooter): string {
  return f.last === 0 ? "no blocks" : `blocks ${f.first} to ${f.last} of ${f.total}`;
}

export function readFirstLine(p: Projection): string {
  const scope = p.blocks[0]?.scope ?? "body";
  const story = scope === "body" ? "" : ` · ${storyAt(scope, p.shows)}`;
  return `READ "${p.header.doc}"${story} · draft ${p.header.draft} · ${range(p.footer)}`;
}

export function readEndLine(p: Projection, r: CallRenderer): string {
  const f = p.footer;
  const more = f.complete ? "complete" : `more: yes · next: ${r.call("doc.read", { ...f.next })}`;
  return `END read · ${range(f)} · ${more} · draft ${p.header.draft}`;
}

export function renderProjection(p: Projection, r: CallRenderer): string {
  return [
    readFirstLine(p),
    ...headerLines(p.header),
    ...blockLines([...(p.context ?? []), ...p.blocks], p.grid === true),
    readEndLine(p, r),
  ].join("\n");
}
