// doc.outline with no document named, in a session of several: one line per document.
import type { DocSummary } from "../tools/outputs.ts";
import { plural } from "../view/lines.ts";

export function renderDocuments(docs: readonly DocSummary[]): string {
  return [
    `DOCUMENTS · ${plural(docs.length, "document")} in this session`,
    ...docs.map(
      (d) =>
        `"${d.doc}" · ${plural(d.blocks, "block")} · tracked changes: ${d.mode === "tracked" ? "on" : "off"}${d.draftOpen ? " · draft open" : ""}`,
    ),
    "END documents · complete · name one with doc in your next call",
  ].join("\n");
}
