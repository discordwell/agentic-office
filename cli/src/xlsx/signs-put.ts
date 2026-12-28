// HTML's signs typed in a sheet's cells (../html-signs.ts), put in the folder's file as what they show before a save reads
// it. A line with a cell typed after a leading ' keeps its signs.
import type { Paths } from "@agentic-office/host/state";
import { signsRead, signsSaid, type SignForm } from "@agentic-office/service/ao";
import { putText } from "../laid.ts";
import type { WorkbookLayout } from "@agentic-office/service/folder/xlsx";

const FORM: SignForm = {
  lineBreak: "\\n",
  noBreak: "\u00A0",
  words: (c) => (c === "|" ? "\\|" : c),
  // A cell has one look: bold signs make it bold (bold-signs.ts), and any other only go.
  marked: (tag, words) => (tag === "b" || tag === "strong" ? `**${words}**` : words),
};
const KEPT = /(?:^|\||: )\s*'/u;

/** Puts what the signs show in the changed sheets' files, in `seen` too, the texts the save read; what the receipt says of them. */
export function signsPut(p: Paths, now: WorkbookLayout, seen: Map<string, string | null>): string[] {
  const held = [...now.files].flatMap(([path, f]) => (path.startsWith("sheets/") ? [f.text] : [])).join("\n");
  return [...seen].flatMap(([path, text]) => {
    if (text === null || !path.startsWith("sheets/")) return [];
    const laid = new Set((now.files.get(path)?.text ?? "").split("\n"));
    const { lines, read } = signsRead(text.split("\n"), (l) => !laid.has(l) && !KEPT.test(l), held, FORM);
    if (read.length === 0) return [];
    const put = lines.join("\n");
    putText(p.folder, path, put);
    seen.set(path, put);
    return [`${path} line ${read[0]?.line ?? 1}: ${signsSaid(read)}`];
  });
}
