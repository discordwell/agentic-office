// What a save's receipt reads from the folder it left, beside the base it read: the pending changes this save wrote
// under a line.
import type { FolderFile } from "@agentic-office/contracts/folder";
import type { AnchorId } from "@agentic-office/types";
import { readAttach } from "../docx/parse/attach.ts";
import type { Excerpt } from "./excerpts.ts";

const UNDER = /^\s*↳ /u;

/** The session's own pending deletions and insertions listed under the line of `anchor`, in order. */
function ownPending(files: readonly FolderFile[], anchor: AnchorId): string[] {
  for (const f of files) {
    const lines = f.text.split("\n");
    const at = lines.findIndex((l) => l.startsWith(`{${anchor}} `));
    if (at < 0) continue;
    const out: string[] = [];
    for (let k = at + 1; k < lines.length && UNDER.test(lines[k] ?? ""); k++) {
      const fact = readAttach((lines[k] ?? "").replace(UNDER, ""));
      if (fact.k === "pending" && fact.yours && fact.text !== null)
        if (fact.kind === "deletion" || fact.kind === "insertion")
          out.push(`${fact.kind}\n${fact.text}`);
    }
    return out;
  }
  return [];
}

/**
 * The pending deletions and insertions this save wrote under a line, as the changes a reader of the file sees: a
 * deletion and the insertion after it are one, struck and typed whole. Null where they are as many as the folder
 * diff's `spans` or more, as when each change stayed word by word, or where the save wrote none.
 */
export function wholeSpans(
  base: readonly FolderFile[],
  after: readonly FolderFile[],
  anchor: AnchorId,
  spans: number,
): Excerpt[] | null {
  const had = ownPending(base, anchor);
  const fresh = ownPending(after, anchor).filter((p) => {
    const k = had.indexOf(p);
    if (k < 0) return true;
    had.splice(k, 1);
    return false;
  });
  const out: Excerpt[] = [];
  for (const p of fresh) {
    const [kind, text] = [p.slice(0, p.indexOf("\n")), p.slice(p.indexOf("\n") + 1)];
    const last = out.at(-1);
    if (kind === "insertion" && last !== undefined && last.now === "" && last.was !== "")
      out[out.length - 1] = { was: last.was, now: text, whole: true };
    else out.push(kind === "deletion" ? { was: text, now: "" } : { was: "", now: text });
  }
  return out.length > 0 && out.length < spans && out.some((x) => x.whole === true) ? out : null;
}
