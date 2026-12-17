// What a save's receipt reads from the folder it left, beside the base it read: the pending changes this save wrote
// under a line, and the comments it left on deleted words only.
import type { FolderFile, LineAt } from "@agentic-office/contracts/folder";
import { NOT_SHOWN } from "@agentic-office/contracts/view";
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

/** The text of the line of `anchor`, or "". */
const lineOf = (files: readonly FolderFile[], anchor: AnchorId): string =>
  files.flatMap((f) => f.text.split("\n")).find((l) => l.startsWith(`{${anchor}} `)) ?? "";

/**
 * The pending deletions and insertions this save wrote under a line, as the changes a reader of the file sees: a
 * deletion and the insertion after it are one, struck and typed whole. Two deletions whose words stand side by side
 * on the base line are one, as Word shows them: a stretch over two runs is struck a deletion a run, which the folder
 * lists apart. Null where they are as many as the folder diff's `spans` or more, as when each change stayed word by
 * word, or where the save wrote none.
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
  const line = lineOf(base, anchor);
  const out: Excerpt[] = [];
  for (const p of fresh) {
    const [kind, text] = [p.slice(0, p.indexOf("\n")), p.slice(p.indexOf("\n") + 1)];
    const last = out.at(-1);
    const struck = last !== undefined && last.now === "" && last.was !== "";
    if (kind === "insertion" && struck)
      out[out.length - 1] = { was: last.was, now: text, whole: true };
    else if (kind === "deletion" && struck && line.includes(`${last.was}${text}`))
      out[out.length - 1] = { was: `${last.was}${text}`, now: "" };
    else out.push(kind === "deletion" ? { was: text, now: "" } : { was: "", now: text });
  }
  return out.length > 0 && out.length < spans && out.some((x) => x.whole === true) ? out : null;
}

/**
 * The comment lines of the folder the save left that read as on deleted words only, where the base listed the same
 * comment without it: the comments this save left where Word does not show them. Each with its line and its words up
 * to the mark.
 */
export function unshownOf(
  base: readonly FolderFile[],
  after: readonly FolderFile[],
): { readonly at: LineAt; readonly comment: string }[] {
  const mark = ` (${NOT_SHOWN}): `;
  const shown = base.flatMap((f) =>
    f.text.split("\n").filter((l) => /^\s*↳ comment #/u.test(l) && !l.includes(mark)),
  );
  return after.flatMap((f) =>
    f.text.split("\n").flatMap((l, k) => {
      const cut = l.indexOf(mark);
      if (cut < 0 || !/^\s*↳ comment #/u.test(l)) return [];
      const text = l.slice(cut + mark.length);
      if (!shown.some((s) => s.endsWith(`: ${text}`))) return [];
      return [{ at: { file: f.path, line: k + 1 }, comment: l.slice(0, cut).replace(UNDER, "") }];
    }),
  );
}
