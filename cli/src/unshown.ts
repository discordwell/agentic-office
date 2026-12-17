// The comments Word does not show, those on deleted words only (core/comments/visible.ts), by the page ao look draws
// the line that lists them on: the folder's ↳ comment line says it, under that line.
import { NOT_SHOWN } from "@agentic-office/contracts/view";
import { pageSpans, type BodyLine } from "./page-lines.ts";

const ANCHOR = /^\{([0-9a-z]{6})\}/u;
const COMMENT = /^\s*↳ (?:comment|resolved) (#\S+) /u;

/** Each anchored line's comments that its ↳ lines say Word does not show, by their numbers. */
function unshownByAnchor(texts: readonly string[]): Map<string, string[]> {
  const out = new Map<string, string[]>();
  let anchor: string | null = null;
  for (const line of texts.flatMap((t) => t.split("\n"))) {
    const at = ANCHOR.exec(line)?.[1];
    if (at !== undefined) anchor = at;
    const n = COMMENT.exec(line)?.[1];
    if (anchor === null || n === undefined || !line.includes(` (${NOT_SHOWN}): `)) continue;
    out.set(anchor, [...(out.get(anchor) ?? []), n]);
  }
  return out;
}

/**
 * For each drawn page, what its line says of the comments Word does not show that the lines it holds list: "" for
 * none. `body`: each page's words; `lines`: the folder's body lines; `texts`: its body files' texts.
 */
export function unshownOnPages(
  body: readonly (readonly string[])[],
  lines: readonly BodyLine[],
  texts: readonly string[],
): string[] {
  const by = unshownByAnchor(texts);
  if (by.size === 0) return body.map(() => "");
  return pageSpans(body, lines).map((s) => {
    const ns =
      s === null ? [] : lines.slice(s.first, s.last + 1).flatMap((l) => by.get(l.anchor) ?? []);
    if (ns.length === 0) return "";
    return ` · ${ns.length === 1 ? "comment" : "comments"} ${ns.join(", ")} ${NOT_SHOWN}`;
  });
}
