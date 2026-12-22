// An object a paragraph holds, as a text box or a floating picture, has a line of its own under the paragraph's. In the
// file nothing stands between the two, so a line typed or moved in there is read after the object's line, where the
// saved file shows it: under the paragraph, as the agent put it.
import type { FolderBase, FolderLine, LineAt } from "@agentic-office/contracts/folder";

/** The paragraph a line's block is in, by its story and place there, and whether the block is an object it holds. */
function paragraphOf(
  base: FolderBase,
  line: FolderLine,
): { readonly key: string; readonly object: boolean } | null {
  if (line.kind === "attach" || line.anchor === "new") return null;
  const b = base.blocks.get(line.anchor)?.block;
  if (b === undefined || (b.kind !== "opaque" && !("text" in b))) return null;
  return { key: `${b.scope} ${b.ordinal}`, object: b.kind === "opaque" };
}

const isBreak = (base: FolderBase, line: FolderLine): boolean =>
  line.kind !== "attach" &&
  line.anchor !== "new" &&
  base.blocks.get(line.anchor)?.block.kind === "section_mark";

/** Where the ↳ lines under the line at `k` end. */
function endOf(lines: readonly FolderLine[], k: number): number {
  let end = k + 1;
  while (lines[end]?.kind === "attach") end++;
  return end;
}

/** One file's lines with each that stands between a paragraph and its object's line after that line; `past`: those. */
export function pastObjects(
  base: FolderBase,
  lines: readonly FolderLine[],
): { readonly lines: readonly FolderLine[]; readonly past: readonly LineAt[] } {
  const out: FolderLine[] = [];
  const past: LineAt[] = [];
  for (let k = 0; k < lines.length; ) {
    const end = endOf(lines, k);
    const own = lines.slice(k, end);
    k = end;
    const at = paragraphOf(base, own[0] as FolderLine);
    const holder =
      at?.object === true ? out.findLastIndex((l) => paragraphOf(base, l)?.key === at.key) : -1;
    const between = holder < 0 ? [] : out.splice(endOf(out, holder));
    // A section's end between them is a paragraph moved to another section, not a line typed under it.
    const typed = !between.some((l) => isBreak(base, l));
    if (typed) past.push(...between.flatMap((l) => (l.kind === "attach" ? [] : [l.at])));
    out.push(...(typed ? [...own, ...between] : [...between, ...own]));
  }
  return { lines: past.length === 0 ? lines : out, past };
}
