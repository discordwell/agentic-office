// The definition a new list typed in a form of its own (a), (i)) copies: that of the numbered list its paragraph is in,
// else of the nearest numbered list among the list items beside it, so its items stand where those items stand and
// only the number's form changes. The document's first plain definition can sit at another indent.
import { levelsOf } from "../styles/numbering.ts";
import { kindAt } from "../styles/lists.ts";
import { styleNumbering } from "../styles/index.ts";
import type { WBlock } from "../wml/index.ts";
import type { Context, Target } from "./targets.ts";

/**
 * The abstract definitions the document's lists show: those its paragraphs number by, directly or through their
 * style. A definition no paragraph uses, as a generator leaves one, is no look of the document's.
 */
export function listsShown(c: Context): ReadonlySet<string> {
  const { numbering, sheet } = c.wdoc;
  const out = new Set<string>();
  const walk = (blocks: readonly WBlock[]): void => {
    for (const b of blocks) {
      if (b.k === "sdt") walk(b.blocks);
      else if (b.k === "tbl") for (const r of b.rows) for (const cell of r.cells) walk(cell.blocks);
      else {
        const id = b.numPr?.numId ?? styleNumbering(sheet, b.styleId)?.numId ?? null;
        const num = id === null ? undefined : numbering.nums.get(id);
        if (num !== undefined) out.add(num.abstract).add(levelsOf(numbering, sheet, num.abstract));
      }
    }
  };
  for (const s of c.wdoc.stories) walk(s.blocks);
  return out;
}

/** The abstract definition, with its levels, of a list numbered at `level`; null for none or a bulleted one. */
function numberedDef(
  c: Context,
  list: { readonly listId: number } | null,
  level: number,
): string | null {
  const { numbering, sheet } = c.wdoc;
  if (list === null || kindAt(numbering, sheet, list.listId, level) !== "number") return null;
  const num = numbering.nums.get(list.listId);
  return num === undefined ? null : levelsOf(numbering, sheet, num.abstract);
}

/** The definition a typed form's new list at `level` copies; null when no numbered list holds or adjoins it. */
export function listBeside(c: Context, t: Target, level: number): string | null {
  const blocks = t.story.story.blocks;
  const listAt = (k: number) => {
    const body = blocks[k]?.body;
    return body?.k === "text" ? body.list : null;
  };
  const own = numberedDef(c, listAt(t.index), level);
  if (own !== null) return own;
  for (const step of [-1, 1])
    for (let k = t.index + step; listAt(k) !== null; k += step) {
      const def = numberedDef(c, listAt(k), level);
      if (def !== null) return def;
    }
  return null;
}
