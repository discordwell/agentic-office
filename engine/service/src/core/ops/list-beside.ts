// The definition a new list copies from the document. One typed in a form of its own (a), (i)) copies that of the
// numbered list its paragraph is in, else of the nearest numbered list among the list items beside it, so its items
// stand where those items stand and only the number's form changes; the document's first plain definition can sit at
// another indent. One in a file made like another takes the list of its kind that file used most; one in a list style,
// as List Bullet, takes that style's own numbering.
import type { OwnList } from "@agentic-office/contracts";
import { levelsOf } from "../styles/numbering.ts";
import { kindAt, ownOf, type ListKind } from "../styles/lists.ts";
import type { TypedNumbers } from "../styles/typed-numbers.ts";
import { styleNumbering } from "../styles/index.ts";
import type { WBlock } from "../wml/index.ts";
import type { Context, Target } from "./targets.ts";

/**
 * The abstract definitions that are the document's own lists: those its paragraphs number by, directly or through
 * their style, and those a style it defines numbers by, as a template's List Bullet. A definition nothing uses, as a
 * generator leaves one, is no look of the document's.
 */
export function listsShown(c: Context): ReadonlySet<string> {
  const { numbering, sheet } = c.wdoc;
  const out = new Set<string>();
  const add = (id: number | null | undefined): void => {
    const num = id === null || id === undefined ? undefined : numbering.nums.get(id);
    if (num !== undefined) out.add(num.abstract).add(levelsOf(numbering, sheet, num.abstract));
  };
  const walk = (blocks: readonly WBlock[]): void => {
    for (const b of blocks) {
      if (b.k === "sdt") walk(b.blocks);
      else if (b.k === "tbl") for (const r of b.rows) for (const cell of r.cells) walk(cell.blocks);
      else add(b.numPr?.numId ?? styleNumbering(sheet, b.styleId)?.numId);
    }
  };
  for (const s of c.wdoc.stories) walk(s.blocks);
  for (const s of sheet.byId.values()) if (s.type === "paragraph") add(s.numPr?.numId);
  return out;
}

/** Whether a paragraph of the document numbers at a level of a definition, by its own list or its style's. */
export function levelShown(c: Context): (abstract: string, level: number) => boolean {
  const { numbering, sheet } = c.wdoc;
  const seen = new Set<string>();
  for (const s of c.bound.stories)
    for (const b of s.story.blocks) {
      const list = b.body.k === "text" ? b.body.list : null;
      const num = list === null ? undefined : numbering.nums.get(list.listId);
      if (list !== null && num !== undefined)
        seen.add(`${levelsOf(numbering, sheet, num.abstract)}:${list.level}`);
    }
  return (abstract, level) => seen.has(`${abstract}:${level}`);
}

/**
 * The list of the file the document was made like that a new list of `kind` at `level` is (DocPolicy.ownLists): the one
 * that file used most of those numbered as the new list is, `numbers` its typed number; null for none.
 */
export function likeList(
  c: Context,
  kind: ListKind,
  level: number,
  numbers?: TypedNumbers,
): OwnList | null {
  const lists = c.ownLists ?? [];
  const ids = lists.map((l) => l.abstract);
  const id = ownOf(c.wdoc.numbering, ids, kind, level, numbers);
  return lists.find((l) => l.abstract === id) ?? null;
}

/**
 * The definition a new list of `kind` at `level` in paragraph style `style` takes from that style's own numbering, as
 * List Bullet's; null where the style numbers no list of that kind.
 */
export function styleList(
  c: Context,
  style: string | null,
  kind: ListKind,
  level: number,
): string | null {
  const { numbering, sheet } = c.wdoc;
  const numId = style === null ? null : (styleNumbering(sheet, style)?.numId ?? null);
  const num = numId === null ? undefined : numbering.nums.get(numId);
  if (numId === null || num === undefined || kindAt(numbering, sheet, numId, level) !== kind)
    return null;
  return levelsOf(numbering, sheet, num.abstract);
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
