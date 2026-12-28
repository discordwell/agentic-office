// A new row's or table's cells as the operations its change carries beside its insert, which writes each cell's first
// paragraph's words: that paragraph's form as operations on it, "@rRcC" by its row and grid place in the insert, and
// the cell's further paragraphs as one insert after it, each made as a new cell paragraph is (cell-form.ts), its
// blocks "@rRcC.N" (plan/pending.ts). A paragraph moved into a cell is copied, and deleted after its copies.
import type { InlineToken, RunLook } from "@agentic-office/contracts";
import type { AnchorId, DocOp, NewBlock, SetParagraph } from "@agentic-office/types";
import type { BaseView } from "./base.ts";
import { nearOf, partPlan, usedBy, type Near, type PartRef } from "./cell-form.ts";
import { facesOn, metaFace } from "./faces.ts";
import type { MadePart } from "./new-cells.ts";
import type { LookFields } from "./looks.ts";
import { cellLookFields, NO_LOOK } from "./own-look.ts";

/** Where a new row's or table's cells start from. */
export interface MadeAt {
  /** The paragraph the insert's cell (row r, place k) copies: a new row's like row's cell's; null for none. */
  readonly near: (r: number, k: number) => AnchorId | null;
  /** The paragraph above the first new row's cell k, which a list may go on from. */
  readonly above: (k: number) => PartRef | null;
  /** The paragraph a part is, moved there, which it copies; null for a new one. */
  readonly source: (part: MadePart, r: number, k: number, i: number) => AnchorId | null;
  /**
   * The face of a table the document has, which words a new row's cell shows with no span take where the agent marked
   * words of its first paragraph: the insert then starts its runs from the copied paragraph mark's look, not its
   * first run's (core/revisions/write/tables.ts newCell). Where the cell copied has no words, they take the face words
   * typed into that cell would (render/faces.ts).
   */
  readonly own?: RunLook;
  /** The words of a new table's own line, in whose face its insert writes every cell's words (table-line.ts). */
  readonly face?: readonly string[];
  /** What the save's words on the table's line give each cell's paragraph (looks.ts cellsLook). */
  readonly cells?: LookFields;
}

/**
 * A first paragraph's words as they show: those of more than spaces, with no span of their own, in the table's face
 * `table`, or in `bare`, that of the cell it copies where that has no words.
 */
function ownFaced(
  part: MadePart,
  table: RunLook | undefined,
  bare: RunLook | undefined,
): readonly InlineToken[] {
  const own = bare ?? table;
  if (own === undefined || (part.marks.length === 0 && bare === undefined)) return part.tokens;
  return part.tokens.map((t) =>
    t.t === "text" && t.look === undefined && /\S/u.test(t.text) ? { ...t, look: own } : t,
  );
}

/**
 * A part's faces under those of a new table's own line, `face`: the first of a cell, whose words the table's insert
 * writes (`written`), has them already; a copied one and one after the first take them over their own.
 */
const lineFaced = (
  self: AnchorId,
  tokens: readonly InlineToken[],
  face: readonly string[],
  written: boolean,
): DocOp[] => (written ? facesOn(self, [], tokens, metaFace(face)) : facesOn(self, face, tokens));

const isItem = (p: MadePart): boolean => p.typed !== null || p.form?.marker?.m === "item";

const textOf = (view: BaseView, a: AnchorId | null) => {
  const b = a === null ? undefined : view.base.blocks.get(a)?.block;
  return b !== undefined && "text" in b ? b : null;
};

/** A part's form as the parts after it read it: a typed number makes it a numbered item. */
const formOf = (p: MadePart): PartRef["form"] =>
  p.typed === null ? p.form : { ...(p.form ?? {}), marker: { m: "item", level: 1 } };

/** The block an insert after a new cell's first paragraph makes of one of its further paragraphs. */
function blockOf(p: MadePart, like: AnchorId | null, copy: boolean): NewBlock {
  return {
    text: p.text,
    ...(like === null ? {} : { like }),
    ...(copy ? { copy: true as const } : {}),
    ...(p.marks.length === 0 ? {} : { marks: p.marks }),
    ...(p.fields === undefined ? {} : { fields: p.fields }),
  };
}

/** A new paragraph's operations with `look` over the look they give it, in one set_paragraph, as a batch takes one. */
function withLook(
  formats: readonly DocOp[],
  self: AnchorId,
  look: Omit<SetParagraph, "op" | "anchor">,
): DocOp[] {
  if (Object.keys(look).length === 0) return [...formats];
  const at = formats.findIndex((op) => op.op === "set_paragraph" && op.anchor === self);
  const had = formats[at];
  if (had?.op !== "set_paragraph")
    return [...formats, { op: "set_paragraph", anchor: self, ...look }];
  return formats.with(at, { ...had, ...look });
}

/** A new cell's ends: whether its first paragraph is a list item, and its last paragraph's reference if it is one. */
interface Ends {
  readonly first: boolean;
  readonly last: AnchorId | null;
}

/** One new cell's operations; returns the reference its last paragraph gives the cell below it. */
function cellOps(
  view: BaseView,
  cell: readonly MadePart[],
  r: number,
  k: number,
  at: MadeAt,
  above: PartRef | null,
  out: {
    readonly formats: DocOp[];
    readonly copied: Set<AnchorId>;
    readonly bullets: Map<number, AnchorId>;
    readonly ends: Ends[];
  },
): PartRef | null {
  // A cell the one before it covers is none of its own (NewBlock.covered): nothing is made there to format.
  if (cell[0]?.covered === true) {
    out.ends.push({ first: false, last: null });
    return above;
  }
  const items: boolean[] = [];
  const first = `@r${r}c${k}` as AnchorId;
  const blocks: NewBlock[] = [];
  let before = above;
  cell.forEach((part, i) => {
    const self = (i === 0 ? first : `${first}.${i - 1}`) as AnchorId;
    const source = at.source(part, r, k, i);
    const made = at.near(r, k);
    const head = cell[0] as MadePart;
    const near: Near | null =
      i > 0
        ? { anchor: first, plain: head.form === null && head.typed === null, item: isItem(head) }
        : made === null
          ? null
          : nearOf(view, made);
    // A moved row's first paragraph the row's insert copies whole already, from its own row (row-new.ts).
    const whole = i === 0 && source !== null && source === made;
    const item = textOf(view, source)?.kind === "list_item" ? source : null;
    const plan = whole
      ? { like: null, copy: false, formats: [], joined: item }
      : partPlan(view, {
          form: part.form,
          source,
          self,
          near,
          made: i === 0,
          before,
          typed: part.typed,
          bullets: out.bullets,
        });
    for (const op of plan.formats)
      if (op.op === "set_list" && op.kind === "bullet" && !out.bullets.has(op.level ?? 0))
        out.bullets.set(op.level ?? 0, self);
    items.push(isItem(part) || (whole && item !== null));
    if (source !== null && !whole) out.copied.add(source);
    for (const a of usedBy(plan)) out.copied.add(a);
    const empty = made !== null && at.own !== undefined && textOf(view, made)?.text === "";
    const bare = empty ? (view.base.faces?.get(made)?.own ?? at.own) : undefined;
    const tokens = i === 0 ? ownFaced(part, at.own, bare) : part.tokens;
    // Its own alignment, space, indent and tab stops, written in its [ ], over those the row or table gives it.
    const words = whole || part.look.length === 0 ? {} : cellLookFields([], part.look, NO_LOOK);
    out.formats.push(
      ...withLook(plan.formats, self, { ...at.cells, ...words }),
      ...(whole ? [] : lineFaced(self, tokens, at.face ?? [], i === 0 && source === null)),
    );
    if (i > 0) blocks.push(blockOf(part, plan.like, plan.copy));
    const src = source === null ? null : (view.base.blocks.get(source)?.block ?? null);
    const shown = src !== null && "list" in src ? (src.list?.label ?? null) : null;
    before = {
      anchor: source,
      pending: self,
      form: formOf(part),
      number: part.typed ?? part.form?.label ?? shown,
      joined: plan.joined,
    };
  });
  if (blocks.length > 0)
    out.formats.push({ op: "insert_blocks", where: "after", anchor: first, blocks });
  const end = cell.length < 2 ? first : (`${first}.${cell.length - 2}` as AnchorId);
  out.ends.push({ first: items[0] === true, last: items.at(-1) === true ? end : null });
  return before;
}

/**
 * The list items that end a cell above a cell of the same column that a list item starts: no space after, as their
 * list's items take none between them (contextual spacing), so items row by row sit as close as in one cell.
 */
function itemsInRows(ends: readonly Ends[], width: number): DocOp[] {
  return ends.flatMap((e, j) =>
    e.last !== null && ends[j + width]?.first === true
      ? [{ op: "set_paragraph" as const, anchor: e.last, spaceAfter: 0 }]
      : [],
  );
}

/**
 * The operations a new row's or table's change carries for its cells, row by row, and the paragraphs moved into them
 * (`copied`), which are deleted after their copies. The first bulleted item that starts a list starts the table's:
 * a bulleted item after it with no item before it in its column joins it. `layout`: a table that lays out the
 * document's lines, whose cells are spaced as their paragraphs are, so its list items row by row are spaced as a list.
 */
export function madeFormats(
  view: BaseView,
  rows: readonly (readonly (readonly MadePart[])[])[],
  at: MadeAt,
  copied: Set<AnchorId>,
  layout = false,
): DocOp[] {
  const bullets = new Map<number, AnchorId>();
  const out = { formats: [] as DocOp[], copied, bullets, ends: [] as Ends[] };
  const last: (PartRef | null)[] = [];
  rows.forEach((row, r) =>
    row.forEach((cell, k) => {
      last[k] = cellOps(view, cell, r, k, at, r === 0 ? at.above(k) : (last[k] ?? null), out);
    }),
  );
  const width = rows[0]?.length ?? 0;
  const square = rows.every((row) => row.length === width);
  return layout && square ? [...out.formats, ...itemsInRows(out.ends, width)] : out.formats;
}
