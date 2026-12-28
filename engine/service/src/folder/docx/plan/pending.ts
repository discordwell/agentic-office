// Operations on blocks a save makes: a new list's set_list names its new block before the core has minted an
// anchor for it, as "@change.block". A new row's or table's cell paragraph is "@change.rRcC", by its row and grid place
// in the insert, and a block of an insert after it "@change.rRcC.N". A header or footer's paragraph set_section makes
// is "@change.0", and a block inserted after it "@change.0.N". The save fills each from the receipt of the op that
// made the block: the trial's for the trial, the apply's for the apply, so no anchor is guessed. The words such an op
// quotes name a moved paragraph's cross-references by what they show, which its own move can have changed.
import type { Applied, OpBatch, RowBlock } from "@agentic-office/contracts";
import type { AnchorId, DocOp, NewBlock } from "@agentic-office/types";
import { rowPlaces } from "../render/lines.ts";

const LOCAL = /^@(\d+|r\d+c\d+(?:\.\d+)?)$/u;
const PENDING = /^@\d+\.(?:\d+(?:\.\d+)?|r\d+c\d+(?:\.\d+)?)$/u;

export const isPending = (a: string | undefined): boolean => a !== undefined && PENDING.test(a);

const likeIn = (b: NewBlock, at: (a: AnchorId) => AnchorId): NewBlock =>
  b.like === undefined ? b : { ...b, like: at(b.like) };

/** An op with its anchor, a set_list's `like`, a set_section's `keepWidths` and a new block's `like`, given by `at`. */
function reanchored(op: DocOp, at: (a: AnchorId) => AnchorId): DocOp {
  if (!("anchor" in op)) return op;
  const anchored = { ...op, anchor: at(op.anchor) };
  if (anchored.op === "insert_blocks")
    return { ...anchored, blocks: anchored.blocks.map((b) => likeIn(b, at)) };
  if (anchored.op === "set_section" && anchored.keepWidths !== undefined)
    return { ...anchored, keepWidths: anchored.keepWidths.map(at) };
  return anchored.op === "set_list" && anchored.like !== undefined
    ? { ...anchored, like: at(anchored.like) }
    : anchored;
}

/** A change's own "@block" anchors as the save's "@change.block": a new list's, a new style's, a moved line's comment. */
export function pendingIn(op: DocOp, change: number): DocOp {
  return reanchored(op, (a) => a.replace(LOCAL, `@${change}.$1`) as AnchorId);
}

export const hasPending = (op: DocOp): boolean =>
  ("anchor" in op && isPending(op.anchor)) ||
  (op.op === "set_list" && isPending(op.like)) ||
  (op.op === "set_section" && (op.keepWidths ?? []).some(isPending)) ||
  (op.op === "insert_blocks" && op.blocks.some((b) => isPending(b.like)));

/**
 * An op without the tables it keeps the widths of (`keepWidths`) that no change of `there` makes: a page's set-up goes
 * in where a table beside it is held back.
 */
export function withoutHeld(op: DocOp, there: ReadonlySet<number>): DocOp {
  if (op.op !== "set_section" || op.keepWidths === undefined) return op;
  const { keepWidths, ...rest } = op;
  const made = keepWidths.filter((a) => !isPending(a) || there.has(Number(/^@(\d+)/u.exec(a)?.[1])));
  return made.length === 0 ? rest : { ...op, keepWidths: made };
}

/** The rows an insert made, in order, by place, as its receipt projects them; a row insert's from its anchors alone. */
function rowsOf(asked: Applied["asked"][number] | undefined, op: DocOp): RowBlock["cells"][] {
  const rows = (asked?.blocks ?? []).flatMap((b) => (b.kind === "row" ? [rowPlaces(b)] : []));
  if (rows.length > 0 || op.op !== "insert_blocks" || op.blocks[0]?.cells === undefined)
    return rows;
  // A new row declares itself, then each cell and its paragraph (core/ops/table-write.ts).
  const a = asked?.anchors ?? [];
  // A cell the one before it covers is none of its own (NewBlock.covered).
  const covered = op.blocks[0].covered;
  let made = 0;
  return [
    (op.blocks[0].cells ?? []).map((_, k) => (covered?.[k] === true ? [] : [a[2 + 2 * made++] as AnchorId])),
  ];
}

/** The anchor each new block took, by its pending name, and the text it was made with. */
export interface Minted {
  readonly anchors: ReadonlyMap<string, AnchorId>;
  readonly texts: ReadonlyMap<AnchorId, string>;
}

/**
 * The anchor each new block took: `ops` are the operations sent, each with the change it came from, in the order of
 * the receipts' asked entries. A change's own insert names its blocks and its cells' paragraphs; an insert after a
 * new cell paragraph, which it names pending, names its blocks after that name.
 */
export function mintedOf(
  ops: readonly { readonly op: DocOp; readonly change: number }[],
  receipts: readonly Applied[],
): Minted {
  const asked = receipts.flatMap((r) => r.asked);
  const out = new Map<string, AnchorId>();
  const texts = new Map(
    asked.flatMap((a) =>
      (a.blocks ?? []).flatMap((b) => ("text" in b ? [[b.anchor, b.text] as const] : [])),
    ),
  );
  ops.forEach((x, i) => {
    const op = x.op;
    // A set_section's made paragraphs follow its anchor, in its make order (session/docx/receipt.ts).
    if (op.op === "set_section")
      (op.make ?? []).forEach((_, j) => {
        const a = asked[i]?.anchors[j + 1];
        if (a !== undefined) out.set(`@${x.change}.${j}`, a);
      });
    if (op.op !== "insert_blocks") return;
    const anchors = asked[i]?.anchors ?? [];
    if (isPending(op.anchor)) {
      anchors.forEach((a, j) => out.set(`${op.anchor}.${j}`, a));
      return;
    }
    anchors.forEach((a, j) => out.set(`@${x.change}.${j}`, a));
    rowsOf(asked[i], x.op).forEach((cells, r) =>
      cells.forEach((paras, k) => {
        const first = paras[0];
        if (first !== undefined) out.set(`@${x.change}.r${r}c${k}`, first);
      }),
    );
  });
  return { anchors: out, texts };
}

const FIELDS = /⟦field [^⟦⟧]*⟧/gu;

/** A quote of a block with each of its fields showing what it shows in `text`, the block's own now. */
function asNamed(op: DocOp, text: string | undefined): DocOp {
  if (op.op !== "replace_text" || text === undefined) return op;
  const [was, now] = [op.expect.match(FIELDS) ?? [], text.match(FIELDS) ?? []];
  if (was.length !== now.length) return op;
  const names = new Map(was.map((x, k) => [x, now[k] ?? x] as const));
  const shown = (words: string): string => words.replace(FIELDS, (x) => names.get(x) ?? x);
  return { ...op, expect: shown(op.expect), replace: shown(op.replace) };
}

/** A batch with each made block's anchor filled in; an anchor not yet made stays as written. */
export function resolved(batch: OpBatch, { anchors, texts }: Minted): OpBatch {
  const at = (a: AnchorId): AnchorId => anchors.get(a) ?? a;
  const filled = (op: DocOp): DocOp => {
    const now = reanchored(op, at);
    return asNamed(now, "anchor" in now ? texts.get(now.anchor) : undefined);
  };
  return { ...batch, ops: batch.ops.map((op) => (hasPending(op) ? filled(op) : op)) };
}
