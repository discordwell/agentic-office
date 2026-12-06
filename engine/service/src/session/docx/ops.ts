// A write tool's parsed input as the core's operations: each anchor checked against the grammar (anchors.ts),
// each text read in the notation when the arm shows marks (notation.ts), an edit with no anchor found by its text (T1,
// by-text.ts), and an expect that occurs once loses its unneeded occurrence.
import type {
  CommentInput,
  CommentItem,
  DeleteInput,
  DocState,
  EditInput,
  EditInputByText,
  EditItemByText,
  FillInput,
  FormatInput,
  InsertInput,
  OpBatch,
  ReceiptNote,
  RefusalReason,
  RevertInput,
  ReviewInput,
  WriteTool,
} from "@agentic-office/contracts";
import { foldMap } from "@agentic-office/contracts/fold";
import type { Given } from "@agentic-office/contracts/marks";
import type { AnchorId, DocOp, DraftRev, NewBlock, OpId } from "@agentic-office/types";
import { byAnchor, shownStories } from "../../core/checks/index.ts";
import { wellFormed } from "./anchors.ts";
import type { Found } from "./by-text.ts";
import { fillOps } from "./fill-input.ts";
import { formatIssue, formatOp } from "./format-input.ts";
import { AS_SENT, type Notation } from "./notation.ts";
import { reviewOp } from "./review-input.ts";
import { CALLER_PATHS } from "./terms.ts";

export type WriteInput =
  | EditInput
  | EditInputByText
  | InsertInput
  | DeleteInput
  | RevertInput
  | ReviewInput
  | CommentInput
  | FillInput
  | FormatInput;
export type Converted =
  | {
      readonly ok: true;
      readonly batch: OpBatch;
      readonly notes: readonly ReceiptNote[];
      /** The path of a core issue's field as the caller sent it. Absent: the core's "ops[i]". */
      readonly path?: (core: string) => string;
    }
  | { readonly ok: false; readonly reason: RefusalReason };

class Malformed extends Error {
  readonly reason: RefusalReason;
  constructor(reason: RefusalReason) {
    super(reason.code);
    this.reason = reason;
  }
}

/** A text the notation reads, or its invalid_input, thrown. */
function read<T>(g: Given<T>): T {
  if (!g.ok) throw new Malformed({ code: "invalid_input", issues: [g.issue] });
  return g.value;
}

// Only the grammar here: the core finds a well-formed target, after a repeat's replay has had its chance.
function anchorOf(state: DocState, text: string): AnchorId {
  const r = wellFormed(state, text);
  if (r.ok) return r.anchor;
  throw new Malformed(r.reason);
}

function count(hay: string, needle: string): number {
  if (needle === "") return 0;
  let n = 0;
  for (let at = hay.indexOf(needle); at !== -1; at = hay.indexOf(needle, at + 1)) n++;
  return n;
}

/** Drops an occurrence the block does not need: its expect occurs there once. */
function occurrenceRepaired(
  state: DocState,
  op: DocOp,
  index: number,
  notes: ReceiptNote[],
): DocOp {
  if (op.op !== "replace_text" || op.occurrence === undefined) return op;
  const text = byAnchor(shownStories(state) ?? []).get(op.anchor)?.text;
  if (text === undefined) return op;
  const n =
    op.exact === true
      ? count(text, op.expect)
      : count(foldMap(text).folded, foldMap(op.expect).folded);
  if (n !== 1) return op;
  notes.push({
    note: "input_repaired",
    field: `edits[${index}].occurrence`,
    from: String(op.occurrence),
    to: "",
    rule: "occurrence_unneeded",
  });
  const { occurrence: _drop, ...rest } = op;
  return rest;
}

/** The fields each comment action takes, beside action and anchor. */
const COMMENT_FIELDS: { readonly [K in CommentItem["action"]]: readonly (keyof CommentItem)[] } = {
  add: ["expect", "text", "occurrence"],
  reply: ["comment", "text", "occurrence"],
  resolve: ["comment", "occurrence"],
};
const REQUIRED: { readonly [K in CommentItem["action"]]: readonly (keyof CommentItem)[] } = {
  add: ["expect", "text"],
  reply: ["comment", "text"],
  resolve: ["comment"],
};

/** A field the action needs and lacks, or one it does not take: a reply and a resolve are two items. */
function commentIssue(c: CommentItem, k: number): RefusalReason | null {
  const missing = REQUIRED[c.action].find((f) => c[f] === undefined || c[f] === "");
  const extra = (["expect", "comment", "text"] as const).find(
    (f) => c[f] !== undefined && !COMMENT_FIELDS[c.action].includes(f),
  );
  const field = missing ?? extra;
  if (field === undefined) return null;
  return {
    code: "invalid_input",
    issues: [
      {
        path: `comments[${k}].${field}`,
        problem:
          missing === undefined
            ? `${c.action} takes no ${field}`
            : `${field} is missing or empty, and ${c.action} needs it`,
        expected: `${c.action} with ${REQUIRED[c.action].join(" and ")}`,
        didYouMean: null,
      },
    ],
  };
}

function commentOp(a: (text: string) => AnchorId, c: CommentItem, k: number, n: Notation): DocOp {
  const problem = commentIssue(c, k);
  if (problem !== null) throw new Malformed(problem);
  const occurrence = c.occurrence === undefined ? {} : { occurrence: c.occurrence };
  switch (c.action) {
    case "add":
      return {
        op: "add_comment",
        anchor: a(c.anchor),
        expect: read(n.quote(c.expect ?? "", `comments[${k}].expect`)),
        ...occurrence,
        text: c.text ?? "",
      };
    case "reply":
      return {
        op: "reply_comment",
        anchor: a(c.anchor),
        comment: c.comment ?? "",
        ...occurrence,
        text: c.text ?? "",
      };
    case "resolve":
      return {
        op: "resolve_comment",
        anchor: a(c.anchor),
        comment: c.comment ?? "",
        ...occurrence,
      };
  }
}

function editOp(
  e: EditItemByText,
  k: number,
  n: Notation,
  a: (text: string) => AnchorId,
  found: (e: EditItemByText, index: number) => AnchorId,
): DocOp {
  const text = read(n.edit(e, k));
  return {
    op: "replace_text",
    anchor: e.anchor === undefined ? found({ ...e, expect: text.expect }, k) : a(e.anchor),
    expect: text.expect,
    replace: text.replace,
    ...(text.marks.length === 0 ? {} : { marks: text.marks }),
    ...(e.occurrence === undefined ? {} : { occurrence: e.occurrence }),
    ...(e.exact === undefined ? {} : { exact: e.exact }),
  };
}

function newBlock(
  b: InsertInput["blocks"][number],
  k: number,
  n: Notation,
  a: (text: string) => AnchorId,
): NewBlock {
  const text =
    b.text === undefined ? undefined : read(n.written(b.text, `blocks[${k}].text`, null));
  const at = `blocks[${k}]`;
  const cells = b.cells?.map((c, j) => read(n.cell(c, `${at}.cells[${j}]`)));
  const rows = b.rows?.map((r, j) => r.map((c, m) => read(n.cell(c, `${at}.rows[${j}][${m}]`))));
  const cellMarks = [...(cells ?? []), ...(rows ?? []).flat()].map((c) => c.marks);
  return {
    ...(text === undefined ? {} : { text: text.text }),
    ...(text === undefined || text.marks.length === 0 ? {} : { marks: text.marks }),
    ...(cells === undefined ? {} : { cells: cells.map((c) => c.text) }),
    ...(rows === undefined ? {} : { rows: rows.map((r) => r.map((c) => c.text)) }),
    ...(cellMarks.some((m) => m.length > 0) ? { cellMarks } : {}),
    ...(b.like === undefined ? {} : { like: a(b.like) }),
    ...(b.widths === undefined ? {} : { widths: b.widths }),
    ...(b.tableStyle === undefined ? {} : { tableStyle: b.tableStyle }),
  };
}

function opsOf(
  state: DocState,
  tool: Exclude<WriteTool, "doc.fill">,
  input: WriteInput,
  found: (e: EditItemByText, index: number) => AnchorId,
  n: Notation,
): DocOp[] {
  const a = (text: string): AnchorId => anchorOf(state, text);
  switch (tool) {
    case "doc.edit":
      return (input as EditInputByText).edits.map((e, k) => editOp(e, k, n, a, found));
    case "doc.insert": {
      const i = input as InsertInput;
      return [
        {
          op: "insert_blocks",
          where: i.where,
          anchor: a(i.anchor),
          blocks: i.blocks.map((b, k) => newBlock(b, k, n, a)),
        },
      ];
    }
    case "doc.delete":
      return [
        {
          op: "delete_blocks",
          targets: (input as DeleteInput).targets.map((t, k) => ({
            anchor: a(t.anchor),
            expect: read(n.quote(t.expect, `targets[${k}].expect`)),
          })),
        },
      ];
    case "doc.revert":
      return [{ op: "revert_ops", ops: (input as RevertInput).ops.map((n) => n as OpId) }];
    case "doc.review": {
      const r = reviewOp(input as ReviewInput);
      if (!r.ok) throw new Malformed(r.reason);
      return [r.op];
    }
    case "doc.comment":
      return (input as CommentInput).comments.map((c, k) => commentOp(a, c, k, n));
    case "doc.format":
      return (input as FormatInput).formats.map((f, k) => {
        const problem = formatIssue(f, k);
        if (problem !== null) throw new Malformed(problem);
        const expect =
          f.expect === undefined ? {} : { expect: read(n.quote(f.expect, `formats[${k}].expect`)) };
        return formatOp(a, { ...f, ...expect });
      });
  }
}

/**
 * `byText`: how T1's arm finds the block of an edit that names no anchor; only its wire schema lets one through.
 * `notation`: how the texts are read: as sent, or in the notation when the arm shows marks (lineMarks).
 */
export function toBatch(
  state: DocState,
  tool: WriteTool,
  input: WriteInput,
  byText?: (e: EditItemByText, index: number) => Found,
  notation: Notation = AS_SENT,
): Converted {
  let ops: DocOp[];
  let path: ((core: string) => string) | undefined;
  const notes: ReceiptNote[] = [];
  const found = (e: EditItemByText, index: number): AnchorId => {
    if (byText === undefined)
      throw new TypeError("an edit with no anchor passed the control's schema");
    const r = byText(e, index);
    if (!r.ok) throw new Malformed(r.reason);
    notes.push(r.note);
    return r.anchor;
  };
  try {
    if (tool === "doc.fill") {
      const filled = fillOps(state, input as FillInput, (text) => anchorOf(state, text));
      if (!filled.ok) return { ok: false, reason: filled.reason };
      ops = filled.ops;
      path = filled.path;
    } else {
      ops = opsOf(state, tool, input, found, notation);
      path = CALLER_PATHS[tool];
    }
  } catch (error) {
    if (error instanceof Malformed) return { ok: false, reason: error.reason };
    throw error;
  }
  const repaired = ops.map((op, k) => occurrenceRepaired(state, op, k, notes));
  const note = "note" in input ? input.note : undefined;
  const batch: OpBatch = {
    base: input.base as DraftRev,
    ops: repaired,
    ...(note === undefined ? {} : { note }),
  };
  return { ok: true, batch, notes, ...(path === undefined ? {} : { path }) };
}
