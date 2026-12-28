// The draft of a call as its typed edits write it: batches of the engine's operations, each operation from one edit,
// with what they wrote kept for the changes and the notes. A refusal is of the edit whose operation it is.
import type { Applied, Refused as NotApplied, RefusalReason } from "@agentic-office/contracts";
import { reasonLines } from "@agentic-office/contracts/results";
import type { AnchorId, CallId, DocOp } from "@agentic-office/types";
import type { Layout } from "../layout.ts";
import { problemSaid } from "../said.ts";
import type { Session } from "../session.ts";
import type { Refusal } from "../types.ts";
import { listRefused } from "./asked-lists.ts";

/** An operation, and the edit it comes from. */
export interface Op {
  readonly op: DocOp;
  readonly edit: number;
}

/** An edit that the engine does not write: the whole draft is given up. */
export class Unwritten extends Error {
  readonly refusal: Refusal;
  constructor(refusal: Refusal) {
    super(refusal.said);
    this.refusal = refusal;
  }
}

export class Draft {
  readonly receipts: Applied[] = [];
  /** The edits that made or changed a block, and all that wrote anything. */
  readonly by: Map<AnchorId, readonly number[]> = new Map();
  readonly wrote: Set<number> = new Set();
  /** The edit that gave a section its page, by the block that named the section. */
  readonly pages: Map<AnchorId, number> = new Map();
  /** The edit that made or changed a style, by its name in small letters. */
  readonly styles: Map<string, number> = new Map();
  readonly #s: Session;
  readonly #layout: Layout;
  readonly #call: CallId;

  constructor(s: Session, layout: Layout, call: CallId) {
    this.#s = s;
    this.#layout = layout;
    this.#call = call;
  }

  /** The edit had a part in this block. */
  mark(block: AnchorId, edit: number): void {
    this.by.set(block, [...(this.by.get(block) ?? []), edit].sort((a, b) => a - b));
  }

  /** The operations written in one batch, and the anchors each one's receipt names; none for one that changes nothing. */
  async write(ops: readonly Op[]): Promise<ReadonlyMap<Op, readonly AnchorId[]>> {
    let left = ops;
    while (left.length > 0) {
      const r = await this.#apply(left);
      if (r.outcome === "applied") return this.#written(r, left);
      const { reason } = r;
      // What is as asked already is no operation: another size of the size a picture has.
      if (reason.code !== "no_change" || left[reason.index] === undefined) throw await this.#unwritten(r, left);
      left = left.filter((_, k) => k !== reason.index);
    }
    return new Map();
  }

  async #apply(ops: readonly Op[]): Promise<Applied | NotApplied> {
    const { doc, file } = this.#s;
    const base = doc.drafts().find((d) => d.file === file)?.draft;
    if (base === undefined) throw new Error("no draft of the file is open");
    const { result } = await doc.apply(file, { base, ops: ops.map((o) => o.op) }, this.#call);
    if (result.outcome === "unknown") throw new Error("a session in this process answered UNKNOWN");
    return result;
  }

  #written(r: Applied, ops: readonly Op[]): ReadonlyMap<Op, readonly AnchorId[]> {
    this.receipts.push(r);
    for (const { edit } of ops) this.wrote.add(edit);
    const out = new Map(ops.map((o, k) => [o, r.asked[k]?.anchors ?? []] as const));
    for (const [{ op, edit }, anchors] of out)
      if (op.op === "set_section") {
        if (op.make === undefined && op.own === undefined) this.pages.set(op.anchor, edit);
      } else if (op.op !== "make_style" && !(op.op === "set_paragraph" && op.ofStyle !== undefined))
        for (const a of op.op === "insert_blocks" ? anchors : "anchor" in op ? [op.anchor] : [])
          // A chart is written after the pictures, whichever edit is first.
          this.mark(a, edit);
    return out;
  }

  /** A refusal names no operation: each goes alone until the one that fails. */
  async #unwritten(r: NotApplied, ops: readonly Op[]): Promise<Unwritten> {
    for (const one of ops.length > 1 ? ops : []) {
      const alone = await this.#apply([one]);
      if (alone.outcome === "refused" && alone.reason.code !== "no_change") return this.#refusal(alone, one);
    }
    return this.#refusal(r, ops.length === 1 ? (ops[0] ?? null) : null);
  }

  #refusal({ reason }: NotApplied, of: Op | null): Unwritten {
    const edit = of?.edit ?? null;
    if (reason.code === "contents_refused" && of !== null) return new Unwritten({ edit, ...listRefused(reason, of.op, this.#layout) });
    return new Unwritten({ edit, ...notWritten(reason, this.#layout) });
  }
}

/** Why the engine did not write an operation, as a caller is told it. */
export function notWritten(reason: RefusalReason, { lines }: Layout): Pick<Refusal, "code" | "said"> {
  const said = reasonLines(reason)[0]?.text ?? reason.code;
  const problem = { code: "core" as const, at: null, reason, capability: null, said, wrote: null, instead: null };
  return { code: reason.code, said: problemSaid(problem, [], lines) };
}
