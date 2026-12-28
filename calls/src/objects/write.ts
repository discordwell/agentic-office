// The typed edits written: each as operations of the engine on the draft that the save of the text edits left, in one
// batch, so that the checks of the file as it is given back see them with the rest.
import type { Applied, Refused as NotApplied } from "@agentic-office/contracts";
import { reasonLines } from "@agentic-office/contracts/results";
import type { AnchorId, CallId, DocOp } from "@agentic-office/types";
import type { Layout } from "../layout.ts";
import { problemSaid } from "../said.ts";
import type { Session } from "../session.ts";
import type { Refusal } from "../types.ts";
import type { Asked, Bytes } from "./asked.ts";

/** An operation, and the edit it comes from. */
interface Op {
  readonly op: DocOp;
  readonly edit: number;
}
export interface Wrote {
  readonly ok: true;
  readonly receipts: readonly Applied[];
  /** The edit that made or changed a block. */
  readonly by: ReadonlyMap<AnchorId, number>;
}

/** Where a new object goes: beside a block of the draft. */
export type PlaceOf = (asked: Extract<Asked, { k: "new_picture" }>) => { readonly where: "before" | "after"; readonly anchor: AnchorId };

function opsOf(s: Session, a: Asked, placeOf: PlaceOf): Op[] {
  const files = (b: Bytes) => ({ image: s.bring(b.image), ...(b.svg === null ? {} : { svg: s.bring(b.svg) }) });
  const size = { ...(a.width === undefined ? {} : { width: a.width }) };
  if (a.k === "new_picture") {
    const picture = { ...files(a.bytes), alt: a.alt, ...size };
    return [{ edit: a.edit, op: { op: "insert_blocks", ...placeOf(a), blocks: [{ picture }] } }];
  }
  const { anchor, nth } = a.of;
  const sized = a.bytes !== null || a.width !== undefined || a.height !== undefined;
  const drawn = { ...(a.bytes === null ? {} : files(a.bytes)), ...size, ...(a.height === undefined ? {} : { height: a.height }) };
  return [
    ...(sized ? [{ edit: a.edit, op: { op: "set_picture" as const, anchor, picture: nth, ...drawn } }] : []),
    ...(a.alt === undefined ? [] : [{ edit: a.edit, op: { op: "set_alt" as const, anchor, picture: nth, text: a.alt } }]),
  ];
}

const reasonOf = (r: NotApplied, layout: Layout): Omit<Refusal, "edit"> => {
  const said = reasonLines(r.reason)[0]?.text ?? r.reason.code;
  const problem = { code: "core" as const, at: null, reason: r.reason, capability: null, said, wrote: null, instead: null };
  return { code: r.reason.code, said: problemSaid(problem, [], layout.lines) };
};

/** `asked` written on the session's draft, or why the first that cannot be is not. */
export async function writeObjects(
  s: Session,
  layout: Layout,
  asked: readonly Asked[],
  placeOf: PlaceOf,
  call: CallId,
): Promise<Wrote | { readonly ok: false; readonly refused: readonly Refusal[] }> {
  const ops = asked.flatMap((a) => opsOf(s, a, placeOf));
  const apply = async (some: readonly Op[]): Promise<Applied | NotApplied> => {
    const base = s.doc.drafts().find((d) => d.file === s.file)?.draft;
    if (base === undefined) throw new Error("no draft of the file is open");
    const { result } = await s.doc.apply(s.file, { base, ops: some.map((o) => o.op) }, call);
    if (result.outcome === "unknown") throw new Error("a session in this process answered UNKNOWN");
    return result;
  };
  // What is as asked already is no operation: another size of the size a picture has.
  let left: readonly Op[] = ops;
  while (left.length > 0) {
    const r = await apply(left);
    if (r.outcome === "applied") return { ok: true, receipts: [r], by: byOf(r, left) };
    const { reason } = r;
    if (reason.code === "no_change" && left[reason.index] !== undefined) {
      left = left.filter((_, k) => k !== reason.index);
      continue;
    }
    if (left.length === 1) return { ok: false, refused: [{ edit: left[0]?.edit ?? null, ...reasonOf(r, layout) }] };
    // The refusal names no operation: each goes alone until the one that fails, in a draft that is given up.
    for (const one of left) {
      const alone = await apply([one]);
      if (alone.outcome === "refused" && alone.reason.code !== "no_change")
        return { ok: false, refused: [{ edit: one.edit, ...reasonOf(alone, layout) }] };
    }
    return { ok: false, refused: [{ edit: null, ...reasonOf(r, layout) }] };
  }
  return { ok: true, receipts: [], by: new Map() };
}

function byOf(r: Applied, ops: readonly Op[]): Map<AnchorId, number> {
  const out = new Map<AnchorId, number>();
  r.asked.forEach((a, k) => {
    const { op, edit } = ops[k] ?? {};
    if (op === undefined || edit === undefined) return;
    for (const anchor of op.op === "insert_blocks" ? a.anchors : "anchor" in op ? [op.anchor] : []) out.set(anchor, edit);
  });
  return out;
}
