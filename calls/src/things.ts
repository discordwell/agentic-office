// Edits of a thing the file holds, and of no line's words: a comment, a field of a form. Each becomes operations of ao's core on the file as
// the call's other edits leave it, written through the door that a save writes by.
import type { Applied, OpBatch, RefusalReason } from "@agentic-office/contracts";
import type { AnchorId, CallId, DocOp } from "@agentic-office/types";
import type { Numbered } from "./change.ts";
import { askedKey, commentAsked, type AskedOf } from "./comments.ts";
import { fieldAsked } from "./fields.ts";
import type { Laid, Layout } from "./layout.ts";
import { reasonOf } from "./said.ts";
import type { Session } from "./session.ts";
import type { CommentChange, Refusal } from "./types.ts";

const CALL = "things" as CallId;

/** The file as the call's other edits have left it. */
export interface Now extends Pick<Session["folder"], "blockOf" | "listing"> {
  /** Whether one of them takes the line out, though it may stand in a tracked file still. */
  takenOut(line: Laid): boolean;
}
export type Fault = Pick<Refusal, "code" | "said">;

/** What one edit asks of a thing on a line. */
export interface Asks {
  readonly line: Laid;
  /** The thing it is about, and the one that holds it, as an answer's comment does; null for a new one. */
  readonly of: { readonly thing: string; readonly within: string } | null;
  readonly does: "adds" | "rewords" | "settles" | "removes" | "fills";
  /** Its operations; none where the file has already what it asks for. */
  readonly ops: (now: Now) => readonly DocOp[] | Fault;
}
export interface Thing extends Asks {
  readonly edit: number;
}

/** The edits that ask something of a thing, read, and those left, which are of lines. */
export function thingsIn(edits: Numbered, before: Layout, author: string): { readonly things: Thing[]; readonly refused: Refusal[]; readonly left: Numbered } {
  const [things, refused, left]: [Thing[], Refusal[], [number, unknown][]] = [[], [], []];
  for (const [edit, given] of edits) {
    const e = typeof given === "object" && given !== null ? (given as Readonly<Record<string, unknown>>) : {};
    const asks = commentAsked(e, before, author) ?? fieldAsked(e, before);
    if (asks === null) left.push([edit, given]);
    else if ("code" in asks) refused.push({ edit, ...asks });
    else if (things.some((x) => clash(x, asks))) refused.push({ edit, code: "thing_named_twice", said: `Another edit asks the same or the opposite of ${asks.of?.thing} already.` });
    else things.push({ ...asks, edit });
  }
  return { things, refused, left };
}

/** Whether two edits cannot both stand: they ask the same of one thing, or one takes out what the other is about. */
const clash = (a: Asks, b: Asks): boolean =>
  a.of !== null &&
  b.of !== null &&
  ((a.does === "removes" && (a.of.thing === b.of.thing || a.of.thing === b.of.within)) ||
    (b.does === "removes" && (b.of.thing === a.of.thing || b.of.thing === a.of.within)) ||
    (a.does === b.does && a.does !== "adds" && a.of.thing === b.of.thing));

export type ThingsWritten =
  | {
      readonly ok: true;
      readonly receipts: readonly Applied[];
      /** The edits that changed something, those of comments by what each did, and the line whose words one changed. */
      readonly did: ReadonlySet<number>;
      readonly notes: readonly WidenedNote[];
      readonly asked: AskedOf;
      readonly lines: ReadonlyMap<Laid, number>;
    }
  | { readonly ok: false; readonly refused: readonly Refusal[] };

/** A comment that reaches on to words beside those it stood on, by the block that lists it. */
export interface WidenedNote {
  readonly anchor: AnchorId;
  readonly said: string;
}
const notesOf = (receipts: readonly Applied[]): WidenedNote[] =>
  receipts.flatMap((r) => r.notes).flatMap((n) => (n.note !== "thread_moved" ? [] : [{
    anchor: n.anchor,
    said: `The words this comment is on are struck, and Word shows no comment on struck words alone: it reaches "${n.words}" beside them as well now, so that it is seen.`,
  }]));

/** The change an operation makes of a comment. */
function kindOf(op: DocOp): CommentChange["kind"] | null {
  switch (op.op) {
    case "add_comment":
      return "commented";
    case "reply_comment":
      return "answered";
    case "resolve_comment":
      return op.reopen === true ? "reopened" : "settled";
    case "reword_comment":
      return "reworded";
    case "delete_comment":
      return "uncommented";
    default:
      return null;
  }
}

/** The things' edits written in the session, whose lines are saved. */
export async function thingsWritten(s: Session, things: readonly Thing[], before: Layout, removed: ReadonlySet<Laid>): Promise<ThingsWritten> {
  const refused: Refusal[] = [];
  const all: { readonly edit: number; readonly op: DocOp }[] = [];
  const lines = new Map<Laid, number>();
  const asked = new Map<string, number>();
  const now: Now = { ...s.folder, takenOut: (line) => removed.has(line) };
  for (const { edit, ops, does, line, of } of things) {
    const made = ops(now);
    // A comment that went with its line is gone as this edit asks too.
    if (does === "removes" && of !== null && !("code" in made) && made.length === 0) asked.set(askedKey("uncommented", of.thing), edit);
    if ("code" in made) refused.push({ edit, ...made });
    else all.push(...made.map((op) => ({ edit, op })));
    if (does === "fills" && !("code" in made) && made.length > 0 && !lines.has(line)) lines.set(line, edit);
  }
  if (refused.length > 0) return { ok: false, refused };
  const receipts: Applied[] = [];
  const batchOf = (ops: readonly { readonly op: DocOp }[]): OpBatch => {
    const draft = s.doc.drafts().find((d) => d.file === s.file)?.draft;
    if (draft === undefined) throw new Error("the session has no draft of the file");
    return { base: draft, ops: ops.map((x) => x.op) };
  };
  const apply = async (ops: typeof all): Promise<RefusalReason | null> => {
    const { result } = await s.doc.apply(s.file, batchOf(ops), CALL);
    if (result.outcome === "unknown") throw new Error("a session in this process answered UNKNOWN");
    if (result.outcome === "refused") return result.reason;
    receipts.push(result);
    result.asked.forEach((a, k) => {
      const x = ops[k];
      const kind = x === undefined ? null : kindOf(x.op);
      for (const id of a.evidence.kept) if (x !== undefined && kind !== null) asked.set(askedKey(kind, id), x.edit);
    });
    return null;
  };
  const no = (at: number, reason: RefusalReason): ThingsWritten => ({ ok: false, refused: [{ edit: all[at]?.edit ?? null, ...reasonOf(reason, before.lines) }] });
  // One batch reads the file once. Where that is refused, each alone tells which edit is at fault, and those that no
  // batch takes together are written one after the other.
  const reason = all.length === 0 ? null : await apply(all);
  const written = (): ThingsWritten => ({ ok: true, receipts, did: new Set([...all.map((x) => x.edit), ...asked.values()]), notes: notesOf(receipts), asked, lines });
  if (reason === null) return written();
  if (all.length === 1) return no(0, reason);
  const tried = await s.doc.trial(s.file, all.map((x) => batchOf([x])), CALL);
  for (const [k, r] of tried.entries()) if (r.outcome === "refused") return no(k, r.reason);
  for (const [k, x] of all.entries()) {
    const why = await apply([x]);
    if (why !== null) return no(k, why);
  }
  return written();
}
