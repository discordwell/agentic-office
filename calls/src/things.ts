// Edits of a thing the file holds, and of no line's words: a comment, a field of a form. Each becomes operations of ao's core on the file as
// the call's other edits leave it, written through the door that a save writes by.
import type { Applied, OpBatch, RefusalReason } from "@agentic-office/contracts";
import { DEFAULT_LIMITS, formFields, openPackage, type FormField } from "@agentic-office/service/core";
import type { AnchorId, CallId, DocOp } from "@agentic-office/types";
import type { Numbered } from "./change.ts";
import { columnAsked } from "./columns.ts";
import { askedKey, commentAsked, type AskedOf } from "./comments.ts";
import { fieldAsked } from "./fields.ts";
import { fieldsFilled, placeAsked, placesNamed } from "./places.ts";
import { itemAsked } from "./repeats.ts";
import type { Written } from "./edits.ts";
import type { Laid, Layout } from "./layout.ts";
import { reasonOf } from "./said.ts";
import type { Session } from "./session.ts";
import type { CommentKind, Refusal } from "./types.ts";

const CALL = "things" as CallId;

/** The file as the call's other edits have left it. */
export interface Now extends Pick<Session["folder"], "blockOf" | "rowsOf" | "listing"> {
  /** Whether one of them takes the line out, though it may stand in a tracked file still. */
  takenOut(line: Laid): boolean;
  /** The file as the call has written it so far. */
  draft(): DraftNow;
  /** A field of such a line as those words leave it; undefined for a field of any other line. */
  reworded(line: Laid, key: string): FormField | undefined;
}
export type Fault = Pick<Refusal, "code" | "said">;
/** The file as the call has written it so far, with the names its session gives its blocks. */
export type DraftNow = Pick<Layout, "doc" | "anchorAt">;

/** What one edit asks of a thing on a line. */
export interface Asks {
  readonly line: Laid;
  /** The thing it is about, and the one that holds it, as an answer's comment does; null for a new one. */
  readonly of: { readonly thing: string; readonly within: string } | null;
  readonly does: "adds" | "rewords" | "settles" | "removes" | "fills" | "widens" | "narrows" | "repeats" | "drops";
  /** The lines whose words it changes, where those are more than its own. */
  readonly lines?: readonly Laid[];
  /** The data a field is tied to, and what that takes with its value. */
  readonly tied?: { readonly key: string; readonly held: string };
  /** What a note says of the file as it was found, and the line it says it of. */
  readonly found?: { readonly said: string; readonly line: Laid };
  /** What a note says of data that keeps its old words. */
  readonly unread?: string;
  /** What a note says of a tracked call, for a change Word keeps no revision of. */
  readonly untracked?: string;
  /** What a note says of a new item that shows some of the old one's still. */
  readonly kept?: string;
  /** What a note says of a tracked call whose change cannot be decided without an earlier one. */
  readonly together?: string;
  /** Its operations; none where the file has already what it asks for, "done" where another edit of the call gave it that. */
  readonly ops: (now: Now) => readonly DocOp[] | "done" | Fault;
  /** Why a refusal of its operation holds this edit up; undefined for what the refusal says itself. */
  readonly why?: (reason: RefusalReason) => string | undefined;
  /** What it does besides, with the fields, once its own operations are written. */
  readonly then?: (draft: DraftNow) => readonly DocOp[] | Fault;
  /** Things that go with what it takes out, as the fields of an item. */
  readonly takes?: ReadonlySet<string>;
}
export interface Thing extends Asks {
  readonly edit: number;
  /** An edit before it gives its data the same value, and it with that. */
  readonly echoes: boolean;
}

/** The edits that ask something of a thing, read, and those left, which are of lines. */
export function thingsIn(edits: Numbered, before: Layout, author: string): { readonly things: Thing[]; readonly refused: Refusal[]; readonly left: Numbered } {
  const [things, refused, left]: [Thing[], Refusal[], [number, unknown][]] = [[], [], []];
  for (const [edit, given] of edits) {
    const e = typeof given === "object" && given !== null ? (given as Readonly<Record<string, unknown>>) : {};
    const place = placeAsked(e);
    if (place !== null) {
      const on = placesNamed(before, place);
      const fields = "code" in on ? on : fieldsFilled(before, place, on);
      if (fields !== null && "code" in fields) refused.push({ edit, ...fields });
      else {
        if (fields !== null) things.push({ ...fields, edit, echoes: false });
        if (!("code" in on) && on.some((p) => p.place !== "field")) left.push([edit, given]);
      }
      continue;
    }
    const asks = commentAsked(e, before, author) ?? fieldAsked(e, before) ?? columnAsked(e, before, author) ?? itemAsked(e, edit, before, edits.some(([, x]) => typeof x === "object" && x !== null && "itemAfter" in x));
    if (asks === null) left.push([edit, given]);
    else if ("code" in asks) refused.push({ edit, ...asks });
    else if (things.some((x) => clash(x, asks))) refused.push({ edit, code: "thing_named_twice", said: `Another edit asks the same or the opposite of ${asks.of?.thing} already.` });
    else {
      const { tied } = asks;
      const same = tied === undefined ? undefined : things.find((x) => x.tied?.key === tied.key);
      if (same !== undefined && same.tied?.held !== tied?.held)
        refused.push({ edit, code: "thing_named_twice", said: `Another edit gives ${same.of?.thing}, which is tied to the same data as ${asks.of?.thing}, another value already: Word shows one value in both.` });
      else things.push({ ...asks, edit, echoes: same !== undefined });
    }
  }
  return { things, refused, left };
}

/** Whether two edits cannot both stand: they ask the same of one thing, or one takes out what the other is about. */
const clash = (a: Asks, b: Asks): boolean =>
  a.of !== null &&
  b.of !== null &&
  (a.takes?.has(b.of.thing) === true || b.takes?.has(a.of.thing) === true ||
    (a.does === "removes" && (a.of.thing === b.of.thing || a.of.thing === b.of.within)) ||
    (b.does === "removes" && (b.of.thing === a.of.thing || b.of.thing === a.of.within)) ||
    (a.does === b.does && a.does !== "adds" && a.does !== "widens" && a.does !== "repeats" && a.of.thing === b.of.thing));

export type ThingsWritten =
  | {
      readonly ok: true;
      readonly receipts: readonly Applied[];
      /** The edits that changed something, those of comments by what each did, and the line whose words one changed. */
      readonly did: ReadonlySet<number>;
      readonly notes: readonly LineNote[];
      readonly asked: AskedOf;
      readonly lines: ReadonlyMap<Laid, readonly number[]>;
      readonly by: ReadonlyMap<AnchorId, readonly number[]>;
      readonly widths: ReadonlySet<Laid>;
      readonly recounts: boolean;
    }
  | { readonly ok: false; readonly refused: readonly Refusal[] };

/** What a note says, by the block it is on. */
export interface LineNote {
  readonly code: string;
  readonly anchor: AnchorId;
  readonly said: string;
}
const widened = ({ notes }: Applied): LineNote[] =>
  notes.flatMap((n) => (n.note !== "thread_moved" ? [] : [{
    code: "comment_reaches",
    anchor: n.anchor,
    said: `The words this comment is on are struck, and Word shows no comment on struck words alone: it reaches "${n.words}" beside them as well now, so that it is seen.`,
  }]));

/** The change an operation makes of a comment. */
function kindOf(op: DocOp): CommentKind | null {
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
export async function thingsWritten(s: Session, things: readonly Thing[], before: Layout, asked: Pick<Written, "removed" | "named"> | null, tracked: boolean): Promise<ThingsWritten> {
  const done = { receipts: [] as Applied[], did: new Set<number>(), asked: new Map<string, number>(), lines: new Map<Laid, readonly number[]>(), notes: [] as LineNote[], by: new Map<AnchorId, readonly number[]>(), widths: new Set<Laid>(), recounts: false };
  // A comment names words as the other edits leave them, those a field shows among them. A column that goes may hold the
  // cell that a new one is put beside, and a new item's rows take a cell of a new column. Each column is counted in the table as the one before left it, and of two at one
  // place the last goes in first, so that they stand as they were given.
  const of = (...does: readonly Asks["does"][]): Thing[] => things.filter((x) => does.includes(x.does));
  const alone = (some: readonly Thing[]): Thing[][] => some.map((x) => [x]);
  const phases = [...alone(of("repeats").reverse()), ...alone(of("widens").reverse()), ...alone(of("narrows")), ...alone(of("drops")), "fills" as const, of("adds", "rewords", "settles", "removes")];
  for (const phase of phases) {
    if (phase.length > 0 && done.receipts.length > 0) await s.folder.relaid();
    const some = phase === "fills" ? [...of("fills"), ...fillsAfter(s, of("repeats"))] : phase;
    const refused = await phaseWritten(s, some, before, asked, tracked, done);
    if (refused.length > 0) return { ok: false, refused };
  }
  return { ok: true, ...done };
}

function draftNow(s: Session): DraftNow {
  const [state] = s.doc.states();
  if (state === undefined) throw new Error("the session has no draft of the file");
  const names = new Map(state.anchors.entries.map((e) => [`${e.scope} ${e.path.join()}`, e.anchor] as const));
  return { doc: state.doc, anchorAt: (scope, path) => names.get(`${scope} ${path.join()}`) };
}

/** What new items take, as fields of the draft that has them. */
function fillsAfter(s: Session, things: readonly Thing[]): Thing[] {
  if (things.length === 0) return [];
  const now = draftNow(s);
  return things.flatMap(({ line, of, edit, echoes, then }) => (then === undefined ? [] : [{ line, of, edit, echoes, does: "fills" as const, lines: [], ops: () => then(now) }]));
}

interface Done {
  readonly receipts: Applied[];
  readonly did: Set<number>;
  readonly asked: Map<string, number>;
  readonly lines: Map<Laid, readonly number[]>;
  readonly notes: LineNote[];
  /** The blocks that an edit put in, and the tables' own lines whose columns came or went. */
  readonly by: Map<AnchorId, readonly number[]>;
  readonly widths: Set<Laid>;
  /** Cells or items came or went, whose paragraphs a list may have numbered. */
  recounts: boolean;
}

/** The fields of the file as the call has left it so far. */
function fieldsNow(s: Session): readonly FormField[] {
  const draft = s.doc.drafts().find((d) => d.file === s.file);
  const now = draft === undefined ? null : openPackage(draft.save(), DEFAULT_LIMITS);
  return now?.ok === true ? formFields(now.doc) : [];
}

async function phaseWritten(s: Session, things: readonly Thing[], before: Layout, asked: Pick<Written, "removed" | "named"> | null, tracked: boolean, done: Done): Promise<readonly Refusal[]> {
  const refused: Refusal[] = [];
  const all: { readonly edit: number; readonly op: DocOp }[] = [];
  let fields: readonly FormField[] | undefined;
  const now: Now = {
    ...s.folder,
    draft: () => draftNow(s),
    takenOut: (line) => asked?.removed.has(line) === true,
    reworded: (line, key) => (asked?.named.has(line) === true ? (fields ??= fieldsNow(s)).find((f) => f.key === key) : undefined),
  };
  for (const { edit, ops, does, line, lines, of, untracked, together, kept, unread, echoes, found } of things) {
    const made = echoes ? [] : ops(now);
    if (made === "done") {
      done.did.add(edit);
      continue;
    }
    if ("code" in made) {
      refused.push({ edit, ...made });
      continue;
    }
    all.push(...made.map((op) => ({ edit, op })));
    if (made.length > 0) done.did.add(edit);
    // A comment that went with its line is gone as this edit asks too.
    else if (does === "removes" && of !== null) {
      done.asked.set(askedKey("uncommented", of.thing), edit);
      done.did.add(edit);
    }
    if (echoes) done.did.add(edit);
    if (kept !== undefined && made.length > 0) done.notes.push({ code: "item_kept", anchor: line.line, said: kept });
    if (tracked && together !== undefined) done.notes.push({ code: "decided_together", anchor: line.line, said: together });
    if (made.length > 0 && (does === "widens" || does === "narrows")) done.widths.add(line);
    if (made.length > 0 && (does === "widens" || does === "narrows" || does === "repeats" || does === "drops")) done.recounts = true;
    for (const l of made.length === 0 ? [] : (lines ?? [])) done.lines.set(l, [...(done.lines.get(l) ?? []), edit]);
    if (does !== "fills" || (made.length === 0 && !echoes)) continue;
    if (found !== undefined && !echoes) done.notes.push({ code: "data_differed", anchor: found.line.line, said: found.said });
    if (lines === undefined && !done.lines.has(line)) done.lines.set(line, [edit]);
    if (unread !== undefined) done.notes.push({ code: "data_unread", anchor: line.line, said: unread });
    if (tracked && untracked !== undefined) done.notes.push({ code: "not_tracked", anchor: line.line, said: untracked });
  }
  if (refused.length > 0) return refused;
  const batchOf = (ops: readonly { readonly op: DocOp }[]): OpBatch => {
    const draft = s.doc.drafts().find((d) => d.file === s.file)?.draft;
    if (draft === undefined) throw new Error("the session has no draft of the file");
    return { base: draft, ops: ops.map((x) => x.op) };
  };
  const apply = async (ops: typeof all): Promise<RefusalReason | null> => {
    const { result } = await s.doc.apply(s.file, batchOf(ops), CALL);
    if (result.outcome === "unknown") throw new Error("a session in this process answered UNKNOWN");
    if (result.outcome === "refused") return result.reason;
    done.receipts.push(result);
    done.notes.push(...widened(result));
    const [only] = ops;
    if (ops.length === 1 && only?.op.op === "repeat_item") for (const u of result.changed) if (u.change === "inserted") done.by.set(u.anchor, [only.edit]);
    result.asked.forEach((a, k) => {
      const x = ops[k];
      const kind = x === undefined ? null : kindOf(x.op);
      for (const id of a.evidence.kept) if (x !== undefined && kind !== null) done.asked.set(askedKey(kind, id), x.edit);
    });
    return null;
  };
  const no = (at: number, reason: RefusalReason): Refusal[] => {
    const edit = all[at]?.edit ?? null;
    const said = things.find((x) => x.edit === edit)?.why?.(reason);
    return [{ edit, ...reasonOf(reason, before.lines), ...(said === undefined ? {} : { said }) }];
  };
  // One batch reads the file once. Where that is refused, each alone tells which edit is at fault, and those that no
  // batch takes together are written one after the other.
  const reason = all.length === 0 ? null : await apply(all);
  if (reason === null) return [];
  if (all.length === 1) return no(0, reason);
  const tried = await s.doc.trial(s.file, all.map((x) => batchOf([x])), CALL);
  for (const [k, r] of tried.entries()) if (r.outcome === "refused") return no(k, r.reason);
  for (const [k, x] of all.entries()) {
    const why = await apply([x]);
    if (why !== null) return no(k, why);
  }
  return [];
}
