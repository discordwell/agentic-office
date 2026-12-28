// The ↳ lines under a document's line: its comments and replies. Each is an operation only when the paired arm can
// send it. A new line that asks for a write the save cannot build
// is refused, never put back: the document never had it. A reject changes the line above it: beside an edit of that
// line it follows the edit, unless the edit changes the rejected words (reject-edit.ts).
import type { PendingChange, ProjectedBlock, ProjectedComment } from "@agentic-office/contracts";
import { pendingLine } from "@agentic-office/contracts/view";
import type { FolderLine, LineAt } from "@agentic-office/contracts/folder";
import type { AnchorId, DocOp, ReplyComment, RevisionKey } from "@agentic-office/types";
import { readAttach, type AttachFact } from "../parse/attach.ts";
import { listedUnder } from "../render/attach.ts";
import { matchText } from "@agentic-office/contracts/marks";
import { authorless, identity, untouched } from "./attach-lines.ts";
import { rewrittenOf } from "./attach-old.ts";
import type { AttachEntry, BaseView } from "./base.ts";
import type { Parts } from "./cells.ts";
import type { Collect } from "./collect.ts";
import { lineText } from "./line.ts";
import { addComment, cannotBuild, holdsIt, newComment, RESTORED, type Asked } from "./new-comment.ts";
import { problem, type Refusal } from "./problems.ts";
import { holderOf as heldIn, rejectTouch } from "./reject-edit.ts";
import { rejectedKeys } from "./rejected-words.ts";
import type { Entry, Seq } from "./seq.ts";

type AttachLine = Extract<FolderLine, { kind: "attach" }>;

function holderOf(
  view: BaseView,
  id: string,
): { readonly block: ProjectedBlock; readonly c: ProjectedComment } | null {
  for (const { block } of view.base.blocks.values())
    for (const c of "comments" in block ? (block.comments ?? []) : []) if (c.key.replace(/^cmt:/u, "") === id) return { block, c };
  return null;
}

/** A thread as its operation names it: by the words of the comment a line numbers, and by the document's key of it. */
const thread = (c: ProjectedComment): Pick<ReplyComment, "comment" | "key"> => ({
  comment: c.text,
  key: c.own ?? c.key,
});

const reviewOf = (p: PendingChange, choice: "accept" | "reject"): DocOp => ({
  op: "review_revisions",
  choice,
  select: { by: "keys", keys: [p.key, ...(p.parts ?? [])] },
});

/**
 * The pending change a turned base line names: the change listed at its place under its line, the `nth` of the lines
 * there that read as it does. Else, as for a line under no block, the first change that reads so.
 */
function reviewOp(
  view: BaseView,
  base: AttachEntry,
  nth: number,
  choice: "accept" | "reject",
): DocOp | null {
  const words = authorless(base.raw);
  const reads = (x: PendingChange): boolean => authorless(pendingLine(x).slice(2)) === words;
  const listed = listedUnder(view.base);
  const owner = base.owner === null ? undefined : view.base.blocks.get(base.owner)?.block;
  // The body's last ↳ lines stand under its end's line, which is no block: the last section's changes.
  const under = base.owner === null ? view.base.end : owner === undefined ? [] : listed(owner);
  const placed = (under ?? []).filter(reads);
  const at = placed[nth];
  if (at !== undefined) return reviewOf(at, choice);
  if (placed.length > 0) return null;
  const was = identity(base.raw);
  for (const { block } of view.base.blocks.values()) {
    const pending = listed(block);
    const p = pending.find((x) => pendingLine(x).slice(2) === was) ?? pending.find(reads);
    if (p !== undefined) return reviewOf(p, choice);
  }
  return null;
}

function resolveOp(view: BaseView, id: string, reopen = false): DocOp | null {
  const held = holderOf(view, id);
  return held === null
    ? null
    : { op: "resolve_comment", anchor: held.block.anchor, ...thread(held.c), ...(reopen ? { reopen } : {}) };
}

/**
 * A base ↳ line the agent turned to accept, reject or resolved, or from resolved to comment, which opens the thread
 * again; any other change is put back. `nth`: how many base
 * lines under its line before it read as it does.
 */
function turned(view: BaseView, line: AttachLine, base: AttachEntry, nth: number): Asked {
  const fact = readAttach(line.raw);
  // Told on each line of that author's (attach-every.ts).
  if (fact.k === "every") return { k: "rides" };
  // A comment made the change it says is a save of its own (cli/src/take.ts), as it is written under its author.
  if (fact.k === "take" && base.raw.startsWith("comment #"))
    return cannotBuild(
      "delete_comment",
      "A comment made into its change is saved on its own: this line stays as you turned it, and a save with no other edit makes the change.",
    );
  // Another author's change set aside in a comment is a save of its own too, as the change keeps its author's date.
  if (fact.k === "leave" && base.raw.startsWith("pending "))
    return cannotBuild(
      "add_comment",
      "A pending change set aside in a comment is saved on its own: this line stays as you turned it, and a save with no other edit makes the comment.",
    );
  const op =
    fact.k === "pending" && fact.verb !== "pending"
      ? reviewOp(view, base, nth, fact.verb)
      : fact.k === "comment" && fact.state === "resolved" && base.raw.startsWith("comment #")
        ? resolveOp(view, fact.id)
        : fact.k === "comment" && fact.state === "comment" && base.raw.startsWith("resolved #")
          ? resolveOp(view, fact.id, true)
          : null;
  return op === null ? RESTORED : { k: "op", op };
}

/** A new reply: to a comment of the document, with no author, since the save writes it as the session's. */
function newReply(
  view: BaseView,
  base: readonly AttachEntry[],
  fact: Extract<AttachFact, { k: "reply" }>,
): Asked {
  const held = holderOf(view, fact.to);
  if (held === null)
    return cannotBuild(
      "reply_comment",
      `There is no comment #${fact.to}; a reply names the number of a comment line.`,
    );
  const author = fact.author;
  if (author === null)
    return {
      k: "op",
      op: { op: "reply_comment", anchor: held.block.anchor, ...thread(held.c), text: fact.text },
    };
  if (base.some((b) => b.raw.startsWith(`reply #${fact.to} by ${author}: `))) return RESTORED;
  return cannotBuild(
    "reply_comment",
    "A reply names no author: the save writes it as yours.",
    `  ↳ reply #${fact.to}: ${fact.text}`,
  );
}

/** A ↳ line the agent wrote: a comment or a reply. `now`: its line. */
function written(
  view: BaseView,
  kept: ReadonlySet<string>,
  line: AttachLine,
  base: readonly AttachEntry[],
  rejected: ReadonlySet<RevisionKey>,
  now?: FolderLine,
  parts?: Parts,
): Asked {
  const fact = readAttach(line.raw);
  if (fact.k === "new_comment")
    return newComment(view, kept, line.owner, fact, rejected, now, parts);
  if (fact.k === "reply") return newReply(view, base, fact);
  return RESTORED;
}

function notExpressible(kind: DocOp["op"]): Refusal {
  const review = kind === "review_revisions";
  return {
    code: "not_expressible",
    capability: review ? "review_accept_reject" : "comment_write",
    said: `A save cannot ${review ? "accept or reject a pending change" : "write a comment"} here; the ↳ line stays as it was.`,
  };
}

function emit(
  asked: Asked,
  line: AttachLine,
  base: AttachEntry | null,
  sw: ReadonlySet<DocOp["op"]>,
  out: Collect,
): void {
  if (asked.k === "rides") return;
  if (asked.k === "restored") {
    out.notes.push({
      note: "attach_restored",
      at: line.at,
      was: base === null ? null : `↳ ${base.raw}`,
      wrote: `↳ ${line.raw}`,
    });
    return;
  }
  const wrote = `  ↳ ${line.raw}`;
  const kind = asked.k === "op" ? asked.op.op : asked.kind;
  if (!sw.has(kind)) {
    const was = base === null ? null : `  ↳ ${base.raw}`;
    out.problems.push(problem(notExpressible(kind), line.at, wrote, was));
    return;
  }
  if (asked.k === "cannot") {
    const r: Refusal = { code: "not_expressible", capability: "comment_write", said: asked.said };
    out.problems.push(problem(r, line.at, wrote, asked.instead));
    return;
  }
  const op = asked.op;
  const anchor = "anchor" in op ? op.anchor : (line.owner ?? ("" as AnchorId));
  out.change(out.key(line.at), { c: "format", anchor, at: line.at, ops: [op] });
}

/** A new ↳ line under a row of a table the save replaces (replace.ts): its cell goes with the old table. */
const REPLACED_ROW: Refusal = {
  code: "not_expressible",
  capability: "comment_write",
  said: "This table is saved as a new one, whose cells are not made yet: save it, then comment on its new row's line.",
};

/**
 * A reject under a line this save also edits: both are written in turn (reject-edit.ts), or, where the edit changes
 * the rejected words, the line is refused with the line to write.
 */
function rejectBesideEdit(
  view: BaseView,
  asked: Asked,
  owner: Entry | undefined,
  rejected: ReadonlySet<RevisionKey>,
  sw: ReadonlySet<DocOp["op"]>,
  out: Collect,
): boolean {
  const op = asked.k === "op" ? asked.op : null;
  if (op?.op !== "review_revisions" || op.choice !== "reject" || !sw.has(op.op)) return false;
  if (owner?.base === undefined || owner.base === null || !out.has(out.key(owner.line.at)))
    return false;
  const key = op.select.by === "keys" ? op.select.keys[0] : undefined;
  const line = owner.line;
  const held = heldIn(view, owner, key, out.cellParts.get(`${line.at.file}:${line.at.line}`));
  const touch = held === null ? null : rejectTouch(held, rejected);
  if (held === null || touch === null) return false;
  const { text } = touch;
  const instead = text === null ? null : lineText(text === "as it was" ? owner.base.line : held.put(text));
  out.problems.push(problem(touch.refusal, line.at, lineText(line), instead));
  return true;
}

/** Whether a ↳ line stands under `line` and above `next`, the line after it. */
export const under = (a: LineAt, line: LineAt, next: LineAt | undefined): boolean =>
  a.file === line.file &&
  a.line > line.line &&
  (next === undefined || next.file !== a.file || next.line > a.line);

/**
 * The new comments under a moved line or a new one, as operations on the block its insert makes, "@j" (to be saved
 * after the line). `next`: the line after this one. diffAttach passes over these lines.
 */
export function carried(
  seq: Seq,
  e: Entry,
  j: number,
  text: string,
  sw: ReadonlySet<DocOp["op"]>,
  next?: LineAt,
): DocOp[] {
  const anchor = e.line.anchor;
  const fresh = anchor === "new";
  if ((!e.moved && !fresh) || !sw.has("add_comment")) return [];
  return seq.attach.flatMap((a) => {
    const fact = readAttach(a.raw);
    const mine = fresh ? a.owner === null && under(a.at, e.line.at, next) : a.owner === anchor;
    if (!mine || fact.k !== "new_comment") return [];
    const expect = matchText(fact.quote);
    if (!holdsIt(text, expect, fact.nth)) return [];
    seq.carried.add(`${a.at.file}:${a.at.line}`);
    return [addComment(`@${j}` as AnchorId, expect, fact)];
  });
}

const refused = (seq: Seq, n: { readonly at: LineAt }): boolean =>
  seq.refusedAt.has(`${n.at.file}:${n.at.line}`);

/**
 * The ↳ lines of one sequence against the base's: turned and new ones as operations, every other change put back.
 * `now`: the lines of every file.
 */
export function diffAttach(
  view: BaseView,
  seq: Seq,
  sw: ReadonlySet<DocOp["op"]>,
  out: Collect,
  now: ReadonlyMap<string, readonly FolderLine[]>,
): void {
  const left = seq.attach.filter((a) => !seq.carried.has(`${a.at.file}:${a.at.line}`));
  const base = view.attach.get(seq.group) ?? [];
  if (left.length + base.length === 0) return;
  const owners = new Map(seq.entries.map((e) => [e.base?.anchor ?? "", e] as const));
  const gone: AttachEntry[] = [];
  const seen = new Map<string, number>();
  const turns: { readonly asked: Asked; readonly n: AttachLine; readonly b: AttachEntry }[] = [];
  for (const b of base) {
    const same = `${b.owner ?? ""}\u0000${authorless(b.raw)}`;
    const nth = seen.get(same) ?? 0;
    seen.set(same, nth + 1);
    const at = left.findIndex((n) => identity(n.raw) === identity(b.raw));
    const k = at >= 0 ? at : left.findIndex((n) => authorless(n.raw) === authorless(b.raw));
    const n = k < 0 ? undefined : left.splice(k, 1)[0];
    if (n === undefined) {
      gone.push(b);
      continue;
    }
    if (untouched(n.raw, b.raw) || refused(seq, n)) continue;
    turns.push({ asked: turned(view, n, b, nth), n, b });
  }
  const rejected = rejectedKeys(turns.flatMap(({ asked }) => (asked.k === "op" ? [asked.op] : [])));
  for (const { asked, n, b } of turns)
    if (!rejectBesideEdit(view, asked, owners.get(b.owner ?? ""), rejected, sw, out)) emit(asked, n, b, sw, out);
  for (const n of left) {
    if (refused(seq, n)) continue;
    if (n.owner !== null && out.replaced.has(n.owner)) {
      out.problems.push(problem(REPLACED_ROW, n.at, `  ↳ ${n.raw}`, null));
      continue;
    }
    const owner = owners.get(n.owner ?? "")?.line;
    const parts =
      owner === undefined ? undefined : out.cellParts.get(`${owner.at.file}:${owner.at.line}`);
    const kept = new Set(owners.keys());
    const asked = written(view, kept, n, base, rejected, owner, sw.has("add_comment") ? parts : undefined);
    // A document's ↳ line rewritten in no form a save writes, as a replace_all does, is one put-back on its line.
    const here = asked.k === "restored" ? gone.filter((b) => b.owner === n.owner) : [];
    const old = here[rewrittenOf(n.raw, here.map((b) => b.raw))] ?? null;
    if (old !== null) gone.splice(gone.indexOf(old), 1);
    emit(asked, n, old, sw, out);
  }
  const threads = [...now.values()].flat().flatMap((l) => (l.kind === "attach" ? [readAttach(l.raw)] : []));
  const elsewhere = new Set(threads.flatMap((f) => (f.k === "comment" ? [f.id] : [])));
  restoreGone(view, seq, gone, owners, sw, out, elsewhere);
}

const numberOf = (b: AttachEntry): string | null => {
  const fact = readAttach(b.raw);
  return fact.k === "comment" ? fact.id : null;
};

/**
 * The base ↳ lines the agent took out: put back, but a deleted thread's (delete_comment) and a replaced table's.
 * `elsewhere`: the comments whose line stands in some file still, as one moved to another file, which are not deleted.
 */
function restoreGone(
  view: BaseView,
  seq: Seq,
  gone: readonly AttachEntry[],
  owners: ReadonlyMap<string, Entry>,
  sw: ReadonlySet<DocOp["op"]>,
  out: Collect,
  elsewhere: ReadonlySet<string>,
): void {
  const unthreaded = sw.has("delete_comment")
    ? deleted(view, seq, gone.filter((b) => !elsewhere.has(numberOf(b) ?? "")), owners, out)
    : new Set<string>();
  for (const b of gone) {
    // A replaced table's cells and their comments are gone with it (replace.ts): nothing is put back.
    if (b.owner !== null && out.replaced.has(b.owner)) continue;
    const fact = readAttach(b.raw);
    const id = fact.k === "comment" ? fact.id : fact.k === "reply" ? fact.to : null;
    if (id !== null && unthreaded.has(id)) continue;
    const at = owners.get(b.owner ?? "")?.line.at ?? b.at;
    // A deleted line's ↳ lines go with its block, unless the save keeps the block (a story's last paragraph, emptied).
    const gone = b.owner !== null && !owners.has(b.owner) ? { gone: b.owner } : {};
    out.notes.push({ note: "attach_restored", at, was: `↳ ${b.raw}`, ...gone });
  }
}

/**
 * The threads whose comment line the agent took out under a line still there or moved, each deleted with its replies:
 * their numbers. A thread under a deleted line goes with the line's block.
 */
function deleted(
  view: BaseView,
  seq: Seq,
  gone: readonly AttachEntry[],
  owners: ReadonlyMap<string, Entry>,
  out: Collect,
): Set<string> {
  const ids = new Set<string>();
  for (const b of gone) {
    const fact = readAttach(b.raw);
    const owner =
      owners.get(b.owner ?? "") ?? seq.entries.find((e) => e.moved && e.from?.anchor === b.owner);
    const held = fact.k === "comment" ? holderOf(view, fact.id) : null;
    if (fact.k !== "comment" || owner === undefined || held === null) continue;
    const anchor = held.block.anchor;
    const op: DocOp = { op: "delete_comment", anchor, ...thread(held.c) };
    out.change(out.key(owner.line.at), { c: "format", anchor, at: owner.line.at, ops: [op] });
    ids.add(fact.id);
  }
  return ids;
}
