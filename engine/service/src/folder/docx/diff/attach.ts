// The ↳ lines under a document's line: its comments and replies. Each is an operation only when the paired arm can
// send it. A new line that asks for a write the save cannot build
// is refused, never put back: the document never had it. A reject changes the line above it: beside an edit of that
// line it follows the edit, unless the edit changes the rejected words (reject-edit.ts).
import type { PendingChange, ProjectedComment, TextBlock } from "@agentic-office/contracts";
import { pendingLine } from "@agentic-office/contracts/view";
import type { FolderLine, LineAt } from "@agentic-office/contracts/folder";
import type { AnchorId, DocOp, RevisionKey } from "@agentic-office/types";
import { readAttach, type AttachFact } from "../parse/attach.ts";
import { listedUnder } from "../render/attach.ts";
import { matchText } from "@agentic-office/contracts/marks";
import { authorless, identity, untouched } from "./attach-lines.ts";
import { rewrittenOf } from "./attach-old.ts";
import type { AttachEntry, BaseView } from "./base.ts";
import { commentCell, type Parts } from "./cells.ts";
import type { Collect } from "./collect.ts";
import { lineText } from "./line.ts";
import { problem, type Refusal } from "./problems.ts";
import { rejectTouch } from "./reject-edit.ts";
import { quotesRejected, rejectedKeys } from "./rejected-words.ts";
import type { Entry, Seq } from "./seq.ts";
import { struckTarget } from "./struck.ts";

type AttachLine = Extract<FolderLine, { kind: "attach" }>;

type Asked =
  | { readonly k: "restored" }
  | { readonly k: "op"; readonly op: DocOp }
  /** The op rides on the insert of a new cell paragraph the same save makes (cells.ts CellPart). */
  | { readonly k: "rides" }
  | {
      readonly k: "cannot";
      readonly kind: DocOp["op"];
      readonly said: string;
      readonly instead: string | null;
    };

const RESTORED: Asked = { k: "restored" };
const cannotBuild = (kind: DocOp["op"], said: string, instead: string | null = null): Asked => ({
  k: "cannot",
  kind,
  said,
  instead,
});

const texts = (view: BaseView): TextBlock[] =>
  [...view.base.blocks.values()].flatMap((b) => ("text" in b.block ? [b.block] : []));

function holderOf(
  view: BaseView,
  id: string,
): { readonly block: TextBlock; readonly c: ProjectedComment } | null {
  for (const block of texts(view))
    for (const c of block.comments) if (c.key.replace(/^cmt:/u, "") === id) return { block, c };
  return null;
}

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

function resolveOp(view: BaseView, id: string): DocOp | null {
  const held = holderOf(view, id);
  return held === null
    ? null
    : { op: "resolve_comment", anchor: held.block.anchor, comment: held.c.text };
}

/**
 * A base ↳ line the agent turned to accept, reject or resolved; any other change is put back. `nth`: how many base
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
        : null;
  return op === null ? RESTORED : { k: "op", op };
}

/**
 * A new comment on `quote`: on the anchored line above it, on the row's cell paragraph that holds the words, or on
 * words a deletion strikes (struck.ts). `kept`: the base anchors the agent's lines keep. `rejected`: the keys of the
 * changes this save rejects, whose insertions' words take no comment (rejected-words.ts).
 */
function newComment(
  view: BaseView,
  kept: ReadonlySet<string>,
  owner: AnchorId | null,
  quote: string,
  text: string,
  rejected: ReadonlySet<RevisionKey>,
  now?: FolderLine,
  parts?: Parts,
): Asked {
  const expect = matchText(quote);
  const held = owner === null ? undefined : view.base.blocks.get(owner);
  // A new line's comments ride on its insert (carried): one left here quotes words the line above does not hold.
  if (owner === null || held === undefined)
    return cannotBuild(
      "add_comment",
      `A comment quotes words of the line just above it, and that line does not hold "${quote}", or is a row of a new table, which takes a comment once a save has made the table: save, then add the comment under its row.`,
    );
  const out = "text" in held.block ? quotesRejected(held.block, rejected, quote, expect) : null;
  if (out !== null) return cannotBuild("add_comment", out);
  const entry = view.entries.get(owner);
  const struck = entry === undefined ? null : struckTarget(view, kept, entry, now, quote, expect);
  if (struck?.k === "refused") return cannotBuild("add_comment", struck.said);
  if (struck?.k === "on")
    return { k: "op", op: { op: "add_comment", anchor: struck.anchor, expect, text } };
  if ("text" in held.block)
    return { k: "op", op: { op: "add_comment", anchor: owner, expect, text } };
  const part = commentCell(held.cells ?? [], now, expect, parts);
  if (part !== null && "formats" in part) {
    part.formats.push({ op: "add_comment", anchor: part.self, expect, text });
    return { k: "rides" };
  }
  const cell =
    part?.anchor ??
    (held.cells ?? []).flat().find((a) => {
      const b = view.base.blocks.get(a)?.block;
      return b !== undefined && "text" in b && b.text.includes(expect);
    });
  const into = cell === undefined ? undefined : view.base.blocks.get(cell)?.block;
  const outOfCell = into !== undefined && "text" in into ? quotesRejected(into, rejected, quote, expect) : null;
  if (outOfCell !== null) return cannotBuild("add_comment", outOfCell);
  if (cell !== undefined) return { k: "op", op: { op: "add_comment", anchor: cell, expect, text } };
  return cannotBuild(
    "add_comment",
    held.block.kind === "row"
      ? `No cell paragraph of this row the file has holds "${quote}"; a comment quotes the words of one cell, and words in a new paragraph of a cell take a comment once a save has made it: save, then add the comment.`
      : "This line holds no words a comment can quote; write the comment under a paragraph, a heading, a list item or a row.",
  );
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
      op: { op: "reply_comment", anchor: held.block.anchor, comment: held.c.text, text: fact.text },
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
    return newComment(view, kept, line.owner, fact.quote, fact.text, rejected, now, parts);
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
  asked: Asked,
  owner: Entry | undefined,
  sw: ReadonlySet<DocOp["op"]>,
  out: Collect,
): boolean {
  const op = asked.k === "op" ? asked.op : null;
  if (op?.op !== "review_revisions" || op.choice !== "reject" || !sw.has(op.op)) return false;
  if (owner?.base === undefined || owner.base === null || !out.has(out.key(owner.line.at)))
    return false;
  const key = op.select.by === "keys" ? op.select.keys[0] : undefined;
  const block = owner.base.block;
  const p = "text" in block ? block.pending.find((x) => x.key === key) : undefined;
  const touch = p === undefined ? null : rejectTouch(owner.base.line, owner.line, p);
  if (touch === null) return false;
  const line = owner.line;
  const instead =
    touch.text === null || line.kind !== "block"
      ? lineText(owner.base.line)
      : lineText({ ...line, text: touch.text });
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
    if (!text.includes(expect)) return [];
    seq.carried.add(`${a.at.file}:${a.at.line}`);
    return [{ op: "add_comment" as const, anchor: `@${j}` as AnchorId, expect, text: fact.text }];
  });
}

/** The ↳ lines of one sequence against the base's: turned and new ones as operations, every other change put back. */
export function diffAttach(
  view: BaseView,
  seq: Seq,
  sw: ReadonlySet<DocOp["op"]>,
  out: Collect,
): void {
  const left = seq.attach.filter((a) => !seq.carried.has(`${a.at.file}:${a.at.line}`));
  const base = view.attach.get(seq.group) ?? [];
  const owners = new Map(seq.entries.map((e) => [e.base?.anchor ?? "", e] as const));
  const gone: AttachEntry[] = [];
  const seen = new Map<string, number>();
  const ops: DocOp[] = [];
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
    if (untouched(n.raw, b.raw)) continue;
    const asked = turned(view, n, b, nth);
    if (asked.k === "op") ops.push(asked.op);
    if (!rejectBesideEdit(asked, owners.get(b.owner ?? ""), sw, out)) emit(asked, n, b, sw, out);
  }
  const rejected = rejectedKeys(ops);
  for (const n of left) {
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
  restoreGone(view, gone, owners, sw, out);
}

/** The base ↳ lines the agent took out: put back, but a deleted thread's (delete_comment) and a replaced table's. */
function restoreGone(
  view: BaseView,
  gone: readonly AttachEntry[],
  owners: ReadonlyMap<string, Entry>,
  sw: ReadonlySet<DocOp["op"]>,
  out: Collect,
): void {
  const unthreaded = sw.has("delete_comment")
    ? deleted(view, gone, owners, out)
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
 * The threads whose comment line the agent took out under a line still there, each deleted with its replies: their
 * numbers. A thread under a deleted line goes with the line's block.
 */
function deleted(
  view: BaseView,
  gone: readonly AttachEntry[],
  owners: ReadonlyMap<string, Entry>,
  out: Collect,
): Set<string> {
  const ids = new Set<string>();
  for (const b of gone) {
    const fact = readAttach(b.raw);
    const owner = owners.get(b.owner ?? "");
    const held = fact.k === "comment" ? holderOf(view, fact.id) : null;
    if (fact.k !== "comment" || owner === undefined || held === null) continue;
    const anchor = held.block.anchor;
    const op: DocOp = { op: "delete_comment", anchor, comment: held.c.text };
    out.change(out.key(owner.line.at), { c: "format", anchor, at: owner.line.at, ops: [op] });
    ids.add(fact.id);
  }
  return ids;
}
