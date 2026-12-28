// The comments of a Word file: the line each is on, the edits that write one as operations, and how those of two files
// differ. ao's own sessions keep a comment's w:id, so one id is one comment in the file given and in the one given back.
import { matchText } from "@agentic-office/contracts/marks";
import { commentsListed, expectSpans, present, struckRanges, wordsOverLines, type DocView } from "@agentic-office/service/core";
import type { ProjectedBlock } from "@agentic-office/contracts";
import type { AnchorId, CommentKey, DocOp } from "@agentic-office/types";
import { atPlace, type Laid, type Layout } from "./layout.ts";
import type { Asks, BlockOf, Fault } from "./things.ts";
import type { Answer, Comment, CommentChange } from "./types.ts";

/** An id of a comment: no name of a line reads so, and `remove` takes both. */
const COMMENT = /^cmt:/u;
export const namesComment = (id: string): boolean => COMMENT.test(id);

/** A comment's words are plain here, and in the core a line's end and a tab are signs. */
const plain = (words: string): string => words.replaceAll("↵", "\n").replaceAll("⇥", "\t");
const signed = (words: string): string => words.replace(/\r\n?/gu, "\n").replaceAll("\n", "↵").replaceAll("\t", "⇥");

/** The comments on each of these lines, by its name. */
export function commentsBy(view: DocView, lines: readonly Pick<Laid, "line" | "scope" | "path">[]): Map<AnchorId, Comment[]> {
  const { wdoc } = view;
  const out = new Map<AnchorId, Comment[]>();
  if (wdoc.comments.size === 0) return out;
  const lineAt = atPlace(lines);
  const answer = (id: string): Answer => {
    const c = wdoc.comments.get(id);
    const text = (c?.blocks ?? []).map((p) => plain(present(p.pieces, wdoc).text)).join("\n");
    return { id: `cmt:${id}`, author: c?.author ?? "", date: c?.date ?? "", text };
  };
  const first = (id: string): string => {
    const seen = new Set<string>();
    let at = id;
    for (let up = wdoc.comments.get(at)?.replyTo; up && !seen.has(up); up = wdoc.comments.get(at)?.replyTo) seen.add((at = up));
    return at;
  };
  const answers = Map.groupBy([...wdoc.comments.keys()].filter((id) => first(id) !== id), first);
  const [struck, over] = [struckRanges(wdoc), wordsOverLines(wdoc)];
  const told = new Set<string>();
  for (const b of view.stories.flatMap((s) => s.blocks)) {
    for (const { id, quote } of commentsListed(b.body)) {
      const line = lineAt(b.scope, b.path)?.line;
      if (line === undefined || told.has(id) || first(id) !== id) continue;
      told.add(id);
      const on = plain(struck.get(id)?.quote ?? over.get(id) ?? quote);
      const settled = wdoc.comments.get(id)?.resolved ?? false;
      out.set(line, [...(out.get(line) ?? []), { ...answer(id), on, settled, answers: (answers.get(id) ?? []).map(answer) }]);
    }
  }
  return out;
}

/** A comment or an answer, with the comment it is of and the line that one is on. */
interface Said {
  readonly line: Laid;
  readonly of: Comment;
  readonly said: Answer;
}
const saidIn = ({ lines }: Layout): Map<string, Said> =>
  new Map(lines.flatMap((line) => line.comments.flatMap((of) => [of, ...of.answers].map((said) => [said.id, { line, of, said }] as const))));

const inMargin = ({ part }: Laid): boolean => part === "header" || part === "footer";
const IN_MARGIN: Fault = { code: "no_comment_here", said: "A header or a footer holds no comments in Word." };

/** What an edit asks of a comment; null for one that asks something else. `author`: who makes the call. */
export function commentAsked(e: Readonly<Record<string, unknown>>, before: Layout, author: string): Asks | Fault | null {
  const has = (key: string): boolean => typeof e[key] === "string";
  const only = (...keys: string[]): boolean => Object.keys(e).every((k) => keys.includes(k));
  const text = String(e["text"] ?? "");
  const empty: Fault = { code: "text_empty", said: "A comment has words." };
  if (has("comment") && has("text") && only("comment", "text", "on", "nth")) {
    const [name, on, nth] = [String(e["comment"]), e["on"], e["nth"]];
    if (on !== undefined && (typeof on !== "string" || on.trim() === "")) return { code: "edit_unread", said: "`on` is the words of the line that the comment stands on; left out, it stands on the whole line." };
    if (nth !== undefined && !(typeof nth === "number" && Number.isInteger(nth) && nth > 0)) return { code: "edit_unread", said: "`nth` says which of the places that hold the words `on` is meant, from 1." };
    const line = before.lines.find((l) => l.line === name);
    if (line === undefined) return { code: "line_unknown", said: `The file has no line ${name}.` };
    if (text.trim() === "") return empty;
    if (inMargin(line)) return IN_MARGIN;
    return { line, of: null, does: "adds", ops: (blockOf) => added(blockOf, line, signed(text), on, nth) };
  }
  const verb = (["answer", "reword", "settle", "reopen", "remove"] as const).find(has);
  const worded = verb === "answer" || verb === "reword";
  if (verb === undefined || !only(verb, ...(worded ? ["text"] : [])) || (worded && !has("text"))) return null;
  const id = String(e[verb]);
  if (verb === "remove" && !namesComment(id)) return null;
  const at = saidIn(before).get(id);
  if (at === undefined) return { code: "comment_unknown", said: `The file has no comment ${id}.` };
  const { line, of, said } = at;
  const one = { key: id as CommentKey, comment: "" };
  const asks = (does: Asks["does"], op: (anchor: AnchorId) => DocOp | null): Asks => ({
    line,
    of: { thing: does === "settles" ? of.id : id, within: of.id },
    does,
    ops: (blockOf) => {
      const anchor = holderOf(blockOf, line, of.id);
      const made = anchor === undefined ? null : op(anchor);
      return anchor === undefined ? { code: "line_removed", said: `Another edit takes the comment ${id} out with its line.` } : made === null ? [] : [made];
    },
  });
  if (worded && text.trim() === "") return empty;
  if (verb === "answer" && inMargin(line)) return IN_MARGIN;
  if (verb === "reword" && said.author !== author)
    return { code: "not_yours", said: `The comment ${id} is ${said.author === "" ? "nobody's by name" : `by ${said.author}`}, and only its author gives it other words: answer it instead.` };
  switch (verb) {
    case "answer":
      return asks("adds", (anchor) => ({ op: "reply_comment", anchor, ...one, text: signed(text) }));
    case "reword":
      return asks("rewords", (anchor) => (said.text === text ? null : { op: "reword_comment", anchor, key: one.key, text: signed(text) }));
    case "settle":
      return asks("settles", (anchor) => (of.settled ? null : { op: "resolve_comment", anchor, ...one }));
    case "reopen":
      return asks("settles", (anchor) => (of.settled ? { op: "resolve_comment", anchor, ...one, reopen: true } : null));
    case "remove":
      return asks("removes", (anchor) => ({ op: "delete_comment", anchor, ...one }));
  }
}

/** The blocks of a line as the call has left them: its own and, of a row, its cells' paragraphs. */
const blocksOf = (blockOf: BlockOf, { line }: Laid): ProjectedBlock[] =>
  [line, ...(blockOf(line)?.cells ?? []).flat()].flatMap((a) => blockOf(a)?.block ?? []);

/** The block of a line that lists the comment. */
const holderOf = (blockOf: BlockOf, line: Laid, id: string): AnchorId | undefined =>
  blocksOf(blockOf, line).find((b) => "comments" in b && b.comments?.some((c) => (c.own ?? c.key) === id))?.anchor;

/** A new comment on a line's words `on`, the `nth` place of them, or on all of its first paragraph that has some. */
function added(blockOf: BlockOf, line: Laid, text: string, on?: string, nth?: number): readonly DocOp[] | Fault {
  const blocks = blocksOf(blockOf, line);
  if (blocks.length === 0) return { code: "line_removed", said: `Another edit takes the line ${line.line} out.` };
  const paras = blocks.flatMap((b) => ("text" in b ? [b] : []));
  if (on === undefined) {
    const whole = paras.find((p) => p.text.trim() !== "");
    const object = blocks.find((b) => b.kind === "opaque" && b.construct !== "control.block");
    if (whole === undefined && object !== undefined) return [{ op: "add_comment", anchor: object.anchor, expect: "", text }];
    if (whole === undefined) return { code: "no_words", said: `The line ${line.line} has no words and no picture for a comment to stand on: name a paragraph or a row that has some.` };
    return [{ op: "add_comment", anchor: whole.anchor, expect: whole.text, exact: true, occurrence: 1, text }];
  }
  for (const expect of new Set([signed(on), matchText(on)])) {
    const places = paras.flatMap((p) => expectSpans(p.text, expect, false).map((_, k) => ({ anchor: p.anchor, occurrence: k + 1 })));
    if (places.length === 0) continue;
    const place = places.length === 1 && nth === undefined ? places[0] : places[(nth ?? 0) - 1];
    if (place !== undefined) return [{ op: "add_comment", ...place, expect, text }];
    const times = places.length === 1 ? "once" : `${places.length} times`;
    return { code: "words_ambiguous", said: `The line holds "${on}" ${times}: say with \`nth\` which one is meant, from 1 to ${places.length}.` };
  }
  // Words a tracked deletion strikes are in no line's text, and a comment can stand on them.
  const struck = paras.find((p) => p.pending.some((x) => x.text.includes(matchText(on))));
  if (struck !== undefined) return [{ op: "add_comment", anchor: struck.anchor, expect: matchText(on), text }];
  return { code: "words_unknown", said: `The line does not hold "${on}": quote words of it as \`read\` gives them, or leave \`on\` out for the whole line.` };
}

/** What a call asked of comments: the edit that asked for a kind of change of one, by both. */
export type AskedOf = ReadonlyMap<string, number>;
export const askedKey = (kind: CommentChange["kind"], id: string): string => `${kind} ${id}`;

/** How the comments of `after` differ from those of `before`, by the line each change is told on. */
export function commentChanges(
  before: Layout,
  after: Layout,
  nowOf: ReadonlyMap<Laid, Laid>,
  asked: AskedOf,
): Map<Laid, Omit<CommentChange, "id">[]> {
  const [old, now] = [saidIn(before), saidIn(after)];
  const out = new Map<Laid, Omit<CommentChange, "id">[]>();
  const tell = (kind: CommentChange["kind"], line: Laid, { of, said }: Said, was: string | null, words: string | null): void => {
    // What was said to a comment goes with it.
    const edit = asked.get(askedKey(kind, said.id)) ?? (kind === "uncommented" ? asked.get(askedKey(kind, of.id)) : undefined);
    const by = edit === undefined ? { followed: true as const } : { edit };
    const place = { part: line.part, line: line.line, para: line.para };
    out.set(line, [...(out.get(line) ?? []), { kind, ...place, comment: said.id, was, now: words, revisions: [], ...by }]);
  };
  for (const [id, was] of old) if (!now.has(id)) tell("uncommented", nowOf.get(was.line) ?? was.line, was, was.said.text, null);
  for (const [id, is] of now) {
    const was = old.get(id);
    const own = is.of.id === id;
    if (was === undefined) tell(own ? "commented" : "answered", is.line, is, null, is.said.text);
    else {
      if (was.said.text !== is.said.text) tell("reworded", is.line, is, was.said.text, is.said.text);
      if (own && was.of.settled !== is.of.settled) tell(is.of.settled ? "settled" : "reopened", is.line, is, was.said.text, is.said.text);
    }
  }
  return out;
}
