// The comments of a Word file: the line each is on, the edits that write one as operations, and how those of two files
// differ. ao's own sessions keep a comment's w:id, so one id is one comment in the file given and in the one given back.
import { matchText } from "@agentic-office/contracts/marks";
import { commentsListed, expectSpans, present, struckRanges, underComments, viewOf, type DocView } from "@agentic-office/service/core";
import type { ProjectedBlock } from "@agentic-office/contracts";
import type { AnchorId, CommentKey, DocOp } from "@agentic-office/types";
import type { SaidChange } from "./changes.ts";
import { atPlace, placed, type Laid, type Layout } from "./layout.ts";
import type { Asks, Fault, Now } from "./things.ts";
import type { Answer, Comment, WordChange } from "./types.ts";

/** A comment's words are plain here, and in the core a line's end and a tab are signs. */
const plain = (words: string): string => words.replaceAll("↵", "\n").replaceAll("⇥", "\t");
const signed = (words: string): string => words.replace(/\r\n?/gu, "\n").replaceAll("\n", "↵").replaceAll("\t", "⇥");

/** The comments on each of these lines, by its name. */
export function commentsBy(view: DocView, lines: readonly Pick<Laid, "line" | "scope" | "path" | "pending">[]): Map<AnchorId, Comment[]> {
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
  const [struck, under] = [struckRanges(wdoc), underComments(wdoc)];
  const blocks = view.stories.flatMap((s) => s.blocks);
  const holds = (para: number, scope: string) => blocks.find((b) => b.source.k === "p" && b.scope === scope && b.source.para.at === para);
  const told = new Set<string>();
  for (const b of blocks) {
    for (const { id, quote } of commentsListed(b.body)) {
      const living = under.get(id);
      const gone = struck.get(id);
      // Beside struck words a comment has one living word where ao let it reach that, for Word shows it on no struck one.
      const isStruck = gone !== undefined && living?.ahead !== true && !/\S\s+\S/u.test(gone.kept ?? "");
      // One that starts at the end of the paragraph before, or outside every one, stands on none of its words.
      const later = living !== undefined && b.source.k === "p" && living.para !== b.source.para.at ? holds(living.para, b.scope) : undefined;
      const over = !isStruck && living !== undefined && (living.words.includes("\n") || later !== undefined || gone !== undefined);
      const at = (over ? later : undefined) ?? b;
      // Until a pending move is decided its comment's marks stay where the words were, and the words are on another line.
      const moved = isStruck && gone.moved !== null ? gone.moved : undefined;
      const went = moved === undefined ? undefined : lines.find((l) => l.pending.some((p) => p.kind === "move" && p.id.split("+").includes(moved)));
      const line = (went ?? lineAt(at.scope, at.path))?.line;
      if (line === undefined || told.has(id) || first(id) !== id) continue;
      told.add(id);
      const on = plain(isStruck ? gone.quote : over ? living.words : quote);
      const settled = wdoc.comments.get(id)?.resolved ?? false;
      out.set(line, [...(out.get(line) ?? []), { ...answer(id), on, settled, answers: (answers.get(id) ?? []).map(answer) }]);
    }
  }
  // An empty line that ends a section is shown by its section alone: a comment that begins there is on the first words under it, or on that line.
  const body = wdoc.stories.find((s) => s.scope === "body")?.named;
  for (const b of blocks) {
    if (b.source.k !== "sect" || body === undefined) continue;
    const { at } = b.source.para;
    const markup = body.t.source.slice(body.t.start[at], body.t.start[(body.t.pair[at] ?? at) + 1]);
    for (const [, id = ""] of markup.matchAll(/<w:comment(?:RangeStart|Reference)\b[^>]*\sw:id="([^"]*)"/gu)) {
      const living = under.get(id);
      const on = (living === undefined ? undefined : holds(living.para, "body")) ?? b;
      const line = lineAt(on.scope, on.path)?.line;
      if (line === undefined || told.has(id) || first(id) !== id || !wdoc.comments.has(id)) continue;
      told.add(id);
      out.set(line, [...(out.get(line) ?? []), { ...answer(id), on: plain(living?.words ?? ""), settled: wdoc.comments.get(id)?.resolved ?? false, answers: (answers.get(id) ?? []).map(answer) }]);
    }
  }
  return out;
}

/** The lines that read the same in both files and have the same comment on them, which only one line in each has: it is one line, wherever it stands. */
export function commentedLines(before: Layout, after: Layout): (readonly [Laid, Laid])[] {
  if ([before, after].some(({ doc }) => viewOf(doc).wdoc.comments.size === 0)) return [];
  const key = (l: Laid, c: Comment): string => [l.scope, l.text, c.author, c.date, c.text, c.on].join("\u0000");
  const by = (f: Layout): Map<string, Laid[]> => {
    const out = new Map<string, Laid[]>();
    for (const l of f.lines) for (const c of l.comments) out.set(key(l, c), [...(out.get(key(l, c)) ?? []), l]);
    return out;
  };
  const [xs, ys] = [by(before), by(after)];
  return [...xs].flatMap(([k, some]) => {
    const [[x, ...more], [y, ...others]] = [some, ys.get(k) ?? []];
    return x === undefined || y === undefined || more.length + others.length > 0 ? [] : [[x, y] as const];
  });
}

/** A comment or an answer, with the comment it is of and the line that one is on. */
export interface Said {
  readonly line: Laid;
  readonly of: Comment;
  readonly said: Answer;
}
export const saidIn = ({ lines }: Layout): Map<string, Said> =>
  new Map(lines.flatMap((line) => line.comments.flatMap((of) => [of, ...of.answers].map((said) => [said.id, { line, of, said }] as const))));

export const isMargin = ({ part }: Laid): boolean => part === "header" || part === "footer";
export const IN_MARGIN: Fault = { code: "no_comment_here", said: "A header or a footer holds no comments in Word." };

/** What an edit asks of a comment; null for one that asks something else. `author`: who makes the call. */
export function commentAsked(e: Readonly<Record<string, unknown>>, before: Layout, author: string): Asks | Fault | null {
  const has = (key: string): boolean => typeof e[key] === "string";
  const only = (...keys: string[]): boolean => Object.keys(e).every((k) => keys.includes(k));
  const text = String(e["text"] ?? "");
  const empty: Fault = { code: "text_empty", said: "A comment has words." };
  if (has("comment") && has("text") && only("comment", "text", "on", "nth")) {
    const [name, on, nth] = [String(e["comment"]), e["on"], e["nth"]];
    if (on !== undefined && (typeof on !== "string" || on.trim() === "")) return { code: "edit_unread", said: "`on` is the words of the line that the comment stands on; left out, it stands on the whole line." };
    if (nth !== undefined && (on === undefined || !(typeof nth === "number" && Number.isInteger(nth) && nth > 0)))
      return { code: "edit_unread", said: "`nth` goes with `on`, and says which of the places that hold those words is meant, from 1." };
    const line = before.lines.find((l) => l.line === name);
    if (line === undefined) return { code: "line_unknown", said: `The file has no line ${name}.` };
    if (text.trim() === "") return empty;
    if (isMargin(line)) return IN_MARGIN;
    // Quoted whole, as `read` gives it with its marks, the line is meant.
    const words = typeof on === "string" && on.trim() !== line.text.trim() ? on : undefined;
    return { line, of: null, does: "adds", ops: (now) => added(now, line, signed(text), words, nth) };
  }
  const verb = (["answer", "reword", "settle", "reopen", "uncomment"] as const).find(has);
  const worded = verb === "answer" || verb === "reword";
  if (verb === undefined || !only(verb, ...(worded ? ["text"] : [])) || (worded && !has("text"))) return null;
  const id = String(e[verb]);
  const at = saidIn(before).get(id);
  if (at === undefined) return { code: "comment_unknown", said: `The file has no comment ${id}.` };
  const { line, of, said } = at;
  const one = { key: id as CommentKey, comment: "" };
  const asks = (does: Asks["does"], op: (anchor: AnchorId) => DocOp | null): Asks => ({
    line,
    of: { thing: does === "settles" ? of.id : id, within: of.id },
    does,
    ops: (now) => {
      const anchor = now.listing(id as CommentKey);
      const made = anchor === undefined ? null : op(anchor);
      if (anchor === undefined && does !== "removes")
        return { code: "line_removed", said: `Another edit of this call takes the comment ${id} out with its line: leave out one of the two.` };
      return made === null ? [] : [made];
    },
  });
  if (worded && text.trim() === "") return empty;
  if (verb === "answer" && isMargin(line)) return IN_MARGIN;
  if (verb === "reword" && said.author !== author)
    return { code: "not_yours", said: `The comment ${id} is ${said.author === "" ? "nobody's by name" : `by ${said.author}`}, and only its author gives it other words: answer it instead.` };
  switch (verb) {
    case "answer":
      return asks("adds", (anchor) => ({ op: "reply_comment", anchor, ...one, text: signed(text) }));
    case "reword":
      return asks("rewords", (anchor) => (said.text === plain(signed(text)) ? null : { op: "reword_comment", anchor, key: one.key, text: signed(text) }));
    case "settle":
      return asks("settles", (anchor) => (of.settled ? null : { op: "resolve_comment", anchor, ...one }));
    case "reopen":
      return asks("settles", (anchor) => (of.settled ? { op: "resolve_comment", anchor, ...one, reopen: true } : null));
    case "uncomment":
      return asks("removes", (anchor) => ({ op: "delete_comment", anchor, ...one }));
  }
}

/** The blocks of a line as the call has left them: its own and, of a row, its cells' paragraphs. */
const blocksOf = ({ blockOf }: Pick<Now, "blockOf">, { line }: Laid): ProjectedBlock[] =>
  [line, ...(blockOf(line)?.cells ?? []).flat()].flatMap((a) => blockOf(a)?.block ?? []);

/** The ⟦…⟧ of a text that a stretch of it lies in, and not all of it, and where it begins; undefined for none. */
function tokenRound(text: string, { from, to }: { readonly from: number; readonly to: number }): { readonly text: string; readonly at: number } | undefined {
  const round = [...text.matchAll(/⟦(?:[^⟦⟧]|⟦[^⟦⟧]*⟧)*⟧/gu)].find((m) => {
    const end = m.index + m[0].length;
    return (from > m.index && from < end) || (to > m.index && to < end);
  });
  return round === undefined ? undefined : { text: round[0], at: round.index };
}
/** The words a token shows, as "4.2" of ⟦field REF: "4.2"⟧. */
const shownIn = (token: string): string => /"((?:[^"]|"(?!⟧$))*)"⟧$/u.exec(token)?.[1] ?? "";

/** Where words of a line stand in the file as the call has left it, as an operation names them. */
export interface WordsAt {
  readonly anchor: AnchorId;
  readonly expect: string;
  readonly occurrence?: number;
  readonly exact?: true;
}

/**
 * The words `on` of a line, the `nth` place of them. Without `on`, a comment is on all of its first paragraph that has
 * some, and a note stands after its last.
 */
export function wordsAt(now: Pick<Now, "blockOf" | "takenOut">, line: Laid, on: string | undefined, nth: number | undefined, what: "a comment" | "a note"): WordsAt | Fault {
  const blocks = blocksOf(now, line);
  if (blocks.length === 0 || now.takenOut(line))
    return { code: "line_removed", said: `Another edit of this call takes the line ${line.line} out: put ${what} on it in a call before this one, or on a line that stays.` };
  const paras = blocks.flatMap((b) => ("text" in b ? [b] : []));
  if (on === undefined) {
    const worded = paras.filter((p) => p.text.trim() !== "");
    const whole = what === "a note" ? worded.at(-1) : worded[0];
    if (whole === undefined) return { code: "no_words", said: `The line ${line.line} has no words for ${what} to stand on: name a paragraph or a row that has some.` };
    return { anchor: whole.anchor, expect: whole.text, exact: true, occurrence: 1 };
  }
  for (const expect of new Set([signed(on), matchText(on)])) {
    // Of a sign such as ⟦field REF: "4.2"⟧ the page shows only what it holds.
    const places = paras.flatMap((p) => expectSpans(p.text, expect, false).map((at, k) => ({ p, at, k, sign: tokenRound(p.text, at) }))).filter(({ sign }) => sign === undefined || shownIn(sign.text).includes(expect));
    const [first] = places;
    if (first === undefined) continue;
    const isOne = places.length === 1 || (first.sign !== undefined && places.every(({ p, sign }) => p === first.p && sign?.at === first.sign?.at));
    const place = isOne && (nth === undefined || nth === 1) ? first : places[(nth ?? 0) - 1];
    if (place === undefined) return { code: "words_ambiguous", said: `The line holds "${on}" ${places.length === 1 ? "once" : `${places.length} times`}: say with \`nth\` which one is meant, from 1 to ${places.length}.` };
    const { p, k, sign } = place;
    if (sign === undefined) return { anchor: p.anchor, occurrence: k + 1, expect };
    // Words that a field alone shows are the field, on which it stands whole.
    if (matchText(shownIn(sign.text)) === expect || shownIn(sign.text) === expect)
      return { anchor: p.anchor, occurrence: expectSpans(p.text, sign.text, false).findIndex((x) => x.from === sign.at) + 1, expect: sign.text };
    return { code: "words_inside", said: `"${on}" stands inside ${sign.text}, and ${what} stands on that whole: give it as \`on\`.` };
  }
  return { code: "words_unknown", said: `The line does not hold "${on}": quote words of it as the page shows them, with a note's mark as [^1] where one stands between them and without the signs before an item or between a row's cells, or leave \`on\` out for the whole line.` };
}

/** A new comment on a line's words, or on the object a line of no words is. */
function added(now: Now, line: Laid, text: string, on?: string, nth?: number): readonly DocOp[] | Fault {
  const at = wordsAt(now, line, on, nth, "a comment");
  if (!("code" in at)) return [{ op: "add_comment", ...at, text }];
  const blocks = blocksOf(now, line);
  const object = on === undefined && at.code === "no_words" ? blocks.find((b) => b.kind === "opaque" && b.construct !== "control.block") : undefined;
  if (object !== undefined) return [{ op: "add_comment", anchor: object.anchor, expect: "", text }];
  // Words a tracked deletion strikes are in no line's text, and a comment can stand on them.
  const struck = on === undefined || at.code !== "words_unknown" ? undefined : blocks.find((b) => "text" in b && b.pending.some((x) => x.text.includes(matchText(on))));
  return struck === undefined || on === undefined ? at : [{ op: "add_comment", anchor: struck.anchor, expect: matchText(on), text }];
}

/** What a call asked of comments: the edit that asked for a kind of change of one, by both. */
export type AskedOf = ReadonlyMap<string, number>;
export const askedKey = (kind: WordChange["kind"], id: string): string => `${kind} ${id}`;

interface Between {
  /** The newer file's line that each of the older one is. */
  readonly nowOf: ReadonlyMap<Laid, Laid>;
  /** The id in the newer file of each comment of the older one; left out where one id is one comment. */
  readonly ids?: ReadonlyMap<string, string>;
  readonly asked?: AskedOf;
  /** Whether a line reads as it did. */
  readonly isSame: (was: Laid, is: Laid) => boolean;
}

const lettersOf = (text: string): string => text.replace(/[^\p{L}\p{N}]/gu, "");

/** How the comments of `after` differ from those of `before`, by the line each change is told on. */
export function commentChanges(before: Layout, after: Layout, { nowOf, ids, asked, isSame }: Between): Map<Laid, SaidChange[]> {
  const [old, now] = [saidIn(before), saidIn(after)];
  const out = new Map<Laid, SaidChange[]>();
  if (old.size === 0 && now.size === 0) return out;
  const oldOf = new Map([...nowOf].map(([was, is]) => [is, was] as const));
  const tell = (kind: SaidChange["kind"], line: Laid, { of, said }: Said, was: string | null, words: string | null, what?: string): void => {
    // What was said to a comment goes with it.
    const edit = asked?.get(askedKey(kind, said.id)) ?? (kind === "uncommented" ? asked?.get(askedKey(kind, of.id)) : undefined);
    const by = asked === undefined ? {} : edit === undefined ? { followed: true as const } : { edit };
    // A comment that is gone is told on its line as that stands now, or as it was.
    const older = oldOf.get(line) ?? (kind === "uncommented" ? line : undefined);
    out.set(line, [...(out.get(line) ?? []), { kind, ...placed(line, older), comment: said.id, was, now: words, ...(what === undefined ? {} : { what }), revisions: [], ...by }]);
  };
  const oldOnes = before.lines.filter((l) => { const to = nowOf.get(l); return to === undefined || !isSame(l, to); });
  const newOnes = after.lines.filter((l) => { const from = oldOf.get(l); return from === undefined || !isSame(from, l); });
  /** Whether a comment on a line that reads the same is on other words, though no line it reached to has changed. */
  const isElsewhere = (was: string, is: string): boolean => {
    const [x, y] = [was.split("\n"), is.split("\n")];
    const isLeft = (words: string, others: string[], changed: readonly Laid[]): boolean =>
      others.includes(words) || changed.some((l) => lettersOf(l.text).includes(lettersOf(words)));
    return x[0] !== y[0] || !x.every((w) => isLeft(w, y, oldOnes)) || !y.every((w) => isLeft(w, x, newOnes));
  };
  const idNow = (id: string): string | undefined => (ids === undefined ? (now.has(id) ? id : undefined) : ids.get(id));
  const wasOf = new Map([...old].flatMap(([id, was]) => { const to = idNow(id); return to === undefined ? [] : [[to, was] as const]; }));
  for (const [id, was] of old) if (idNow(id) === undefined) tell("uncommented", nowOf.get(was.line) ?? was.line, was, was.said.text, null);
  for (const [id, is] of now) {
    const was = wasOf.get(id);
    const own = is.of.id === id;
    if (was === undefined) {
      tell(own ? "commented" : "answered", is.line, is, null, is.said.text);
      continue;
    }
    const [then, words] = [was.said.text, is.said.text];
    if (then !== words) tell("reworded", is.line, is, then, words);
    if (!own) continue;
    if (was.of.settled !== is.of.settled) tell(is.of.settled ? "settled" : "reopened", is.line, is, then, words);
    // It goes with the words it is on, and with a line that is gone to what is left.
    const to = nowOf.get(was.line);
    // On the same words it is where it was, though Enter cut their line in two.
    if (was.of.on !== is.of.on && was.of.on.replace(/\s/gu, "") === is.of.on.replace(/\s/gu, "")) continue;
    if (to !== undefined && (to !== is.line || (isSame(was.line, to) && isElsewhere(was.of.on, is.of.on)))) tell("moved", is.line, is, then, words, `on "${was.of.on}" → on "${is.of.on}"`);
  }
  return out;
}

/** The name that Word gives a comment's own paragraph, which it keeps when it numbers the comments anew; empty for none. */
const ownName = ({ doc }: Layout, { said }: Said): string => viewOf(doc).wdoc.comments.get(said.id.replace(/^cmt:/u, ""))?.paraId ?? "";

/**
 * Each comment of the older file with the one it is in the newer, by their ids: another program gives them other ones.
 * Of those that say the same it is the one of the same name, else on the same words, else of the same number.
 */
export function commentPairs(before: Layout, after: Layout, nowOf: Between["nowOf"]): Map<string, string> {
  const [old, now] = [saidIn(before), saidIn(after)].map((all) => [...all.values()]) as [Said[], Said[]];
  const out = new Map<string, string>();
  const taken = new Set<Said>();
  const [oldNames, nowNames] = [new Map(old.map((c) => [c, ownName(before, c)])), new Map(now.map((c) => [c, ownName(after, c)]))];
  const nearest: ((c: Said, n: Said) => boolean)[] = [
    (c, n) => oldNames.get(c) !== "" && oldNames.get(c) === nowNames.get(n),
    (c, n) => c.of.on === n.of.on && c.said.id === n.said.id,
    (c, n) => c.of.on === n.of.on,
    (c, n) => c.said.id === n.said.id,
    () => true,
  ];
  const by = ({ said: x }: Said, { said: y }: Said): boolean => x.author === y.author && x.date === y.date;
  const alone = (some: readonly Said[], c: Said): boolean => some.filter((x) => by(x, c)).length === 1;
  const stays = (c: Said, n: Said): boolean => nowOf.get(c.line) === n.line;
  // Of two that read alike on one line each is the one on its words, or with its id.
  const same: ((c: Said, n: Said) => boolean)[] = [
    (c, n) => by(c, n) && c.said.text === n.said.text && stays(c, n) && c.of.on === n.of.on,
    (c, n) => by(c, n) && c.said.id === n.said.id && stays(c, n) && (c.said.text === n.said.text || c.of.on === n.of.on),
    (c, n) => by(c, n) && c.said.text === n.said.text && stays(c, n),
    (c, n) => by(c, n) && c.said.text === n.said.text,
    (c, n) => c.said.author === n.said.author && c.said.text === n.said.text,
    (c, n) => by(c, n) && stays(c, n),
    (c, n) => by(c, n) && alone(old, c) && alone(now, n),
    (c, n) => c.said.author === n.said.author && c.said.id === n.said.id && stays(c, n),
    (c, n) => by(c, n) && (c.said.id === n.said.id || (oldNames.get(c) !== "" && oldNames.get(c) === nowNames.get(n))),
  ];
  for (const is of same)
    for (const near of nearest)
      for (const c of old) {
        const to = out.has(c.said.id) ? undefined : now.find((x) => !taken.has(x) && is(c, x) && near(c, x));
        if (to === undefined) continue;
        out.set(c.said.id, to.said.id);
        taken.add(to);
      }
  return out;
}
