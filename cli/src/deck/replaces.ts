// A new line written in place of what the same save deletes: of a piece, a new piece whose box meets the old one's,
// that has no box, or that holds words of a paragraph of it, a placeholder's line of its name, or a run of new
// paragraph lines in a piece that stays holding such words; of a paragraph, a new line that holds its words. Neither
// is written without the other: a new piece refused as the save reads the folder keeps the old piece (heldBack); else
// the deletion waits for the line (waits.ts), whose add carries the old anchor and whose refusal holds it. A new line
// on another slide that holds a deleted piece's or paragraph's words is waited for the same way (waitingElsewhere).
// Words compare without their marks.
import { matchText } from "@agentic-office/contracts/marks";
import { allPieces, type InchBox, type PieceNode, type SlideDoc } from "@agentic-office/service/ao/deck";
import { isDeletion, type Change, type Problem } from "./change.ts";
import { COMES } from "./comes.ts";

const meets = (a: InchBox, b: InchBox): boolean =>
  a.x < b.x + b.w && b.x < a.x + a.w && a.y < b.y + b.h && b.y < a.y + a.h;

const nameOf = (p: PieceNode): string => p.label.split(" · ")[0] ?? "";

/** A text's words without their marks; "" for none. */
const plain = (t: string | null): string => (t === null ? "" : matchText(t).trim());

const wordsOf = (p: PieceNode): string[] =>
  [p.text, ...p.paras.map((x) => x.text)].map(plain).filter((t) => t !== "");

/** Whether new line `n` is written in place of base piece `old`. */
function replaces(old: PieceNode, n: PieceNode): boolean {
  // A slide's number, date or footer written with no anchor is its own already (placeholders.ts comesBack).
  if (n.kind === "placeholder") return !COMES.has(n.label) && nameOf(old) === n.label;
  if (old.box !== null && (n.box === null || meets(n.box, old.box))) return true;
  const had = new Set(wordsOf(old));
  return wordsOf(n).some((t) => had.has(t));
}

/**
 * The deletions but those of a piece a new piece the save refused as it read the folder is written in place of:
 * neither is written, so the slide keeps the old piece until the new one is right.
 */
export function heldBack(
  file: string,
  base: SlideDoc,
  gone: readonly Change[],
  refused: readonly PieceNode[],
  problems: Problem[],
): Change[] {
  return gone.filter((d) => {
    const old = base.pieces.find((p) => p.anchor !== null && p.anchor === d.anchors[0]);
    const by = old === undefined ? undefined : refused.find((n) => replaces(old, n));
    if (old === undefined || by === undefined) return true;
    problems.push({
      at: { file, line: by.line },
      why: `{${old.anchor ?? ""}} ${old.label}, deleted, is not deleted either, since the ${by.label.split(" · ")[0] ?? ""} written in its place ${by.kind === "pieces" ? "are" : "is"} not written: it is back`,
      stays: `{${old.anchor ?? ""}} ${old.label}`,
    });
    return false;
  });
}

/** A new line: a new piece's, or the first of a run of new paragraph lines in a piece that stays, which its insert is at. */
interface NewLine {
  readonly line: number;
  readonly piece: PieceNode | null;
  readonly words: ReadonlySet<string>;
}

function newLines(now: SlideDoc): NewLine[] {
  const out: NewLine[] = now.pieces
    .filter((p) => p.anchor === null)
    .map((p) => ({ line: p.line, piece: p, words: new Set(wordsOf(p)) }));
  for (const p of allPieces(now.pieces).filter((x) => x.anchor !== null)) {
    let run: Set<string> | null = null;
    for (const x of p.paras) {
      if (x.anchor !== null) {
        run = null;
        continue;
      }
      if (run === null) {
        run = new Set();
        out.push({ line: x.line, piece: null, words: run });
      }
      if (plain(x.text) !== "") run.add(plain(x.text));
    }
  }
  return out;
}

/** The deleted anchors each new line is written in place of, by its file and line. */
type By = Map<string, string[]>;
const keyOf = (at: Change["at"]): string => (at.line === null ? "" : `${at.file}\n${at.line}`);
const deletedIn = (changes: readonly Change[]): Set<string> =>
  new Set(changes.flatMap((c) => (c.tool === "doc.delete" ? c.anchors : [])));

/**
 * A slide's changes with each deletion of what a new line of `now` is written in place of waiting for that line: the
 * line's change carries the deleted anchor, and the line's refusals among `problems` from index `from` hold it.
 */
export function waitingForNew(
  file: string,
  base: SlideDoc,
  now: SlideDoc,
  changes: readonly Change[],
  problems: Problem[],
  from: number,
): Change[] {
  const deleted = deletedIn(changes);
  const by: By = new Map();
  const add = (n: NewLine, a: string): void => {
    const k = keyOf({ file, line: n.line });
    by.set(k, [...(by.get(k) ?? []), a]);
  };
  for (const n of newLines(now)) {
    for (const old of base.pieces)
      if (
        old.anchor !== null &&
        deleted.has(old.anchor) &&
        (n.piece === null ? wordsOf(old).some((t) => n.words.has(t)) : replaces(old, n.piece))
      )
        add(n, old.anchor);
    for (const x of allPieces(base.pieces).flatMap((p) => p.paras))
      if (x.anchor !== null && deleted.has(x.anchor) && n.words.has(plain(x.text))) add(n, x.anchor);
  }
  return waitFor(by, changes, problems, from);
}

/** A slide that stays: its file, the base's and the agent's. */
export interface Staying {
  readonly file: string;
  readonly base: SlideDoc;
  readonly now: SlideDoc;
}

/** A whole new slide's file, whose add writes every line of it, by its file: its key. */
const wholeOf = (file: string): string => `${file}\n*`;

/**
 * The deck's changes with each deletion of a piece or a paragraph whose words a new line on another slide holds
 * waiting for that line, as waitingForNew does on one slide; on a new slide, for the slide's add.
 */
export function waitingElsewhere(
  slides: readonly Staying[],
  added: readonly { readonly file: string; readonly now: SlideDoc }[],
  changes: readonly Change[],
  problems: Problem[],
): Change[] {
  const deleted = deletedIn(changes);
  const by: By = new Map();
  for (const a of slides) {
    const gone = (x: string | null): x is string => x !== null && deleted.has(x);
    const olds = [
      ...a.base.pieces.flatMap((p) => (gone(p.anchor) ? [[p.anchor, wordsOf(p)] as const] : [])),
      ...allPieces(a.base.pieces)
        .flatMap((p) => p.paras)
        .flatMap((x) => (gone(x.anchor) ? [[x.anchor, [plain(x.text)]] as const] : [])),
    ];
    for (const b of slides.filter((x) => x.file !== a.file))
      for (const n of newLines(b.now))
        for (const [anchor, words] of olds)
          if (words.some((t) => t !== "" && n.words.has(t))) {
            const k = keyOf({ file: b.file, line: n.line });
            by.set(k, [...(by.get(k) ?? []), anchor]);
          }
    for (const b of added) {
      const has = new Set(allPieces(b.now.pieces).flatMap(wordsOf));
      const k = wholeOf(b.file);
      for (const [anchor, words] of olds)
        if (words.some((t) => t !== "" && has.has(t))) by.set(k, [...(by.get(k) ?? []), anchor]);
    }
  }
  return waitFor(by, changes, problems, 0);
}

/** The changes with each deletion `by` names waiting for its line, which carries it and whose refusals hold it. */
function waitFor(by: By, changes: readonly Change[], problems: Problem[], from: number): Change[] {
  if (by.size === 0) return [...changes];
  const replaced = new Set([...by.values()].flat());
  // A line of a block, as an item of a pieces block, holds what the block's own line does.
  const of = (at: Change["at"]): string[] | undefined => {
    const lines = [...new Set([at.line, ...(at.lines ?? [])])];
    const held = lines.flatMap((line) => by.get(keyOf({ file: at.file, line })) ?? []);
    return held.length > 0 ? held : by.get(wholeOf(at.file));
  };
  const refused = problems.splice(from);
  for (const q of refused) {
    const held = of(q.at);
    problems.push(held === undefined ? q : { ...q, holds: [...(q.holds ?? []), ...held] });
  }
  return changes.map((c) => {
    const own = c.anchors[0] ?? "";
    // A deletion's line is the base's: the number of no line of the agent's.
    if (isDeletion(c))
      return c.tool === "doc.delete" && replaced.has(own) ? { ...c, waits: [...(c.waits ?? []), own] } : c;
    // A new piece's follow-ups (its facts once it is made) carry nothing: its add holds its words.
    const carried = c.after === null ? of(c.at) : undefined;
    return carried === undefined ? c : { ...c, carries: [...(c.carries ?? []), ...carried] };
  });
}
