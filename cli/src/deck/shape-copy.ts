// A new line naming a shape kind the slide shows, `rounded rectangle · x … y … w … h …: words`: a copy of the nearest
// piece of that kind on a line above it, at the line's box, holding its words, in that piece's look (deck.place `copy`,
// as a new line among a group's members is). Its words, box, link and anchor are new, and its look is the copied piece's
// but for the colours, outline, size and setting its line gives (own-look.ts). A line with no box, with another count of
// paragraphs than one or the copied piece's, with other bold or italic marks than its paragraphs', or with a fact no save
// writes on such a piece is named with what to write. A connector or a group, or a slide with no such piece above the line, is left to shapeWhy's refusal:
// a connector's copy would keep the ends it is glued to, and a group's its members' words.
import { paragraphEdits, type PieceNode, type SlideDoc } from "@agentic-office/service/ao/deck";
import { blockLines } from "./blocks.ts";
import { isConnector } from "./arrows.ts";
import { change, q, type Change, type Problem } from "./change.ts";
import { aNamed, nameOf } from "./kinds.ts";
import { noColon } from "./last-words.ts";
import { pieceKey, pieceToken } from "./new-piece.ts";
import { ownFacts, ownLook } from "./own-look.ts";

interface CopyCtx {
  readonly file: string;
  readonly slide: string;
  /** Each piece's name in the file, by anchor: what an op's expect names it by. */
  readonly names: ReadonlyMap<string, string>;
  /** deck.md's usual colours of a text piece, `words X on Y`, which a line that names none has. */
  readonly usual: string | null;
}

/** A paragraph's words as an edit expects them: no bold or italic marks, and ↵ ⇥ ⍽ as a paragraph's own edit sends them. */
const plain = (words: string): string =>
  words.replace(/\*\*(.+?)\*\*/gu, "$1").replace(/\*(.+?)\*/gu, "$1");

/** A piece line's paragraphs: its words on its line, else the lines under it. */
const parasOf = (p: PieceNode): string[] =>
  p.text !== null && p.text !== "" ? [p.text, ...p.paras.map((x) => x.text)] : p.paras.map((x) => x.text);

/**
 * The nearest top-level piece of `p`'s kind on a line above it, of those that hold words where it gives some and none
 * where it gives none: a lane's band is a copy of a band, not of the head that stands on it. Undefined for no piece.
 */
export function copiedFor(now: SlideDoc, p: PieceNode): PieceNode | undefined {
  const worded = (x: PieceNode): boolean => parasOf(x).some((t) => t !== "");
  const all = now.pieces.filter((x) => x.anchor !== null && x.line < p.line && nameOf(x) === nameOf(p));
  return all.findLast((x) => worded(x) === worded(p)) ?? all.at(-1);
}

/**
 * The copy `p`'s line asks for, or a problem naming what to write; null where no piece of its kind is above it. One
 * paragraph of words takes the copied piece's first paragraph's look; as many paragraphs as it holds, each its own
 * (the copy keeps them, and each is edited to the line's words, after the copy is made).
 */
export function shapeCopy(c: CopyCtx, now: SlideDoc, p: PieceNode, problems: Problem[]): Change[] | null {
  const src = copiedFor(now, p);
  if (src === undefined || isConnector(nameOf(p))) return null;
  if (p.members.length > 0 || src.members.length > 0) return null;
  const from = src.anchor ?? "";
  const name = nameOf(p);
  const at = { file: c.file, line: p.line, lines: blockLines([p]) };
  const fail = (why: string): Change[] => {
    problems.push({ at, why: `a new ${name} is a copy of {${from}}, the ${name} above it: ${why}` });
    return [];
  };
  const b = p.box;
  if (b === null) return fail("give its line a box, `x … y … w … h …`");
  const [texts, own] = [parasOf(p), parasOf(src)];
  const bare = texts.length === 0 ? noColon(p) : null;
  if (bare !== null) return fail(bare);
  const { other } = ownFacts(p.facts, src);
  if (other.length > 0)
    return fail(
      `it takes that piece's look, so ${other.map(q).join(", ")} is no fact of its line; drop it, and change the copy's own line after this save`,
    );
  const was = own.map(plain);
  const empty = texts.length === 0 && was.every((t) => t === "");
  if (!empty && (texts.length === 0 || (texts.length > 1 && texts.length !== was.length)))
    return fail(
      was.length > 1
        ? `write its words on its line after \`: \`, or ${was.length} paragraphs under it, one a line, each in the look of that piece's own`
        : `write its words on its line after \`: \`, one paragraph, ${was.length === 0 ? "as a copy of a piece with no words takes" : "as that piece holds"}`,
    );
  // A paragraph edited after the copy keeps the look of the one it replaces: its marks are that paragraph's.
  const marks = (t: string): string => t.replace(/[^*]+/gu, "");
  const unlike = texts.length > 1 ? texts.findIndex((t, i) => marks(t) !== marks(own[i] ?? "")) : -1;
  if (unlike >= 0)
    return fail(
      `its paragraph ${unlike + 1} takes the look of that piece's, ${q(own[unlike] ?? "")}: write it with the bold and italic marks that one has, and change them on the copy's own line after this save`,
    );
  const one = texts.length === 1 ? (texts[0] ?? "") : null;
  const edits = one === null ? paragraphEdits(was, texts.map(plain)) : [];
  const blank = edits.findLast((x) => x.edit.expect.trim() === "");
  if (blank !== undefined)
    return fail(`that piece's paragraph ${blank.paragraph + 1} is empty, and an edit changes words it holds: write it empty`);
  const key = pieceKey(c.file, p.line);
  const where = `x ${b.x.toFixed(2)} y ${b.y.toFixed(2)} w ${b.w.toFixed(2)} h ${b.h.toFixed(2)}`;
  const under = drawnOver(now, src, p);
  const drawn = under === null ? "" : `, drawn in front of {${under}}, where its line stands`;
  const copy = change(
    at,
    `${aNamed(name)} added, a copy of {${from}} at ${where}${drawn}: ${q(texts.join(" / "))}; nothing else moved`,
    "deck.place",
    {
      targets: [{ anchor: from, expect: c.names.get(from) ?? "" }],
      copy: {
        ...{ x: b.x, y: b.y, w: b.w, h: b.h },
        ...(one === null ? {} : { text: one }),
        ...(under === null ? {} : { over: under }),
      },
    },
    [from],
    c.slide,
  );
  const anchor = pieceToken(key);
  const look = ownLook({ ...c, line: p.line, key }, at, c.usual, src, p.facts, problems);
  if (look === null) return [];
  return [
    { ...copy, makes: key },
    ...look,
    // The copy's own line of the receipt gives all its words, so each paragraph's edit is a quiet step of it.
    ...edits.map(({ paragraph: i, edit }) => ({
      ...change(
        at,
        `its paragraph ${i + 1} set to ${q(texts[i] ?? "")}`,
        "doc.edit",
        { anchor, ...edit },
        [anchor],
        c.slide,
        key,
      ),
      copied: { paragraph: i, holds: `the copy holds {${from}}'s ${q(own[i] ?? "")} there` },
      quiet: true,
    })),
  ];
}

/**
 * The piece the copy is drawn right in front of, so that it stands where its line does, back to front: the nearest one
 * whose line is above its own, where that is not the copied one, right in front of which a copy is drawn unasked; then
 * null. Several copies above the same piece go last line first (diff-slide.ts), each in behind the one before it.
 */
function drawnOver(now: SlideDoc, src: PieceNode, p: PieceNode): string | null {
  const above = now.pieces.filter((x) => x.anchor !== null && x.line < p.line).at(-1);
  return above === undefined || above.anchor === src.anchor ? null : above.anchor;
}
