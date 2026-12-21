// A new line naming a shape kind the slide shows, `rounded rectangle · x … y … w … h …: words`: a copy of the nearest
// piece of that kind on a line above it, at the line's box, holding its words, in that piece's look (deck.place `copy`,
// as a new line among a group's members is). Its shape, fill, outline and text look are the copied piece's; its words,
// box and anchor are new. A line with no box, with another count of paragraphs than one or the copied piece's, with
// other bold or italic marks than its paragraphs', or with a fact the copied piece's line does not hold is named with
// what to write. A connector or a group, or a slide with no such piece above the line, is left to shapeWhy's refusal:
// a connector's copy would keep the ends it is glued to, and a group's its members' words.
import { wordEdit, type PieceNode, type SlideDoc } from "@agentic-office/service/ao/deck";
import { blockLines } from "./blocks.ts";
import { change, q, type Change, type Problem } from "./change.ts";
import { nameOf } from "./kinds.ts";
import { nameToken, pieceKey, pieceToken, SHOWN } from "./new-piece.ts";

interface CopyCtx {
  readonly file: string;
  readonly slide: string;
  /** Each piece's name in the file, by anchor: what an op's expect names it by. */
  readonly names: ReadonlyMap<string, string>;
}

/** The nearest top-level piece of `p`'s kind on a line above it, or undefined. */
export const copiedFor = (now: SlideDoc, p: PieceNode): PieceNode | undefined =>
  now.pieces.filter((x) => x.anchor !== null && x.line < p.line && nameOf(x) === nameOf(p)).at(-1);

/** A paragraph's words as an edit expects them: no bold or italic marks, and ↵ ⇥ ⍽ as a paragraph's own edit sends them. */
const plain = (words: string): string =>
  words.replace(/\*\*(.+?)\*\*/gu, "$1").replace(/\*(.+?)\*/gu, "$1");

/** A piece line's paragraphs: its words on its line, else the lines under it. */
const parasOf = (p: PieceNode): string[] =>
  p.text !== null && p.text !== "" ? [p.text, ...p.paras.map((x) => x.text)] : p.paras.map((x) => x.text);

/**
 * The copy `p`'s line asks for, or a problem naming what to write; null where no piece of its kind is above it. One
 * paragraph of words takes the copied piece's first paragraph's look; as many paragraphs as it holds, each its own
 * (the copy keeps them, and each is edited to the line's words, after the copy is made).
 */
export function shapeCopy(c: CopyCtx, now: SlideDoc, p: PieceNode, problems: Problem[]): Change[] | null {
  const src = copiedFor(now, p);
  if (src === undefined || /\bconnector\b/u.test(nameOf(p))) return null;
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
  const other = p.facts.filter((f) => !SHOWN.test(f) && !src.facts.includes(f));
  if (other.length > 0)
    return fail(
      `it takes that piece's look, so ${other.map(q).join(", ")} is no fact of its line; drop it, and change the copy's own line after this save`,
    );
  const [texts, own] = [parasOf(p), parasOf(src)];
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
  // An edit names its words by their place in the whole piece, as a cell's of several paragraphs does (diff-table.ts).
  const count = (text: string, part: string): number => text.split(part).length - 1;
  const one = texts.length === 1 ? (texts[0] ?? "") : null;
  const edits = (one === null ? texts : []).flatMap((t, i) => {
    const e = wordEdit(was[i] ?? "", plain(t));
    if (e === null) return [];
    const total = count(was.join("\n"), e.expect);
    const earlier = count(was.slice(0, i).join("\n"), e.expect);
    return [{ i, t, e, ...(total < 2 ? {} : { occurrence: earlier + (e.occurrence ?? 1) }) }];
  });
  const blank = edits.find((x) => x.e.expect.trim() === "");
  if (blank !== undefined)
    return fail(`that piece's paragraph ${blank.i + 1} is empty, and an edit changes words it holds: write it empty`);
  const key = pieceKey(c.file, p.line);
  const where = `x ${b.x.toFixed(2)} y ${b.y.toFixed(2)} w ${b.w.toFixed(2)} h ${b.h.toFixed(2)}`;
  const copy = change(
    at,
    `a ${name} added, a copy of {${from}} at ${where}: ${q(texts.join(" / "))}; nothing else moved`,
    "deck.place",
    {
      targets: [{ anchor: from, expect: c.names.get(from) ?? "" }],
      copy: { x: b.x, y: b.y, w: b.w, h: b.h, ...(one === null ? {} : { text: one }) },
    },
    [from],
    c.slide,
  );
  const anchor = pieceToken(key);
  return [
    { ...copy, makes: key },
    ...edits.map(({ i, t, e, ...occurrence }) => {
      const op = { anchor, expect: e.expect, replace: e.replace, exact: true, ...occurrence };
      const kept = `the copy holds {${from}}'s ${q(own[i] ?? "")} there`;
      return {
        ...change(at, `its paragraph ${i + 1} set to ${q(t)}`, "doc.edit", op, [anchor], c.slide, key),
        kept,
      };
    }),
    ...drawnWhereWritten({ ...c, at, key }, now, src, p),
  ];
}

/**
 * The copy is made right in front of the piece it copies; one place forward for each piece whose line stands between
 * that piece's and its own draws it where its line stands, back to front. The first step says so, the rest are quiet.
 */
function drawnWhereWritten(
  c: CopyCtx & { readonly at: Change["at"]; readonly key: string },
  now: SlideDoc,
  src: PieceNode,
  p: PieceNode,
): Change[] {
  const between = now.pieces.filter((x) => x.anchor !== null && x.line > src.line && x.line < p.line);
  const last = between.at(-1)?.anchor;
  if (last == null) return [];
  const target = { anchor: pieceToken(c.key), expect: nameToken(c.key) };
  const what = `drawn in front of {${last}}, where its line stands`;
  return between.map((_, k) => ({
    ...change(c.at, what, "deck.place", { targets: [target], order: "forward" }, [target.anchor], c.slide, c.key),
    ...(k === 0 ? {} : { quiet: true }),
  }));
}
