// New lines among a group's members: a group holds no paragraphs, so each run of lines with no anchor after a member
// adds that many pieces to the row the member ends, through the engine's row add (deck.place `row`): each new piece a
// copy of the row's last a step on, the row keeping its span, and what is drawn against it in the group rescaled with
// it, and the row's words made smaller together where the narrower pieces no longer hold them. The row is the members of
// the member's size along its line. A line with a box of its own is a copy of the member above it at that box, nothing
// else moved (deck.place `copy`), in that member's look but for the size and colours the line gives, set once the copy
// is made; the group's box grows to hold it. Lines deeper under a new line are its paragraphs (group-cards.ts), each in
// the look of the copied piece's in its place. A line that gives its piece no words, or a fact no save writes, is
// refused with the lines under it before anything is written.
import {
  noBoxWhy,
  type InchBox,
  type PieceHead,
  type PieceNode,
  type SlideSize,
} from "@agentic-office/service/ao/deck";
import { change, q, sameInch, type At, type Change, type Problem } from "./change.ts";
import { cardsOf, type Card } from "./group-cards.ts";
import { colourChanges, WORDS_ON } from "./diff-colours.ts";
import { outlineChanges } from "./diff-outline.ts";
import { noColon } from "./last-words.ts";
import { isFact, isMeasured, kindOf as factKind } from "./facts.ts";
import { boxSize, nameToken, newLink, newParas, pieceKey, pieceToken } from "./new-piece.ts";
import { linkIn } from "./piece-link.ts";
import { boxText } from "./refits.ts";

interface RowCtx {
  readonly file: string;
  readonly slide: string;
  /** Each piece's name in the file, by anchor. */
  readonly names: ReadonlyMap<string, string>;
  /** deck.md's usual colours of a text piece, `words X on Y`, which a line that names none has. */
  readonly usual: string | null;
  readonly size: SlideSize | null;
}

/** The base's members of `m`'s size on its line, in order along it; empty when it has no neighbour so. */
function rowOf(members: readonly PieceNode[], m: PieceNode): PieceNode[] {
  const b = m.box;
  if (b === null) return [];
  const sized = members.filter(
    (x) => x.anchor !== null && x.box !== null && sameInch(x.box.w, b.w) && sameInch(x.box.h, b.h),
  );
  const across = sized.filter((x) => sameInch(x.box?.y ?? 0, b.y));
  const down = sized.filter((x) => sameInch(x.box?.x ?? 0, b.x));
  const row = across.length >= down.length ? across : down;
  const key = across.length >= down.length ? "x" : "y";
  return row.length < 2 ? [] : [...row].sort((p, r) => (p.box?.[key] ?? 0) - (r.box?.[key] ?? 0));
}

/**
 * A new line's own box: one no member's line holds as the folder now shows it. A copy of a member's line whole joins
 * its row; a line moved with the rest of the save's boxes is judged on the boxes the save writes.
 */
function ownBox({ box: b }: PieceHead, members: readonly PieceNode[]): InchBox | null {
  if (b === null) return null;
  const copied = members.some(
    (m) =>
      m.box !== null &&
      sameInch(m.box.x, b.x) &&
      sameInch(m.box.y, b.y) &&
      sameInch(m.box.w, b.w) &&
      sameInch(m.box.h, b.h),
  );
  return copied ? null : b;
}

const kindOf = (label: string): string => label.replace(/ ".*"$/u, "").trim();

const holdsWords = (m: PieceNode): boolean =>
  (m.text ?? "") !== "" || m.paras.some((x) => x.text !== "");

/**
 * Why a new line written as a piece's gives its piece no words: they stand after its last ` · `, with no colon, or
 * nowhere, where the member it copies holds some. Null for a line of words alone, and for a copy of a wordless member.
 */
function wordless({ head, texts }: Card, above: PieceNode | undefined): string | null {
  if (head.badBox !== null) return noBoxWhy(head.badBox);
  if (above === undefined || (head.box === null && kindOf(head.label) !== kindOf(above.label)))
    return null;
  const said = noColon(head);
  if (said !== null || head.box === null || texts.length > 0 || !holdsWords(above)) return said;
  return `a new member is a copy of {${above.anchor ?? ""}}, the ${kindOf(above.label)} above it, which holds words, and this line gives none: write them after a colon, as \`… · ${boxText(head.box)}: words\`, or on the lines under it, one paragraph a line`;
}

/** Why a line under a new member's is no paragraph of it, or null. */
function notUnder(x: Card): string | null {
  if (x.taken !== null)
    return `{${x.taken}} is a paragraph of the deck, and a new member's paragraphs are new: write its words with no anchor`;
  return x.deep
    ? "a new member's paragraphs stand on the lines under its line, each two spaces further in than it: a line under it stands deeper"
    : null;
}

/**
 * What a new member's line gives of its look that the member it copies does not have: its text's size, its words'
 * colour, its fill and its link, each set once the copy is made. Null where a fact is none a save writes, named in `problems`;
 * a fact another member's line shows came with that line, and the copy keeps its own.
 */
function ownLook(
  c: RowCtx,
  at: At & { readonly line: number },
  group: PieceNode,
  above: PieceNode,
  head: PieceHead,
  problems: Problem[],
): Change[] | null {
  const own = head.facts.filter((f) => !isMeasured(f) && !above.facts.includes(f));
  const [set, other] = [own.filter((f) => factKind(f) !== null), own.filter((f) => factKind(f) === null)];
  const typed = other.filter((f) => !isFact(f) || !group.members.some((m) => m.facts.includes(f)));
  if (typed.length > 0) {
    problems.push({
      at,
      why: `a new member takes the look of {${above.anchor ?? ""}}, the ${kindOf(above.label)} above it, but for its own \`text N pt\`, alignment, spacing, \`words RRGGBB on RRGGBB\` (its words' colour and its fill) and \`link https://…\`, so ${typed.map(q).join(", ")} is no fact of its line: drop it`,
    });
    return null;
  }
  const key = pieceKey(c.file, at.line);
  const target = { anchor: pieceToken(key), expect: nameToken(key), slide: c.slide };
  const found: Problem[] = [];
  const now = { ...above, facts: set };
  const out = [
    ...boxSize({ file: c.file, line: at.line, slide: c.slide, key }, now, found),
    ...newParas({ file: c.file, line: at.line, slide: c.slide, key }, at, set, found),
    ...newLink({ file: c.file, line: at.line, slide: c.slide, key }, at, { ...above, facts: head.facts }, linkIn(above.facts)),
    ...(set.some((f) => WORDS_ON.test(f) || /^fill /u.test(f))
      ? colourChanges(at, target, { base: above, now, usual: c.usual, back: undefined }, found)
      : []),
    ...outlineChanges(at, target, above, now, found),
  ];
  problems.push(...found);
  return found.length > 0 ? null : out.map((x) => ({ ...x, after: key }));
}

/** Inside the box, to the hundredth of an inch the folder prints. */
const within = (b: InchBox, g: InchBox): boolean =>
  b.x >= g.x - 0.005 &&
  b.y >= g.y - 0.005 &&
  b.x + b.w <= g.x + g.w + 0.005 &&
  b.y + b.h <= g.y + g.h + 0.005;

/** A card's words as an op takes them: a paragraph, or a list of them. */
const sent = (texts: readonly string[]): string | readonly string[] =>
  texts.length > 1 ? texts : (texts[0] ?? "");

/**
 * A new line with its own box among a group's members: a copy of the member above it at that box, holding the line's
 * words, with nothing else moved (deck.place `copy`).
 */
function boxedCopy(
  c: RowCtx,
  group: PieceNode,
  above: PieceNode | undefined,
  x: Card,
  box: InchBox,
  problems: Problem[],
): Change[] {
  const a = group.anchor ?? "";
  const at = { file: c.file, line: x.line, lines: x.lines };
  const from = above?.anchor ?? null;
  if (above === undefined || from === null || kindOf(x.head.label) !== kindOf(above.label)) {
    problems.push({
      at,
      why: `a new member at its own box is a copy of the member line above it${from === null ? "" : `, {${from}} ${kindOf(above?.label ?? "")}`}: write it under a member of its kind`,
    });
    return [];
  }
  const look = ownLook(c, at, group, above, x.head, problems);
  if (look === null) return [];
  const grow = group.box !== null && !within(box, group.box);
  const words = x.texts.length === 0 ? "" : `: ${q(x.texts.join(" / "))}`;
  const copy = change(
    at,
    `{${a}} takes a copy of {${from}} at ${boxText(box)}${words}; nothing else moved${grow ? ", and the group's box grew to hold it" : ""}`,
    "deck.place",
    {
      targets: [{ anchor: from, expect: c.names.get(from) ?? "" }],
      member: true,
      copy: {
        ...{ x: box.x, y: box.y, w: box.w, h: box.h },
        ...(x.texts.length === 0 ? {} : { text: sent(x.texts) }),
        ...(grow ? { grow } : {}),
      },
    },
    [a, from],
    c.slide,
  );
  return [{ ...copy, makes: pieceKey(c.file, x.line) }, ...look];
}

export function rowAdds(c: RowCtx, base: PieceNode, now: PieceNode, problems: Problem[]): Change[] {
  const a = base.anchor ?? "";
  const runs = new Map<string, Card[]>();
  const copies: Change[] = [];
  const cards = cardsOf(now, c.size);
  const under = new Set(cards.flatMap((x) => x.lines));
  for (const x of now.paras.filter((p) => p.anchor !== null && !under.has(p.line)))
    problems.push({
      at: { file: c.file, line: x.line },
      why: `{${x.anchor ?? ""}} is no member of this group: leave the member's own anchor, or write a new line with none`,
    });
  for (const x of cards) {
    const at = { file: c.file, line: x.line, lines: x.lines };
    const above = now.members.filter((m) => m.anchor !== null && m.line < x.line).at(-1);
    const why = notUnder(x) ?? wordless(x, above);
    if (why !== null) {
      problems.push({ at, why });
      continue;
    }
    const own = ownBox(x.head, now.members);
    if (own !== null) {
      copies.push(...boxedCopy(c, now, above, x, own, problems));
      continue;
    }
    const was = base.members.find((m) => m.anchor === above?.anchor);
    const row = was === undefined ? [] : rowOf(base.members, was);
    // The row takes the piece at its end, so only a line after its last member asks for that.
    if (row.length === 0 || row.at(-1) !== was) {
      problems.push({
        at,
        why: `a group's new line with no box of its own adds a piece to a row of its members of one size at equal steps, after the last of them; {${above?.anchor ?? a}} ends no such row: give the line its box`,
      });
      continue;
    }
    const key = row.map((m) => m.anchor ?? "").join(",");
    runs.set(key, [...(runs.get(key) ?? []), x]);
  }
  const adds = [...runs].map(([key, run]) => {
    const row = key.split(",");
    const said = run.map((x) => x.texts.join(" / ")).filter((t) => t !== "");
    const words = said.length === 0 ? "" : `: ${said.map(q).join(", ")}`;
    return change(
      { file: c.file, line: run[0]?.line ?? null, lines: run.flatMap((x) => x.lines) },
      `{${a}}'s row of ${row.length} pieces takes ${run.length === 1 ? "a piece" : `${run.length} pieces`}${words}; the row keeps its span`,
      "deck.place",
      {
        targets: row.map((m) => ({ anchor: m, expect: c.names.get(m) ?? "" })),
        member: true,
        row: { add: run.map((x) => sent(x.texts)), fit: true },
      },
      [a, ...row],
      c.slide,
    );
  });
  return [...adds, ...copies];
}
