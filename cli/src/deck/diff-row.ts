// New lines among a group's members: a group holds no paragraphs, so each run of lines with no anchor after a member
// adds that many pieces to the row the member stands in, right after it, through the engine's row add (deck.place
// `row`): each new piece a copy of that member, what follows it a step on, the row keeping its span, and what is drawn
// against it in the group rescaled with it, and the row's words made smaller together where the narrower pieces no
// longer hold them (row-runs.ts). A line with a box of its own is a copy of the member above it at that box, nothing
// else moved (deck.place `copy`); the group's box grows to hold it. Either is in that member's look but for the size and
// colours the line gives, set once the copy is made. Lines deeper under a new line are its paragraphs (group-cards.ts),
// each in the look of the copied piece's in its place. A line that gives its piece no words, or a fact no save writes,
// is refused with the lines under it before anything is written.
import {
  noBoxWhy,
  type InchBox,
  type PieceNode,
} from "@agentic-office/service/ao/deck";
import { presetNamed } from "@agentic-office/service/core/pieces";
import { change, q, sameInch, type At, type Change, type Problem } from "./change.ts";
import { cardsOf, ownBox, pieceName, type Card } from "./group-cards.ts";
import { aNamed } from "./kinds.ts";
import { noColon } from "./last-words.ts";
import { isFact } from "./facts.ts";
import { pieceKey } from "./new-piece.ts";
import { ownFacts, ownLook } from "./own-look.ts";
import { boxText } from "./refits.ts";
import { rowChange, rowOf, sent, sideBySide, type RowCtx, type Run } from "./row-runs.ts";

const holdsWords = (m: PieceNode): boolean =>
  (m.text ?? "") !== "" || m.paras.some((x) => x.text !== "");

/**
 * Why a new line written as a piece's gives its piece no words: they stand after its last ` · `, with no colon, or
 * nowhere, where the member it copies holds some. Null for a line of words alone, and for a copy of a wordless member.
 */
function wordless({ head, kind, texts, key }: Card, above: PieceNode | undefined): string | null {
  if (head.badBox !== null) return noBoxWhy(head.badBox);
  if (key !== null)
    return `a card added to a group that stands is a copy of the one above it with words of its own, \`- heading: words\` and \`text: words\`, and takes no \`${key}:\`: leave that line out, or write a new \`pieces\` line with all the cards in place of the group's lines`;
  if (above === undefined || kind === null) return null;
  const is = pieceName(above.label);
  if (head.box === null && kind !== is)
    return `a new member with no box of its own is a copy of the member line above it, {${above.anchor ?? ""}} ${is}: write it under a member of its kind, or give the line its box`;
  const said = noColon(head);
  if (said !== null || texts.length > 0 || !holdsWords(above)) return said;
  return `a new member is a copy of {${above.anchor ?? ""}}, the ${is} above it, which holds words, and this line gives none: write them after a colon, as \`${head.box === null ? is : `… · ${boxText(head.box)}`}: words\`, or on the lines under it, one paragraph a line`;
}

/** Why a line under a new member's is no paragraph of it, or null. */
function notUnder(x: Card): string | null {
  if (x.taken !== null)
    return `{${x.taken}} is a paragraph of the deck, and a new member's paragraphs are new: write its words with no anchor`;
  return x.deep
    ? "a new member's paragraphs stand on the lines under its line, each two spaces further in than it: a line under it stands deeper"
    : null;
}

/** What a new member's line gives of its look (own-look.ts); a fact another member's line shows came with that line. */
function memberLook(
  c: RowCtx,
  at: At & { readonly line: number },
  group: PieceNode,
  above: PieceNode,
  { head, texts }: Card,
  problems: Problem[],
): Change[] | null {
  const typed = ownFacts(head.facts, above).other.filter((f) => !isFact(f) || !group.members.some((m) => m.facts.includes(f)));
  if (typed.length > 0) {
    problems.push({
      at,
      why: `a new member takes the look of {${above.anchor ?? ""}}, the ${pieceName(above.label)} above it, but for its own \`text N pt\`, alignment, spacing, \`words RRGGBB\`, \`fill RRGGBB\` and \`link https://…\`, so ${typed.map(q).join(", ")} is no fact of its line: drop it`,
    });
    return null;
  }
  const p = { file: c.file, line: at.line, slide: c.slide, key: pieceKey(c.file, at.line) };
  return ownLook(p, at, c.usual, above, { ...head, paras: texts.map((text) => ({ text })) }, problems);
}

/** Inside the box, to the hundredth of an inch the folder prints. */
const within = (b: InchBox, g: InchBox): boolean =>
  b.x >= g.x - 0.005 &&
  b.y >= g.y - 0.005 &&
  b.x + b.w <= g.x + g.w + 0.005 &&
  b.y + b.h <= g.y + g.h + 0.005;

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
  const kind = pieceName(x.head.label);
  // A shape of another kind is the member's copy as that shape: a decision's diamond among a flow's boxes.
  const preset = above === undefined || kind === pieceName(above.label) || presetNamed(pieceName(above.label)) === null ? null : presetNamed(kind);
  if (above === undefined || from === null || (kind !== pieceName(above.label) && preset === null)) {
    problems.push({
      at,
      why: `a new member at its own box is a copy of the member line above it${from === null ? "" : `, {${from}} ${pieceName(above?.label ?? "")}`}: write it under a member of its kind`,
    });
    return [];
  }
  const look = memberLook(c, at, group, above, x, problems);
  if (look === null) return [];
  const grow = group.box !== null && !within(box, group.box);
  const words = x.texts.length === 0 ? "" : `: ${q(x.texts.join(" / "))}`;
  const copy = change(
    at,
    `{${a}} takes ${preset === null ? `a copy of {${from}}` : `${aNamed(kind)} in the look of {${from}}`} at ${boxText(box)}${words}; nothing else moved${grow ? ", and the group's box grew to hold it" : ""}`,
    "deck.place",
    {
      targets: [{ anchor: from, expect: c.names.get(from) ?? "" }],
      member: true,
      copy: {
        ...{ x: box.x, y: box.y, w: box.w, h: box.h },
        ...(x.texts.length === 0 ? {} : { text: sent(x.texts) }),
        ...(preset === null ? {} : { preset }),
        ...(grow ? { grow } : {}),
      },
    },
    [a, from],
    c.slide,
  );
  return [{ ...copy, makes: pieceKey(c.file, x.line) }, ...look];
}

/**
 * The member a new line's piece is a copy of: the one above it, or with no box the nearest above of the kind it names,
 * and for a line of words alone the nearest that holds some, where a row's arrows are listed after its cards.
 */
function modelOf(members: readonly PieceNode[], x: Card): PieceNode | undefined {
  const above = members.filter((m) => m.anchor !== null && m.line < x.line);
  const like = x.head.box === null ? above.findLast((m) => (x.kind === null ? holdsWords(m) : pieceName(m.label) === x.kind)) : undefined;
  return like ?? above.at(-1);
}

/** The first member with words, by anchor, where it starts a row of its like as the save places its members; else null. */
function firstOfRow(members: readonly PieceNode[]): string | null {
  const first = members.find((m) => m.anchor !== null && holdsWords(m));
  return first !== undefined && rowOf(members, first)[0] === first ? first.anchor : null;
}

/** The group with each member the save moves at its new place, as a row takes its new pieces after the moves. */
function movedFirst(base: PieceNode, now: PieceNode): PieceNode {
  const at = new Map(now.members.map((m) => [m.anchor, m.box] as const));
  const members = base.members.map((m) => {
    const box = at.get(m.anchor);
    return box != null && m.box !== null && sameInch(box.w, m.box.w) && sameInch(box.h, m.box.h) ? { ...m, box } : m;
  });
  return { ...base, members };
}

export function rowAdds(c: RowCtx, was: PieceNode, now: PieceNode, problems: Problem[]): Change[] {
  const base = movedFirst(was, now);
  const a = base.anchor ?? "";
  const runs = new Map<string, Run>();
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
    const above = modelOf(now.members, x);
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
    const first = above === undefined ? firstOfRow(now.members) : null;
    if (first !== null) {
      problems.push({
        at,
        why: `a new card goes in after the one above its line, and no card stands above this one: write it under the lines of {${first}}, save, then move its lines before that card's and save again`,
      });
      continue;
    }
    const model = base.members.find((m) => m.anchor === above?.anchor);
    const row = model === undefined ? [] : rowOf(base.members, model);
    if (row.length === 0) {
      problems.push({
        at,
        why: `a group's new line with no box of its own adds a piece to a row of its members of one size at equal steps, after the member above it; {${above?.anchor ?? a}} stands in no such row: give the line its box`,
      });
      continue;
    }
    const look = x.kind === null || above === undefined ? [] : memberLook(c, at, now, above, x, problems);
    if (look === null) continue;
    const key = row.map((m) => m.anchor ?? "").join(",");
    const run = runs.get(key) ?? { row, cards: [] };
    run.cards.push({ x, after: above?.anchor ?? "", look });
    runs.set(key, run);
  }
  const adds = sideBySide([...runs.values()]).flatMap((side) => rowChange(c, base, side, problems));
  return [...adds, ...copies];
}
