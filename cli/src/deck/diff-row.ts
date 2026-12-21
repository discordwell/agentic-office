// New lines among a group's members: a group holds no paragraphs, so each run of lines with no anchor after a member
// adds that many pieces to the row the member ends, through the engine's row add (deck.place `row`): each new piece a
// copy of the row's last a step on, the row keeping its span, and what is drawn against it in the group rescaled with
// it. The row is the members of the member's size along its line. A line with a box of its own is a copy of the member
// above it at that box, nothing else moved (deck.place `copy`), in that member's look but for the size and colours the
// line gives, set once the copy is made. A line that gives no words after its `: `, or a fact no save writes, is
// refused before anything is written.
import {
  noBoxWhy,
  pieceHeadOf,
  type InchBox,
  type PieceHead,
  type PieceNode,
  type SlideSize,
} from "@agentic-office/service/ao/deck";
import { change, q, sameInch, type At, type Change, type Problem } from "./change.ts";
import { colourChanges } from "./diff-colours.ts";
import { FACT, noColon } from "./last-words.ts";
import { kindOf as factKind } from "./kept-line.ts";
import { boxSize, nameToken, pieceKey, pieceToken, SHOWN } from "./new-piece.ts";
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
 * A new line's words: after its `: ` when it is written as a piece line, none for a piece line with a box and no
 * words (a copy of a rule or a marker), else the whole line.
 */
export function wordsOf(text: string): string {
  const head = pieceHeadOf(text);
  return head.text ?? (head.box === null ? text : "");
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
function wordless(head: PieceHead, above: PieceNode | undefined): string | null {
  if (head.badBox !== null) return noBoxWhy(head.badBox);
  if (above === undefined || (head.box === null && kindOf(head.label) !== kindOf(above.label)))
    return null;
  const said = noColon(head);
  if (said !== null || head.box === null || (head.text ?? "") !== "" || !holdsWords(above)) return said;
  return `a new member is a copy of {${above.anchor ?? ""}}, the ${kindOf(above.label)} above it, which holds words, and this line gives none: write them after a colon, as \`… · ${boxText(head.box)}: words\``;
}

/**
 * What a new member's line gives of its look that the member it copies does not have: its text's size, its words'
 * colour and its fill, each set once the copy is made. Null where a fact is none a save writes, named in `problems`;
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
  const own = head.facts.filter((f) => !SHOWN.test(f) && !above.facts.includes(f));
  const [set, other] = [own.filter((f) => factKind(f) !== null), own.filter((f) => factKind(f) === null)];
  const typed = other.filter((f) => !FACT.test(f) || !group.members.some((m) => m.facts.includes(f)));
  if (typed.length > 0) {
    problems.push({
      at,
      why: `a new member takes the look of {${above.anchor ?? ""}}, the ${kindOf(above.label)} above it, but for its own \`text N pt\` and \`words RRGGBB on RRGGBB\` (its words' colour and its fill), so ${typed.map(q).join(", ")} is no fact of its line: drop it`,
    });
    return null;
  }
  const key = pieceKey(c.file, at.line);
  const target = { anchor: pieceToken(key), expect: nameToken(key), slide: c.slide };
  const found: Problem[] = [];
  const now = { ...above, facts: set };
  const out = [
    ...boxSize({ file: c.file, line: at.line, slide: c.slide, key }, now, found),
    ...(set.some((f) => !/^text /u.test(f))
      ? colourChanges(at, target, { base: above, now, usual: c.usual, back: undefined }, found)
      : []),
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

/**
 * A new line with its own box among a group's members: a copy of the member above it at that box, holding the line's
 * words, with nothing else moved (deck.place `copy`).
 */
function boxedCopy(
  c: RowCtx,
  group: PieceNode,
  above: PieceNode | undefined,
  x: { readonly head: PieceHead; readonly line: number },
  box: InchBox,
  problems: Problem[],
): Change[] {
  const a = group.anchor ?? "";
  const at = { file: c.file, line: x.line };
  const { head } = x;
  const from = above?.anchor ?? null;
  if (above === undefined || from === null || kindOf(head.label) !== kindOf(above.label)) {
    problems.push({
      at,
      why: `a new member at its own box is a copy of the member line above it${from === null ? "" : `, {${from}} ${kindOf(above?.label ?? "")}`}: write it under a member of its kind`,
    });
    return [];
  }
  const g = group.box;
  if (g !== null && !within(box, g)) {
    problems.push({
      at,
      why: `a new member stays inside {${a}}'s box, x ${g.x.toFixed(2)} y ${g.y.toFixed(2)} w ${g.w.toFixed(2)} h ${g.h.toFixed(2)}: to put a piece at this box, write its line at the slide's top level`,
    });
    return [];
  }
  const look = ownLook(c, at, group, above, head, problems);
  if (look === null) return [];
  const words = head.text ?? "";
  const copy = change(
    at,
    `{${a}} takes a copy of {${from}} at ${boxText(box)}${words === "" ? "" : `: ${q(words)}`}; nothing else moved`,
    "deck.place",
    {
      targets: [{ anchor: from, expect: c.names.get(from) ?? "" }],
      member: true,
      copy: { x: box.x, y: box.y, w: box.w, h: box.h, ...(words === "" ? {} : { text: words }) },
    },
    [a, from],
    c.slide,
  );
  return [{ ...copy, makes: pieceKey(c.file, x.line) }, ...look];
}

export function rowAdds(c: RowCtx, base: PieceNode, now: PieceNode, problems: Problem[]): Change[] {
  const a = base.anchor ?? "";
  const runs = new Map<string, { readonly line: number; readonly texts: string[] }>();
  const copies: Change[] = [];
  for (const x of now.paras.filter((p) => p.anchor !== null))
    problems.push({
      at: { file: c.file, line: x.line },
      why: `{${x.anchor ?? ""}} is no member of this group: leave the member's own anchor, or write a new line with none`,
    });
  // The last new line with a box of its own, which a deeper line right under it is typed as a paragraph of.
  let boxed: { readonly line: number; readonly level: number } | null = null;
  for (const x of now.paras.filter((p) => p.anchor === null)) {
    if (boxed !== null && x.line === boxed.line + 1 && x.level > boxed.level) {
      problems.push({
        at: { file: c.file, line: x.line },
        why: `a new member takes one paragraph, and this line stands under the new member on line ${boxed.line}: write its words on that line, after a \`↵\` for a line break, or, for a piece of its own, this line as far in as that one`,
      });
      continue;
    }
    boxed = null;
    const above = now.members.filter((m) => m.anchor !== null && m.line < x.line).at(-1);
    const head = pieceHeadOf(x.text, c.size ?? undefined);
    const why = wordless(head, above);
    if (why !== null) {
      problems.push({ at: { file: c.file, line: x.line }, why });
      continue;
    }
    const own = ownBox(head, now.members);
    if (own !== null) {
      boxed = x;
      copies.push(...boxedCopy(c, now, above, { head, line: x.line }, own, problems));
      continue;
    }
    const was = base.members.find((m) => m.anchor === above?.anchor);
    const row = was === undefined ? [] : rowOf(base.members, was);
    // The row takes the piece at its end, so only a line after its last member asks for that.
    if (row.length === 0 || row.at(-1) !== was) {
      problems.push({
        at: { file: c.file, line: x.line },
        why: `a group's new line with no box of its own adds a piece to a row of its members of one size at equal steps, after the last of them; {${above?.anchor ?? a}} ends no such row: give the line its box`,
      });
      continue;
    }
    const key = row.map((m) => m.anchor ?? "").join(",");
    const run = runs.get(key) ?? { line: x.line, texts: [] };
    run.texts.push(wordsOf(x.text));
    runs.set(key, run);
  }
  const adds = [...runs].map(([key, run]) => {
    const row = key.split(",");
    const words = run.texts.every((t) => t === "") ? "" : `: ${q(run.texts.join(" / "))}`;
    return change(
      { file: c.file, line: run.line },
      `{${a}}'s row of ${row.length} pieces takes ${run.texts.length === 1 ? "a piece" : `${run.texts.length} pieces`}${words}; the row keeps its span`,
      "deck.place",
      {
        targets: row.map((m) => ({ anchor: m, expect: c.names.get(m) ?? "" })),
        member: true,
        row: { add: run.texts },
      },
      [a, ...row],
      c.slide,
    );
  });
  return [...adds, ...copies];
}
